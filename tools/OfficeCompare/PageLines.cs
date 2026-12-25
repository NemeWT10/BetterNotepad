using System.IO;
using System.Text;
using System.Text.Json;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Fonts;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.Rendering;

namespace OfficeCompare;

/// <summary>A word with its place on the page, in points.</summary>
internal readonly record struct Word(string Text, double X, double Y, double Width);

/// <summary>Everything standing on one baseline of a page: a line of text, or a whole row of table cells.</summary>
internal sealed partial record TextRow(double Y, double X, double Right, string Text, string Key, IReadOnlyList<Word> Words)
{
    /// <summary>How many rows were taken together (see <see cref="Settle"/>).</summary>
    public int Rows { get; init; } = 1;

    /// <summary>
    /// Rows next to each other whose baselines are about a point apart are one row on one side and two on the other, by a hundredth
    /// of a point (cells or columns of text side by side). What did not match is grouped once more on both sides with a wider limit.
    /// </summary>
    public static (List<TextRow> A, List<TextRow> B) Settle(List<TextRow> a, List<TextRow> b)
    {
        const double near = 2.5;
        var other = b.Select(r => r.Key).ToHashSet();
        var mine = a.Select(r => r.Key).ToHashSet();
        List<TextRow> openA = [.. a.Where(r => !other.Contains(r.Key))], openB = [.. b.Where(r => !mine.Contains(r.Key))];
        foreach (var start in openA.ToList())
        {
            if (!openA.Contains(start)) continue;
            List<TextRow> setA = [.. openA.Where(r => Math.Abs(r.Y - start.Y) <= near)], setB = [.. openB.Where(r => Math.Abs(r.Y - start.Y) <= near)];
            if (setB.Count == 0 || setA.Count == 1 && setB.Count == 1) continue;
            TextRow oneA = Group(setA.SelectMany(r => r.Words), 2 * near)[0], oneB = Group(setB.SelectMany(r => r.Words), 2 * near)[0];
            if (oneA.Key != oneB.Key) continue;
            a = Replaced(a, setA, oneA with { Rows = setA.Count });
            b = Replaced(b, setB, oneB with { Rows = setB.Count });
            openA.RemoveAll(setA.Contains);
            openB.RemoveAll(setB.Contains);
        }
        return (a, b);

        static List<TextRow> Replaced(List<TextRow> rows, List<TextRow> old, TextRow one)
        {
            var at = rows.IndexOf(old[0]);
            List<TextRow> list = [.. rows.Take(at).Where(r => !old.Contains(r)), one, .. rows.Skip(at).Where(r => !old.Contains(r))];
            return list;
        }
    }

    /// <summary>Words grouped by their baseline; each row from left to right.</summary>
    public static List<TextRow> Group(IEnumerable<Word> words, double apart = 1.2)
    {
        var rows = new List<TextRow>();
        var open = new List<Word>();
        foreach (var w in words.Where(w => w.Text.Length > 0).OrderBy(w => w.Y))
        {
            if (open.Count > 0 && w.Y - open[0].Y > apart) Close();
            open.Add(w);
        }
        Close();
        return rows;

        void Close()
        {
            if (open.Count == 0) return;
            var sorted = open.OrderBy(w => w.X).ToList();
            var key = Normal(string.Concat(sorted.Select(w => w.Text)));
            if (key.Length > 0) rows.Add(new TextRow(open.Average(w => w.Y), sorted[0].X, sorted.Max(w => w.X + w.Width), string.Join(' ', sorted.Select(w => w.Text)), key, sorted));
            open.Clear();
        }
    }

    /// <summary>
    /// What both sides must agree on: letters without case and spaces. Left out because the PDF writes them differently, not because
    /// they do not matter: bullets from symbol fonts (no common code), emoji (drawn, no text) and the dots or dashes a tab is filled
    /// with (three and more of them).
    /// </summary>
    private static string Normal(string s)
    {
        s = Leaders().Replace(s, "");
        var sb = new StringBuilder(s.Length);
        foreach (var c in s.Normalize(NormalizationForm.FormKC))
        {
            if (char.IsWhiteSpace(c) || c is >= '\uE000' and <= '\uF8FF' or '\uFFFD' or '\uFFFC' or '•' or '·' or '§' or '¨' or 'Ø' or '\u25AA' or '\u25CF' or '\u25A0' or '\u2794' || char.IsControl(c) || char.IsSurrogate(c)) continue;
            sb.Append(c is '\u2010' or '\u2011' or '\u00AD' ? '-' : char.ToUpperInvariant(c));
        }
        return sb.ToString();
    }

    [System.Text.RegularExpressions.GeneratedRegex(@"\.{3,}|-{3,}|_{3,}|·{3,}")]
    private static partial System.Text.RegularExpressions.Regex Leaders();
}

/// <summary>Reads the lines of both sides.</summary>
internal static class PageLines
{
    /// <summary>Word's lines, page by page.</summary>
    public static List<List<TextRow>> Reference(string file)
    {
        using var doc = JsonDocument.Parse(File.ReadAllBytes(file));
        var pages = new List<List<TextRow>>();
        foreach (var p in doc.RootElement.GetProperty("pages").EnumerateArray())
        {
            var words = new List<Word>();
            foreach (var l in p.GetProperty("lines").EnumerateArray())
            {
                var y = l.GetProperty("y").GetDouble();
                if (l.TryGetProperty("words", out var ws))
                    foreach (var w in ws.EnumerateArray()) words.Add(new Word(w.GetProperty("t").GetString()!, w.GetProperty("x").GetDouble(), y, w.GetProperty("w").GetDouble()));
                else words.Add(new Word(l.GetProperty("text").GetString()!, l.GetProperty("x").GetDouble(), y, l.GetProperty("width").GetDouble()));
            }
            pages.Add(TextRow.Group(words));
        }
        return pages;
    }

    private readonly record struct Glyph(string Text, bool Space, double Base, double Left, double Right, double Size);

    /// <summary>Our lines, read back from what is drawn (as Word's are from its PDF): with the text in shapes, charts and equations.</summary>
    public static List<TextRow> Ours(PageLayout page)
    {
        var glyphs = new List<Glyph>();
        Walk(PageRenderer.Record(page), Matrix.Identity, glyphs);
        var words = new List<Word>();
        var line = new List<Glyph>();
        foreach (var g in glyphs)
        {
            if (line.Count > 0 && !g.Space && !Continues(line, g)) Close();
            if (line.Count > 0 || !g.Space) line.Add(g);
        }
        Close();
        return TextRow.Group(words);

        void Close()
        {
            var ink = line.Where(g => !g.Space).ToList();
            if (ink.Count > 0)
            {
                // superscript takes the baseline of the line it stands in
                var y = ink.GroupBy(g => (Math.Round(g.Size, 2), Math.Round(g.Base, 1))).OrderByDescending(x => x.Key.Item1).ThenByDescending(x => x.Count()).First().First().Base;
                foreach (var g in ink) words.Add(new Word(g.Text, g.Left, y, g.Right - g.Left));
            }
            line.Clear();
        }
    }

    /// <summary>The rule the reference tool puts characters of the PDF into lines with.</summary>
    private static bool Continues(List<Glyph> line, Glyph g)
    {
        var last = line.Count - 1;
        while (last > 0 && line[last].Space) last--;
        var p = line[last];
        double size = Math.Max(p.Size, g.Size), main = line.Where(c => !c.Space).MaxBy(c => c.Size).Base, gap = g.Left - p.Right;
        var sameBase = Math.Abs(g.Base - p.Base) <= 0.12 * size || Math.Abs(g.Base - main) <= 0.12 * size;
        var shifted = Math.Abs(g.Size - p.Size) > 0.1 * size && Math.Abs(g.Base - p.Base) <= 0.55 * size;
        return (sameBase || shifted) && gap <= Math.Max(2.2 * size, 18) && gap >= -0.8 * size;
    }

    private static void Walk(Drawing d, Matrix m, List<Glyph> glyphs)
    {
        if (d is DrawingGroup g)
        {
            if (g.Transform is { } t) m = t.Value * m;
            foreach (var c in g.Children) Walk(c, m, glyphs);
        }
        else if (d is GlyphRunDrawing { GlyphRun: { } run }) Read(run, m, glyphs);
    }

    private static void Read(GlyphRun run, Matrix m, List<Glyph> glyphs)
    {
        Dictionary<ushort, string> map;
        // WPF fills the map it enumerates on first use, without a lock
        lock (Characters)
            map = Characters.GetValue(run.GlyphTypeface, static f =>
            {
                var back = new Dictionary<ushort, string>();
                foreach (var (code, glyph) in f.CharacterToGlyphMap.OrderBy(p => p.Key)) back.TryAdd(glyph, char.ConvertFromUtf32(code is >= 0xD800 and <= 0xDFFF ? 0xFFFD : code));
                foreach (var (letters, glyph) in Ligatures.Load(new OpenTypeFile(f)).All) back.TryAdd(glyph, string.Concat(letters.Select(g => back.GetValueOrDefault(g, "\uFFFD"))));
                return back;
            });
        double at = 0, size = run.FontRenderingEmSize * Math.Sqrt(m.M21 * m.M21 + m.M22 * m.M22);
        var sign = run.BidiLevel % 2 == 1 ? -1 : 1;
        for (var i = 0; i < run.GlyphIndices.Count; i++)
        {
            var c = map.GetValueOrDefault(run.GlyphIndices[i], "\uFFFD");
            // equations say which character a glyph shows
            if (run is { Characters: { } letters, ClusterMap: { } clusters } && string.Concat(letters.Where((_, k) => clusters[k] == i)) is { Length: > 0 } own && own != "\uFFFD") c = own;
            double from = at, to = at += run.AdvanceWidths[i];
            Point p = m.Transform(new Point(run.BaselineOrigin.X + sign * from, run.BaselineOrigin.Y)), q = m.Transform(new Point(run.BaselineOrigin.X + sign * to, run.BaselineOrigin.Y));
            glyphs.Add(new Glyph(c, c is " " or "\u00A0", p.Y, Math.Min(p.X, q.X), Math.Max(p.X, q.X), size));
        }
    }

    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<GlyphTypeface, Dictionary<ushort, string>> Characters = [];
}
