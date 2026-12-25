using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text.Json;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Wpf.Typesetting;

namespace SlidesCompare;

/// <summary>
/// SlidesCompare &lt;presentations&gt; &lt;references&gt; [name …] [--diff N] [--slides 1-3] [--png dir] [--workers N]
/// Every &lt;presentations&gt;\&lt;name&gt;.pptx against &lt;references&gt;\&lt;name&gt;\lines.json and pdf-lines.json: the share of texts whose lines all break at
/// the same places, how far lines stand from PowerPoint's on average (left edge, top, width, and the baseline as its PDF has it), and
/// whether the font sizes shown are the same. --diff prints the first differences, --png writes PowerPoint's slide (left) next to ours.
/// --kerning lists the lines whose width differs, as a share of the font size, with the pairs our fonts kern in them.
/// SlidesCompare &lt;font&gt; --chars text: the fonts that stand in for characters the font lacks.
/// SlidesCompare &lt;presentations&gt; --speed [name …]: time of the first layout, of the same again, and after one changed paragraph.
/// </summary>
internal static class Program
{
    private sealed record Line(int Shape, int Row, int Column, string Text, double Left, double Top, double Width, double Height, double[] Sizes);

    private sealed record Word(string Text, double X, double Y, double Width);

    private sealed class Score
    {
        public int Texts, Same, Lines, Sizes, SizesSame, Words;
        public double Left, Top, Width, Height, Base, WordX, MaxTop;
        public readonly List<string> Notes = [];

        public void Add(Score o)
        {
            (Texts, Same, Lines, Sizes, SizesSame, Words) = (Texts + o.Texts, Same + o.Same, Lines + o.Lines, Sizes + o.Sizes, SizesSame + o.SizesSame, Words + o.Words);
            Height += o.Height;
            (Left, Top, Width, Base, WordX, MaxTop) = (Left + o.Left, Top + o.Top, Width + o.Width, Base + o.Base, WordX + o.WordX, Math.Max(MaxTop, o.MaxTop));
        }

        public string Row(string name) => string.Create(CultureInfo.InvariantCulture,
            $"{name,-26} {Same + " / " + Texts,13} {100.0 * Same / Math.Max(1, Texts),6:0.0}% {Lines,6} {Left / Math.Max(1, Lines),6:0.00} {Top / Math.Max(1, Lines),6:0.00} {MaxTop,6:0.0} {Width / Math.Max(1, Lines),6:0.00} {Height / Math.Max(1, Lines),6:0.00} {Base / Math.Max(1, Words),6:0.00} {WordX / Math.Max(1, Words),6:0.00} {SizesSame + " / " + Sizes,11}");
    }

    [STAThread]
    private static int Main(string[] args)
    {
        CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
        Console.OutputEncoding = System.Text.Encoding.UTF8;
        var plain = new List<string>();
        for (var i = 0; i < args.Length; i++)
        {
            if (args[i] is "--speed" or "--kerning") continue;
            if (args[i].StartsWith("--")) i++;
            else plain.Add(args[i]);
        }
        if (Option("--chars") is { } chars)
        {
            // which font stands in for characters another one lacks, and how wide they are
            var face = BetterNotepad.Office.Wpf.Fonts.FontLibrary.Get(plain[0]);
            foreach (var r in chars.EnumerateRunes())
                if (BetterNotepad.Office.Wpf.Fonts.FontLibrary.For(face, r.Value) is var f) Console.WriteLine($"{r} U+{r.Value:X4} {f.Family} {f.Advance(f.GlyphOf(r.Value)):0.000} ascent {f.Ascent:0.000} descent {f.Descent:0.000}");
            return 0;
        }
        if (args.Contains("--speed")) return Speed.Run(FilesIn(plain[0], plain.Skip(1)));
        string decks = plain[0], references = plain[1];
        int diff = int.Parse(Option("--diff") ?? "0"), workers = int.Parse(Option("--workers") ?? "3");
        var slides = (Option("--slides") ?? "1-999").Split('-').Select(int.Parse).ToArray();
        var files = FilesIn(decks, plain.Skip(2)).Where(f => File.Exists(Path.Combine(references, Path.GetFileNameWithoutExtension(f), "lines.json"))).ToArray();
        if (args.Contains("--kerning")) _kerning = [];
        var clock = Stopwatch.StartNew();
        var scores = new Score[files.Length];
        Parallel.For(0, files.Length, new ParallelOptions { MaxDegreeOfParallelism = workers }, i => scores[i] = Compare(files[i], Path.Combine(references, Path.GetFileNameWithoutExtension(files[i])), diff, slides, Option("--png")));
        Console.WriteLine($"{"presentation",-26} {"same breaks",13} {"share",7} {"lines",6} {"|left|",6} {"|top|",6} {"max",6} {"|wid|",6} {"|hei|",6} {"|base|",6} {"|x|",6} {"sizes",11}");
        var all = new Score();
        for (var i = 0; i < files.Length; i++)
        {
            Console.WriteLine(scores[i].Row(Path.GetFileNameWithoutExtension(files[i])));
            foreach (var n in scores[i].Notes) Console.WriteLine("    " + n);
            all.Add(scores[i]);
        }
        Console.WriteLine(all.Row("TOTAL"));
        if (_kerning is not null) LineWidths();
        Console.WriteLine($"{files.Length} presentations, {clock.ElapsedMilliseconds} ms");
        return 0;

        string? Option(string name) => Array.IndexOf(args, name) is >= 0 and var i && i + 1 < args.Length ? args[i + 1] : null;
    }

    private static string[] FilesIn(string path, IEnumerable<string> names)
    {
        var wanted = names.ToArray();
        return [.. (File.Exists(path) ? [path] : Directory.EnumerateFiles(path, "*.pptx")).Where(f => wanted.Length == 0 || wanted.Any(n => Path.GetFileNameWithoutExtension(f).Contains(n, StringComparison.OrdinalIgnoreCase))).Order(StringComparer.OrdinalIgnoreCase)];
    }

    private static Score Compare(string file, string reference, int diff, int[] slides, string? png)
    {
        var score = new Score();
        using var package = OfficePackage.Open(File.ReadAllBytes(file));
        var deck = PresentationReader.Read(package);
        var layouter = new TextLayouter();
        using var json = JsonDocument.Parse(File.ReadAllText(Path.Combine(reference, "lines.json")));
        var pdf = Path.Combine(reference, "pdf-lines.json");
        using var pages = File.Exists(pdf) ? JsonDocument.Parse(File.ReadAllText(pdf)) : null;
        foreach (var s in json.RootElement.GetProperty("slides").EnumerateArray())
        {
            var number = s.GetProperty("slide").GetInt32();
            if (number < slides[0] || number > slides[^1] || number > deck.Slides.Length) continue;
            var texts = SlideTexts.Of(package, deck, number - 1, layouter);
            var theirs = s.GetProperty("lines").EnumerateArray().Select(Read).ToLookup(static l => (l.Shape, l.Row, l.Column));
            var words = pages is null || number > pages.RootElement.GetProperty("pages").GetArrayLength() ? [] : WordsOf(pages.RootElement.GetProperty("pages")[number - 1]);
            foreach (var t in texts) Compare(score, number, t, [.. theirs[(t.Shape, t.Row, t.Column)]], words, s => { if (score.Notes.Count < diff) score.Notes.Add(s); });
            if (png is not null) SideBySide(texts, deck, Path.Combine(reference, $"slide-{number}.png"), Path.Combine(png, $"{Path.GetFileNameWithoutExtension(file)}-{number}.png"));
        }
        return score;
    }

    private static Line Read(JsonElement l) => new(l.GetProperty("shape").GetInt32(), Int(l, "row"), Int(l, "column"), l.GetProperty("text").GetString()!, l.GetProperty("left").GetDouble(), l.GetProperty("top").GetDouble(),
        l.GetProperty("width").GetDouble(), l.GetProperty("height").GetDouble(), l.TryGetProperty("size", out var size) ? [size.GetDouble()] : l.TryGetProperty("sizes", out var sizes) ? [.. sizes.EnumerateArray().Select(static v => v.GetDouble())] : []);

    private static int Int(JsonElement e, string name) => e.TryGetProperty(name, out var v) ? v.GetInt32() : 0;

    private static List<Word> WordsOf(JsonElement page)
    {
        var list = new List<Word>();
        foreach (var l in page.GetProperty("lines").EnumerateArray())
        {
            var y = l.GetProperty("y").GetDouble();
            foreach (var w in l.GetProperty("words").EnumerateArray()) list.Add(new Word(w.GetProperty("t").GetString()!, w.GetProperty("x").GetDouble(), y, w.GetProperty("w").GetDouble()));
        }
        return list;
    }

    private static void Compare(Score score, int slide, PlacedText text, Line[] theirs, List<Word> words, Action<string> note)
    {
        var flow = text.Flow;
        var ours = text.Lines().ToArray();
        if (theirs.Length == 0)
        {
            if (ours.Any(static l => l.Trim().Length > 0)) note($"s{slide} #{text.Shape} no reference for '{Cut(ours[0])}'");
            return;
        }
        score.Texts++;
        var where = text.Row > 0 ? $"s{slide} #{text.Shape} r{text.Row}c{text.Column}" : $"s{slide} #{text.Shape}";
        var refs = theirs.Select(static l => l.Text.TrimEnd('\r', '\v')).ToArray();
        // an empty last paragraph is not among their lines
        var count = ours.Length;
        if (count == refs.Length + 1 && ours[^1].Length == 0) count--;
        var differs = Math.Max(count, refs.Length);
        for (var i = 0; i < Math.Min(count, refs.Length); i++)
            if (!Equal(ours[i], refs[i]))
            {
                differs = i;
                break;
            }
        if (count == refs.Length && differs == refs.Length) score.Same++;
        else note($"{where} line {differs + 1}: ours '{(differs < ours.Length ? Cut(ours[differs]) : "–")}' theirs '{(differs < refs.Length ? Cut(refs[differs]) : "–")}' ({count} / {refs.Length} lines)");
        // an equation they break into several lines is one line here
        for (var i = 0; i < Math.Min(differs, Math.Min(count, refs.Length)); i++)
        {
            var l = flow.Lines[i];
            var placed = flow.Placed[i];
            var shaped = flow.Paragraphs[l.Paragraph].Shaped;
            var sizes = SizesOf(shaped, placed.Line);
            if (theirs[i].Sizes.Length > 0 && sizes.Length > 0)
            {
                score.Sizes++;
                if (sizes.All(v => theirs[i].Sizes.Any(o => Math.Abs(v - o) < 0.06))) score.SizesSame++;
                else note($"{where} line {i + 1} sizes {string.Join(',', sizes)} theirs {string.Join(',', theirs[i].Sizes)} '{Cut(ours[i])}'");
            }
            if (text.Row == 0 && text.Rotation == 0 && flow.Request.Look.Rotation == 0)
            {
                var box = l.Box;
                box.Transform(text.ToSlide);
                var down = flow.Frame.IsVertical;
                // their boxes hold the spaces at the end and the paragraph mark, which is as wide as a space
                var hangs = placed.Line.Sum(shaped, placed.Line.TextEnd, placed.Line.CaretEnd);
                if (placed.Line.Fitted is BetterNotepad.Office.Wpf.Equations.MathPiece equation) box = new Rect(box.Left + equation.ContentLeft, box.Top, equation.ContentWidth, box.Height);
                double left = box.Left, top = box.Top, width = (down ? box.Height : box.Width) + hangs;
                if (shaped.Look.RightToLeft && !down) left -= hangs;
                if (theirs[i].Text.EndsWith('\r') || theirs[i].Text.EndsWith('\v')) width += LineRules.Advance(shaped.Mark.Face, shaped.Mark.Face.GlyphOf(' '), shaped.PieceAt(Math.Max(0, placed.Line.CaretEnd - 1)).Size) + shaped.Mark.Look.Spacing;
                var theirTop = theirs[i].Top;
                if (flow.Request.Look.Direction == "vert270") (top, theirTop) = (box.Bottom, theirs[i].Top + theirs[i].Height);
                if (shaped.Look.RightToLeft && !down) left = theirs[i].Left + (box.Right - theirs[i].Left - theirs[i].Width);
                double dl = left - theirs[i].Left, dt = top - (down ? theirTop : TopOf(flow, i, theirTop)), dw = width - (down ? theirs[i].Height : theirs[i].Width);
                if (_kerning is not null && !down && placed.Line.SpaceAdd == 0 && placed.Line.Tabs.Length == 0 && ours[i].Length > 1 && shaped.PieceAt(l.Start) is { Raise: 0 } piece && shaped.Pieces.Where(p => p.Start < l.End && p.End > l.Start).All(p => p.Kind == PieceKind.Text && p.Face == piece.Face && p.Size == piece.Full))
                    lock (_kerning) _kerning.Add((ours[i], dw, piece));
                score.Lines++;
                score.Left += Math.Abs(dl);
                score.Top += Math.Abs(dt);
                score.Width += Math.Abs(dw);
                score.MaxTop = Math.Max(score.MaxTop, Math.Abs(dt));
                if (!down && flow.Frame.Columns == 1)
                {
                    var last = i == flow.Lines.Count - 1 && !flow.Request.Look.KeepsOuterSpacing;
                    double height = last ? placed.Line.Bottom : placed.Line.Height, dh = height + Outside(flow, i) - theirs[i].Height;
                    score.Height += Math.Abs(dh);
                    if (Math.Abs(dh) > 0.05) note($"{where} line {i + 1} height {dh:+0.00;-0.00} of {theirs[i].Height} '{Cut(ours[i])}'");
                }
                if (Math.Abs(dl) > 0.5 || Math.Abs(dt) > 0.3 || Math.Abs(dw) > 1) note($"{where} line {i + 1} left {dl:+0.00;-0.00} top {dt:+0.00;-0.00} width {dw:+0.00;-0.00} '{Cut(ours[i])}'");
            }
            if (text.Rotation == 0 && !flow.Frame.IsVertical && flow.Request.Look.Rotation == 0 && !shaped.Look.RightToLeft && shaped.Levels is null) CompareWords(score, where, text, placed, shaped, words, note);
        }
    }

    /// <summary>Their lines hold the space before and after the paragraph.</summary>
    private static double Outside(TextFlow flow, int i)
    {
        var l = flow.Placed[i];
        var t = flow.Paragraphs[l.Paragraph].Shaped;
        var keeps = flow.Request.Look.KeepsOuterSpacing;
        double all = 0;
        if (l.Line.First && (l.Paragraph > 0 || keeps)) all += t.Look.Before.IsShare ? t.Look.Before.Value * l.Line.Natural : t.Look.Before.Value;
        if (l.Line.Last && (l.Paragraph < flow.Paragraphs.Count - 1 || keeps)) all += t.Look.After.IsShare ? t.Look.After.Value * l.Line.Natural : t.Look.After.Value;
        return all;
    }

    /// <summary>Their top of the first line of a paragraph includes the space before it; ours does not.</summary>
    private static double TopOf(TextFlow flow, int i, double theirs)
    {
        var l = flow.Placed[i];
        if (!l.Line.First || l.Paragraph == 0 && !flow.Request.Look.KeepsOuterSpacing) return theirs;
        var t = flow.Paragraphs[l.Paragraph].Shaped;
        var gap = t.Look.Before.IsShare ? t.Look.Before.Value * l.Line.Natural : t.Look.Before.Value;
        return i > 0 && flow.Placed[i - 1].Left != l.Left ? theirs : theirs + gap;
    }

    private static double[] SizesOf(ShapedParagraph t, BetterNotepad.Slides.Wpf.Typesetting.Line line) =>
        [.. t.Pieces.Where(p => p.Start < line.End && p.End > line.Start && p.Kind != PieceKind.Break).Select(static p => p.Full).Distinct()];

    /// <summary>Where words stand in PowerPoint's PDF.</summary>
    private static void CompareWords(Score score, string where, PlacedText text, PlacedLine l, ShapedParagraph t, List<Word> words, Action<string> note)
    {
        var line = l.Line;
        for (int i = line.Start; i < line.TextEnd;)
        {
            while (i < line.TextEnd && t.Text[i] is ' ' or '\t' or '\n' or TextParagraph.Object) i++;
            var e = i;
            while (e < line.TextEnd && t.Text[e] is not (' ' or '\t' or '\n' or TextParagraph.Object)) e++;
            if (e - i < 2 || t.PieceAt(i).Look.Caps != "none")
            {
                i = Math.Max(e, i + 1);
                continue;
            }
            var at = text.ToSlide.Transform(new Point(l.Left + line.XOf(t, i), l.Baseline - t.PieceAt(i).Raise));
            var word = t.Text[i..e];
            Word? best = null;
            double least = 12;
            foreach (var w in words)
                if (w.Text == word && Math.Abs(w.X - at.X) + Math.Abs(w.Y - at.Y) is var d && d < least) (best, least) = (w, d);
            if (best is not null)
            {
                score.Words++;
                score.Base += Math.Abs(best.Y - at.Y);
                score.WordX += Math.Abs(best.X - at.X);
                if (Math.Abs(best.Y - at.Y) > 0.4 || Math.Abs(best.X - at.X) > 1) note($"{where} word '{word}' x {at.X - best.X:+0.00;-0.00} baseline {at.Y - best.Y:+0.00;-0.00}");
            }
            i = e;
        }
    }

    /// <summary>Lines of one font that are wider or narrower than PowerPoint's, for finding out about kerning.</summary>
    private static List<(string Text, double Wider, Piece Piece)>? _kerning;

    private static void LineWidths()
    {
        foreach (var (text, wider, piece) in _kerning!.Where(static p => Math.Abs(p.Wider) > -1).DistinctBy(static p => (p.Text, p.Piece.Face, p.Piece.Full)).OrderBy(static p => p.Piece.Face.Family).ThenBy(static p => p.Text.Length))
        {
            var pairs = Enumerable.Range(0, text.Length - 1).Select(i => (Pair: text.Substring(i, 2), Kern: piece.Face.KernOld(piece.Face.GlyphOf(text[i]), piece.Face.GlyphOf(text[i + 1])))).Where(static p => p.Kern != 0).Select(static p => $"{p.Pair.Replace(' ', '_')}:{p.Kern:0.0000}");
            Console.WriteLine($"{piece.Face.Family,-16}{(piece.Face.Glyphs.Weight.ToOpenTypeWeight() >= 600 ? "b" : " ")} {piece.Full,4} {wider / piece.Full,7:+0.0000;-0.0000} {text}  {string.Join(' ', pairs)}");
        }
    }

    private static string Plain(string s) => s.TrimEnd().Replace('\u00A0', ' ');

    /// <summary>A line with an equation says it with letters of its own in theirs.</summary>
    private static bool Equal(string ours, string theirs) => ours.Contains('\uFFFC') || Plain(ours) == Plain(theirs);

    private static string Cut(string s) => s.Length > 70 ? s[..70] + "…" : s;

    // ───────────── pictures ─────────────

    private static void SideBySide(List<PlacedText> texts, Presentation deck, string reference, string file)
    {
        double w = deck.SlideSize.Width / 12700.0, h = deck.SlideSize.Height / 12700.0, scale = 1000 / w;
        var v = new DrawingVisual();
        using (var dc = v.RenderOpen())
        {
            dc.DrawRectangle(Brushes.Gray, null, new Rect(0, 0, 2012, h * scale));
            if (File.Exists(reference))
            {
                var bmp = new BitmapImage();
                bmp.BeginInit();
                bmp.CacheOption = BitmapCacheOption.OnLoad;
                bmp.UriSource = new Uri(Path.GetFullPath(reference));
                bmp.EndInit();
                dc.DrawImage(bmp, new Rect(0, 0, 1000, h * scale));
            }
            dc.PushTransform(new TranslateTransform(1012, 0));
            dc.DrawRectangle(Brushes.White, null, new Rect(0, 0, 1000, h * scale));
            dc.PushTransform(new ScaleTransform(scale, scale));
            foreach (var t in texts)
            {
                dc.PushTransform(new MatrixTransform(t.ToSlide));
                t.Flow.Draw(dc);
                dc.Pop();
            }
        }
        var target = new RenderTargetBitmap(2012, (int)Math.Ceiling(h * scale), 96, 96, PixelFormats.Pbgra32);
        target.Render(v);
        var png = new PngBitmapEncoder();
        png.Frames.Add(BitmapFrame.Create(target));
        Directory.CreateDirectory(Path.GetDirectoryName(file)!);
        using var s = File.Create(file);
        png.Save(s);
    }
}
