using System.Globalization;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Fonts;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Wpf.Drawing;

/// <summary>The formatting of a run of DrawingML text (a:rPr) with everything it inherits filled in.</summary>
internal sealed record TextLook
{
    public string Family { get; init; } = "Calibri";
    public double Size { get; init; } = 18;
    public bool Bold { get; init; }
    public bool Italic { get; init; }
    public bool Underline { get; init; }
    public bool DoubleLine { get; init; }
    public bool Strike { get; init; }
    /// <summary>Raised (positive) or lowered, as a part of the size.</summary>
    public double Baseline { get; init; }
    public double Spacing { get; init; }
    public bool Caps { get; init; }
    public Fill Fill { get; init; } = new SolidFill(Rgba.Black);
    public LineLook Outline { get; init; } = LineLook.None;
    public ShadowLook? Shadow { get; init; }

    public FontFace Face => FontLibrary.Get(Family, Bold, Italic);

    public Rgba Color => Fill switch { SolidFill s => s.Color, GradientFill g => g.Stops[0].Color, PatternFill p => p.Foreground, _ => new Rgba(0) };

    /// <summary>This look changed by an a:rPr, a:defRPr or a:endParaRPr.</summary>
    public TextLook With(XElem? p, Theme theme)
    {
        if (p is null) return this;
        var r = this;
        if (p.Double("sz") is { } sz and > 0) r = r with { Size = sz / 100 };
        if (p.Bool("b") is { } b) r = r with { Bold = b };
        if (p.Bool("i") is { } i) r = r with { Italic = i };
        if (p["u"] is { } u) r = r with { Underline = u != "none", DoubleLine = u is "dbl" or "wavyDbl" };
        if (p["strike"] is { } st) r = r with { Strike = st != "noStrike" };
        if (p.Double("baseline") is { } bl) r = r with { Baseline = bl / 100000 };
        if (p.Double("spc") is { } spc) r = r with { Spacing = spc / 100 };
        if (p["cap"] is { } cap) r = r with { Caps = cap is "all" or "small" };
        if (p.Child("a:latin")?["typeface"] is { Length: > 0 } f) r = r with { Family = FontOf(f, theme) };
        if (ShapeLook.FillOf(p, theme) is { } fill) r = r with { Fill = fill };
        if (p.Child("a:ln") is { } ln) r = r with { Outline = ShapeLook.ReadLine(ln, theme, null, null) };
        if (p.Child("a:effectLst") is { } fx) r = r with { Shadow = ShapeLook.ReadShadow(fx, theme, null) };
        return r;
    }

    /// <summary>"+mn-lt" and "+mj-lt" name the theme's fonts.</summary>
    public static string FontOf(string typeface, Theme theme) => typeface switch
    {
        "+mn-lt" or "+mn-ea" or "+mn-cs" => theme.MinorLatin, "+mj-lt" or "+mj-ea" or "+mj-cs" => theme.MajorLatin, _ => typeface,
    };
}

/// <summary>
/// Lays out DrawingML text (a:txBody of shapes in sheets and diagrams, a:p paragraphs of charts): paragraphs, bullets, alignment,
/// line spacing, breaking at spaces. Simple on purpose: the text of a label, not of a document.
/// </summary>
public sealed class DrawingTextLayout(Theme theme) : ITextLayout
{
    /// <summary>The size of text that names none.</summary>
    public double DefaultSize { get; init; } = 18;

    public IPiece Layout(XElem content, double width, Rgba? defaultColor) =>
        Build(content, width, new TextLook { Family = theme.MinorLatin, Size = DefaultSize, Fill = new SolidFill(defaultColor ?? theme.Color("tx1") ?? Rgba.Black) });

    /// <param name="align">Alignment of paragraphs that name none: "l", "ctr", "r".</param>
    internal RichText Build(XElem content, double width, TextLook look, string align = "l")
    {
        var body = content.Child("a:bodyPr");
        double scale = 1, less = 0;
        if (body?.Child("a:normAutofit") is { } fit)
        {
            scale = (fit.Double("fontScale") ?? 100000) / 100000;
            less = (fit.Double("lnSpcReduction") ?? 0) / 100000;
        }
        var wrap = body?["wrap"] != "none";
        var styles = content.Child("a:lstStyle");
        var result = new RichText(double.IsFinite(width) ? width : 0, content);
        var numbers = new Dictionary<int, int>();
        double y = 0;
        var first = true;
        var number = -1;
        foreach (var p in content.ChildrenNamed("a:p"))
        {
            number++;
            var pPr = p.Child("a:pPr");
            var level = pPr?.Int("lvl") ?? 0;
            var style = styles?.Child($"a:lvl{level + 1}pPr") ?? styles?.Child("a:defPPr");
            var baseLook = look.With(style?.Child("a:defRPr"), theme).With(pPr?.Child("a:defRPr"), theme);

            string text = "";
            var runs = new List<(int End, TextLook Look)>();
            foreach (var c in p.Children)
            {
                if (c.Name is "a:r" or "a:fld")
                {
                    var l = baseLook.With(c.Child("a:rPr"), theme);
                    var t = (c.Child("a:t")?.Text ?? "").Replace('\v', '\n'); // Excel breaks the line at a line feed inside a run
                    Add(l.Caps ? t.ToUpper(CultureInfo.CurrentCulture) : t, l);
                }
                else if (c.Name == "a:br") Add("\n", baseLook.With(c.Child("a:rPr"), theme));
            }
            if (text.Length == 0) runs.Add((0, baseLook.With(p.Child("a:endParaRPr"), theme)));

            double left = Emu("marL"), indent = Emu("indent"), right = Emu("marR");
            var how = pPr?["algn"] ?? style?["algn"] ?? align;
            if (!first) y += Space("a:spcBef", runs[0].Look.Size);

            // the bullet
            TextLine? bullet = null;
            var look0 = runs[0].Look;
            var bu = new[] { pPr, style }.SelectMany(e => e?.Children ?? []).FirstOrDefault(c => c.Name is "a:buChar" or "a:buAutoNum" or "a:buNone");
            if (bu is { Name: "a:buChar" or "a:buAutoNum" } && text.Length > 0)
            {
                var source = pPr?.Child("a:buFont") ?? style?.Child("a:buFont");
                var family = source?["typeface"] is { } bf ? TextLook.FontOf(bf, theme) : look0.Family;
                var mark = bu["char"] ?? "•";
                if (bu.Name == "a:buAutoNum")
                {
                    var n = numbers[level] = numbers.TryGetValue(level, out var last) ? last + 1 : bu.Int("startAt") ?? 1;
                    mark = Number(bu["type"] ?? "arabicPeriod", n);
                }
                var color = theme.ColorIn(pPr?.Child("a:buClr") ?? style?.Child("a:buClr")) ?? look0.Color;
                var size = look0.Size * scale * ((pPr?.Child("a:buSzPct") ?? style?.Child("a:buSzPct"))?.Double("val") is { } pct ? pct / 100000 : 1);
                bullet = TextLine.Of(mark, FontLibrary.Get(family, look0.Bold, look0.Italic), size, Paint.Solid(color));
            }
            else numbers.Remove(level);

            // widths of all characters, then greedy lines
            var w = new double[text.Length];
            for (int i = 0, r = 0; i < text.Length; i++)
            {
                while (i >= runs[r].End) r++;
                var l = runs[r].Look;
                if (char.IsLowSurrogate(text[i]) && i > 0) continue;
                w[i] = TextLine.Measure(text.AsSpan(i, char.IsHighSurrogate(text[i]) && i + 1 < text.Length ? 2 : 1), l.Face, SizeOf(l) * scale, l.Spacing);
            }
            result.Add(new LaidParagraph(text, w, runs, how));
            var start = 0;
            var firstLine = true;
            do
            {
                var x0 = left + (firstLine ? indent : 0);
                if (bullet is not null && firstLine) x0 = Math.Max(left, x0 + bullet.Width + 1);
                var room = wrap && double.IsFinite(width) ? width - right - x0 : double.PositiveInfinity;
                int at = start, breakAt = -1;
                double x = 0;
                var next = -1;
                for (; at < text.Length; at++)
                {
                    if (text[at] == '\n') { next = at + 1; break; }
                    if (text[at] == '\t') w[at] = 72 - (x0 + x) % 72;
                    if (x + w[at] > room + 0.01 && !char.IsWhiteSpace(text[at]) && at > start)
                    {
                        if (breakAt > start) at = breakAt;
                        next = at;
                        break;
                    }
                    x += w[at];
                    if (text[at] is ' ' or '\t' or '-' or '–' or '—' || text[at] is >= '\u2E80' and < '\uFB00') breakAt = at + 1;
                }
                var end = Math.Min(at, text.Length);
                var shown = end;
                while (shown > start && text[shown - 1] == ' ') shown--;
                double lineWidth = 0;
                for (var i = start; i < shown; i++) lineWidth += w[i];

                double ascent = 0, height = 0;
                var pieces = new List<(TextLine Text, TextLook Look, double X)>();
                double px = 0;
                for (int i = start, r = 0; i < Math.Max(shown, start + 1); )
                {
                    while (r < runs.Count - 1 && i >= runs[r].End) r++;
                    var l = runs[r].Look;
                    var stop = Math.Min(shown, Math.Max(runs[r].End, i));
                    var face = l.Face;
                    ascent = Math.Max(ascent, face.Ascent * l.Size * scale);
                    height = Math.Max(height, face.LineHeight * l.Size * scale);
                    if (stop <= i) break;
                    // tabs only move the pen
                    var tab = text.IndexOf('\t', i, stop - i);
                    if (tab == i) { px += w[i]; i++; continue; }
                    if (tab > 0) stop = tab;
                    var t = TextLine.Of(text[i..stop], face, SizeOf(l) * scale, Paint.Solid(l.Color), l.Spacing);
                    pieces.Add((t, l, px));
                    px += t.Width;
                    i = stop;
                }

                var spacing = (pPr?.Child("a:lnSpc") ?? style?.Child("a:lnSpc")) is { } ls
                    ? ls.Child("a:spcPts")?.Double("val") is { } pts ? pts / 100 : height * Math.Max(((ls.Child("a:spcPct")?.Double("val") ?? 100000) / 100000) - less, 0.2)
                    : height * (1 - less);
                var full = double.IsFinite(width) ? width : lineWidth + left + right;
                var x1 = how switch { "ctr" => x0 + (full - right - x0 - lineWidth) / 2, "r" => full - right - lineWidth, _ => x0 };
                var baseline = y + spacing - (height - ascent); // the space that spacing adds goes above the line
                if (bullet is not null && firstLine) result.Add(bullet, look0, Math.Max(left + indent, 0) + (x1 - x0), baseline);
                foreach (var (t, l, offset) in pieces) result.Add(t, l, x1 + offset, baseline - l.Baseline * l.Size * scale);
                result.Line(x1, lineWidth, baseline);
                if (!wrap) result.NeededWidth = Math.Max(result.NeededWidth, x0 + w.Skip(start).Take(end - start).Sum() + right);
                result.Add(new LaidLine(number, start, end, next < 0 ? text.Length : next, x1, y, y + spacing, baseline, how));
                y += spacing;
                firstLine = false;
                start = next < 0 ? text.Length : next;
                if (next < 0) break;
                if (start < text.Length && next == at) while (start < text.Length && text[start] == ' ') start++;
            }
            while (start <= text.Length);
            y += Space("a:spcAft", runs[0].Look.Size);
            first = false;

            void Add(string t, TextLook l)
            {
                if (t.Length == 0) return;
                text += t;
                runs.Add((text.Length, l));
            }

            double Emu(string name) => (pPr?.Double(name) ?? style?.Double(name) ?? 0) / Units.EmuPerPoint;

            double Space(string name, double size) => (pPr?.Child(name) ?? style?.Child(name)) is { } s
                ? s.Child("a:spcPts")?.Double("val") is { } pts ? pts / 100 : (s.Child("a:spcPct")?.Double("val") ?? 0) / 100000 * size * scale * 1.2 : 0;
        }
        result.Height = y;
        return result;

        static double SizeOf(TextLook l) => l.Baseline == 0 ? l.Size : l.Size * 2 / 3;
    }

    private static string Number(string type, int n)
    {
        var s = type.StartsWith("alphaLc", StringComparison.Ordinal) ? Letters(n).ToLowerInvariant() : type.StartsWith("alphaUc", StringComparison.Ordinal) ? Letters(n)
            : type.StartsWith("romanLc", StringComparison.Ordinal) ? Roman(n).ToLowerInvariant() : type.StartsWith("romanUc", StringComparison.Ordinal) ? Roman(n) : n.ToString(CultureInfo.InvariantCulture);
        return type.EndsWith("ParenBoth", StringComparison.Ordinal) ? $"({s})" : type.EndsWith("ParenR", StringComparison.Ordinal) ? s + ")" : type.EndsWith("Plain", StringComparison.Ordinal) ? s : s + ".";

        static string Letters(int n) => new((char)('A' + (n - 1) % 26), (n - 1) / 26 + 1);

        static string Roman(int n)
        {
            var r = "";
            foreach (var (v, t) in new[] { (1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I") })
                while (n >= v) { r += t; n -= v; }
            return r;
        }
    }
}

/// <summary>Text laid out by <see cref="DrawingTextLayout"/>: runs at fixed places.</summary>
internal sealed partial class RichText(double width, XElem content) : IEditableText
{
    private readonly List<(TextLine Text, TextLook Look, double X, double Y)> _runs = [];

    public double Width => width;
    public double Height { get; internal set; }
    public double Baseline { get; private set; } = double.NaN;

    /// <summary>The width of the widest line.</summary>
    public double NaturalWidth { get; private set; }

    /// <summary>The width a box needs for text that does not wrap: with the indents and the spaces at the end.</summary>
    public double NeededWidth { get; internal set; }

    internal void Add(TextLine t, TextLook look, double x, double baseline) => _runs.Add((t, look, x, baseline));

    internal void Line(double x, double w, double baseline)
    {
        if (double.IsNaN(Baseline)) Baseline = baseline;
        NaturalWidth = Math.Max(NaturalWidth, w);
    }

    public void Draw(DrawingContext dc)
    {
        foreach (var (t, look, x, y) in _runs)
        {
            if (look.Outline.Visible || look.Fill is GradientFill or PatternFill or NoFill)
            {
                var box = new Rect(x, y - t.Ascent, Math.Max(t.Width, 0.1), t.Ascent + t.Descent);
                var letters = t.Outline(x, y);
                if (look.Shadow is { } shadow) Paint.DrawShadow(dc, letters, shadow with { Blur = 0, Color = Rgba.From((byte)(shadow.Color.A * 0.7), shadow.Color.R, shadow.Color.G, shadow.Color.B) }, box, 0);
                dc.DrawGeometry(Paint.Brush(look.Fill, box), Paint.Pen(look.Outline, box), letters);
            }
            else t.Draw(dc, x, y);
            if (!look.Underline && !look.Strike) continue;
            var face = look.Face;
            var brush = Paint.Solid(look.Color);
            if (look.Underline)
            {
                double thick = Math.Max(face.UnderlineSize * t.Size, 0.5), at = y + face.UnderlinePosition * t.Size;
                dc.DrawRectangle(brush, null, new Rect(x, at, t.Width, thick));
                if (look.DoubleLine) dc.DrawRectangle(brush, null, new Rect(x, at + thick * 2, t.Width, thick));
            }
            if (look.Strike) dc.DrawRectangle(brush, null, new Rect(x, y - face.StrikePosition * t.Size, t.Width, Math.Max(face.StrikeSize * t.Size, 0.5)));
        }
    }
}
