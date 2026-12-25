using BetterNotepad.Office;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Slides.Model;

/// <summary>A distance between lines or paragraphs: a share of the line height (1 = 100 %) or points.</summary>
public readonly record struct TextSpacing(double Value, bool IsShare)
{
    public static TextSpacing Share(double share) => new(share, true);
    public static TextSpacing Points(double points) => new(points, false);

    /// <summary>Reads a:lnSpc, a:spcBef or a:spcAft.</summary>
    internal static TextSpacing? Read(XElem? e) =>
        e?.Child("a:spcPct")?.Double("val") is { } share ? Share(share / 100000) : e?.Child("a:spcPts")?.Double("val") is { } points ? Points(points / 100) : null;
}

public enum TextAlign : byte { Left, Center, Right, Justify, JustifyLow, Distributed, ThaiDistributed }

/// <summary>A tab stop: points from the start of the text, "l", "ctr", "r", "dec".</summary>
public readonly record struct TabStop(double Position, string Align);

/// <summary>What stands in front of a paragraph.</summary>
public abstract record Bullet
{
    public static readonly Bullet None = new NoBullet();
}

public sealed record NoBullet : Bullet;

public sealed record CharBullet(string Char) : Bullet;

/// <summary>Automatic numbers; the scheme as the file names it ("arabicPeriod", "alphaLcParenR"…).</summary>
public sealed record NumberBullet(string Scheme, int StartAt = 1) : Bullet;

/// <summary>A small picture (a:blip).</summary>
public sealed record PictureBullet(XElem Blip) : Bullet
{
    /// <summary>The part the picture's relationship belongs to, when it comes from a style; null = that of the text.</summary>
    public string? Part { get; init; }
}

/// <summary>Where a click leads: a relationship of the part, an action ("ppaction://hlinksldjump"), or both.</summary>
public sealed record LinkTarget(string? RelId, string? Action, string? Tip)
{
    /// <summary>The text keeps its own color instead of the theme's color for links.</summary>
    public bool OwnColor { get; init; }

    internal static LinkTarget? Read(XElem? e) => e is null ? null
        : new LinkTarget(e["r:id"] is { Length: > 0 } id ? id : null, e["action"] is { Length: > 0 } a ? a : null, e["tooltip"] is { Length: > 0 } t ? t : null)
        {
            OwnColor = e.Child("a:extLst")?.Descendant("ahyp:hlinkClr")?["val"] == "tx",
        };
}

/// <summary>Character formatting as one place states it; null = says nothing. Colors and fills stay elements: what they mean depends on the slide.</summary>
public sealed record RunValues
{
    public static readonly RunValues Nothing = new();

    /// <summary>Points.</summary>
    public double? Size { get; init; }
    public bool? Bold { get; init; }
    public bool? Italic { get; init; }
    /// <summary>"sng", "dbl", "heavy", "dotted", "wavy"…; "none" = not underlined.</summary>
    public string? Underline { get; init; }
    /// <summary>"sngStrike", "dblStrike", "noStrike".</summary>
    public string? Strike { get; init; }
    /// <summary>"all", "small", "none".</summary>
    public string? Caps { get; init; }
    /// <summary>Raised (+) or lowered (−) as a share of the font size: 0.3 = superscript, −0.25 = subscript.</summary>
    public double? Baseline { get; init; }
    /// <summary>Extra space between characters in points.</summary>
    public double? Spacing { get; init; }
    /// <summary>Font size in points from which pairs are kerned; 0 = always.</summary>
    public double? Kerning { get; init; }
    public string? Language { get; init; }
    /// <summary>Fonts as written: a name or a slot of the theme ("+mn-lt").</summary>
    public string? Latin { get; init; }
    public string? EastAsian { get; init; }
    public string? Complex { get; init; }
    public string? Symbol { get; init; }
    /// <summary>a:solidFill, a:gradFill… of the letters.</summary>
    public XElem? Fill { get; init; }
    /// <summary>a:ln around the letters.</summary>
    public XElem? Outline { get; init; }
    /// <summary>a:effectLst.</summary>
    public XElem? Effects { get; init; }
    /// <summary>a:highlight.</summary>
    public XElem? Highlight { get; init; }
    /// <summary>a:uLn, a:uFill (or the elements that say "as the text").</summary>
    public XElem? UnderlineLine { get; init; }
    public XElem? UnderlineFill { get; init; }
    public LinkTarget? Click { get; init; }
    public LinkTarget? Hover { get; init; }

    internal static RunValues Read(XElem? e)
    {
        if (e is null) return Nothing;
        XElem? fill = null, line = null, effects = null, highlight = null, underlineLine = null, underlineFill = null;
        string? latin = null, ea = null, cs = null, sym = null;
        LinkTarget? click = null, hover = null;
        foreach (var c in e.Children)
            switch (c.Name)
            {
                case "a:noFill" or "a:solidFill" or "a:gradFill" or "a:blipFill" or "a:pattFill" or "a:grpFill": fill = c; break;
                case "a:ln": line = c; break;
                case "a:effectLst": effects = c; break;
                case "a:highlight": highlight = c; break;
                case "a:uLn" or "a:uLnTx": underlineLine = c; break;
                case "a:uFill" or "a:uFillTx": underlineFill = c; break;
                case "a:latin": latin = Face(c); break;
                case "a:ea": ea = Face(c); break;
                case "a:cs": cs = Face(c); break;
                case "a:sym": sym = Face(c); break;
                case "a:hlinkClick": click = LinkTarget.Read(c); break;
                case "a:hlinkMouseOver": hover = LinkTarget.Read(c); break;
            }
        return new RunValues
        {
            Size = e.Double("sz") / 100, Bold = e.Bool("b"), Italic = e.Bool("i"), Underline = e["u"], Strike = e["strike"], Caps = e["cap"], Baseline = e.Double("baseline") / 100000,
            Spacing = Spc(e["spc"]), Kerning = e.Double("kern") / 100, Language = e["lang"], Latin = latin, EastAsian = ea, Complex = cs, Symbol = sym, Fill = fill, Outline = line, Effects = effects,
            Highlight = highlight, UnderlineLine = underlineLine, UnderlineFill = underlineFill, Click = click, Hover = hover,
        };

        static string? Face(XElem c) => c["typeface"] is { Length: > 0 } f ? f : null;

        // hundredths of a point, or a measure with its unit
        static double? Spc(string? s) => s is null ? null
            : double.TryParse(s, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var v) ? v / 100 : XElem.ParseInt(s) / 20.0;
    }

    /// <summary>These values, and those of <paramref name="under"/> where these say nothing. Links are not passed on.</summary>
    internal RunValues Over(RunValues under) => ReferenceEquals(under, Nothing) ? this : new RunValues
    {
        Size = Size ?? under.Size, Bold = Bold ?? under.Bold, Italic = Italic ?? under.Italic, Underline = Underline ?? under.Underline, Strike = Strike ?? under.Strike, Caps = Caps ?? under.Caps,
        Baseline = Baseline ?? under.Baseline, Spacing = Spacing ?? under.Spacing, Kerning = Kerning ?? under.Kerning, Language = Language ?? under.Language, Latin = Latin ?? under.Latin,
        EastAsian = EastAsian ?? under.EastAsian, Complex = Complex ?? under.Complex, Symbol = Symbol ?? under.Symbol, Fill = Fill ?? under.Fill, Outline = Outline ?? under.Outline,
        Effects = Effects ?? under.Effects, Highlight = Highlight ?? under.Highlight, UnderlineLine = UnderlineLine ?? under.UnderlineLine, UnderlineFill = UnderlineFill ?? under.UnderlineFill,
        Click = Click, Hover = Hover,
    };
}

/// <summary>Paragraph formatting as one place states it; null = says nothing.</summary>
public sealed record ParaValues
{
    public static readonly ParaValues Nothing = new();

    public TextAlign? Align { get; init; }
    /// <summary>Points.</summary>
    public double? MarginLeft { get; init; }
    public double? MarginRight { get; init; }
    /// <summary>First line against the margin in points; negative = hanging.</summary>
    public double? Indent { get; init; }
    public double? DefaultTab { get; init; }
    public bool? RightToLeft { get; init; }
    /// <summary>"auto", "t", "ctr", "base", "b": how letters of different sizes stand in a line.</summary>
    public string? FontAlign { get; init; }
    public bool? BreakLatinWords { get; init; }
    public bool? BreakEastAsian { get; init; }
    public bool? HangingPunctuation { get; init; }
    public TextSpacing? LineSpacing { get; init; }
    public TextSpacing? Before { get; init; }
    public TextSpacing? After { get; init; }
    public Bullet? Bullet { get; init; }
    /// <summary>a:buClr, or a:buClrTx = the color of the text.</summary>
    public XElem? BulletColor { get; init; }
    /// <summary>a:buSzPct, a:buSzPts, or a:buSzTx = the size of the text.</summary>
    public XElem? BulletSize { get; init; }
    /// <summary>a:buFont, or a:buFontTx = the font of the text.</summary>
    public XElem? BulletFont { get; init; }
    public IReadOnlyList<TabStop>? Tabs { get; init; }
    /// <summary>a:defRPr of a style level.</summary>
    public RunValues Run { get; init; } = RunValues.Nothing;

    internal static ParaValues Read(XElem? e)
    {
        if (e is null) return Nothing;
        TextSpacing? line = null, before = null, after = null;
        Bullet? bullet = null;
        XElem? color = null, size = null, font = null;
        List<TabStop>? tabs = null;
        var run = RunValues.Nothing;
        foreach (var c in e.Children)
            switch (c.Name)
            {
                case "a:lnSpc": line = TextSpacing.Read(c); break;
                case "a:spcBef": before = TextSpacing.Read(c); break;
                case "a:spcAft": after = TextSpacing.Read(c); break;
                case "a:buClr" or "a:buClrTx": color = c; break;
                case "a:buSzPct" or "a:buSzPts" or "a:buSzTx": size = c; break;
                case "a:buFont" or "a:buFontTx": font = c; break;
                case "a:buNone": bullet = Bullet.None; break;
                case "a:buChar": bullet = new CharBullet(c["char"] is { Length: > 0 } s ? s : "•"); break;
                case "a:buAutoNum": bullet = new NumberBullet(c["type"] ?? "arabicPeriod", c.Int("startAt") ?? 1); break;
                case "a:buBlip": bullet = c.Child("a:blip") is { } blip ? new PictureBullet(blip) : new CharBullet("•"); break;
                case "a:tabLst": tabs = [.. c.ChildrenNamed("a:tab").Select(static t => new TabStop(Units.EmuToPt(t.Double("pos") ?? 0), t["algn"] ?? "l"))]; break;
                case "a:defRPr": run = RunValues.Read(c); break;
            }
        return new ParaValues
        {
            Align = e["algn"] switch
            {
                "l" => TextAlign.Left, "ctr" => TextAlign.Center, "r" => TextAlign.Right, "just" => TextAlign.Justify, "justLow" => TextAlign.JustifyLow, "dist" => TextAlign.Distributed,
                "thaiDist" => TextAlign.ThaiDistributed, _ => null,
            },
            MarginLeft = Pt("marL"), MarginRight = Pt("marR"), Indent = Pt("indent"), DefaultTab = Pt("defTabSz"), RightToLeft = e.Bool("rtl"), FontAlign = e["fontAlgn"], BreakLatinWords = e.Bool("latinLnBrk"),
            BreakEastAsian = e.Bool("eaLnBrk"), HangingPunctuation = e.Bool("hangingPunct"), LineSpacing = line, Before = before, After = after, Bullet = bullet, BulletColor = color, BulletSize = size, BulletFont = font,
            Tabs = tabs, Run = run,
        };

        double? Pt(string name) => e.Double(name) / Units.EmuPerPoint;
    }

    internal ParaValues Over(ParaValues under) => ReferenceEquals(under, Nothing) ? this : new ParaValues
    {
        Align = Align ?? under.Align, MarginLeft = MarginLeft ?? under.MarginLeft, MarginRight = MarginRight ?? under.MarginRight, Indent = Indent ?? under.Indent, DefaultTab = DefaultTab ?? under.DefaultTab,
        RightToLeft = RightToLeft ?? under.RightToLeft, FontAlign = FontAlign ?? under.FontAlign, BreakLatinWords = BreakLatinWords ?? under.BreakLatinWords, BreakEastAsian = BreakEastAsian ?? under.BreakEastAsian,
        HangingPunctuation = HangingPunctuation ?? under.HangingPunctuation, LineSpacing = LineSpacing ?? under.LineSpacing, Before = Before ?? under.Before, After = After ?? under.After,
        Bullet = Bullet ?? under.Bullet, BulletColor = BulletColor ?? under.BulletColor, BulletSize = BulletSize ?? under.BulletSize, BulletFont = BulletFont ?? under.BulletFont, Tabs = Tabs ?? under.Tabs,
        Run = Run.Over(under.Run),
    };
}

/// <summary>
/// The formatting of a stretch of text: its a:rPr word for word, so that everything unknown survives, with a typed view. Two with
/// the same text are equal. An empty one stands for a run without a:rPr.
/// </summary>
public sealed class RunProps : IEquatable<RunProps>
{
    public static readonly RunProps Empty = new("");

    private Fragment? _fragment;
    private RunValues? _values;

    internal RunProps(string xml) => Xml = xml;

    /// <summary>&lt;a:rPr …&gt; or "".</summary>
    public string Xml { get; }

    public RunValues Values => _values ??= Xml.Length == 0 ? RunValues.Nothing : RunValues.Read(Fragment.Element);

    internal Fragment Fragment => _fragment ??= Fragment.Parse(Xml.Length == 0 ? "<a:rPr/>" : Xml);

    /// <summary>From an a:rPr, a:endParaRPr or a:defRPr (the name does not matter here).</summary>
    internal static RunProps From(string xml)
    {
        if (xml.StartsWith("<a:rPr", StringComparison.Ordinal)) return xml is "<a:rPr/>" or "<a:rPr></a:rPr>" ? Empty : new RunProps(xml);
        return Named(xml, "a:rPr") is var renamed && renamed is "<a:rPr/>" or "<a:rPr></a:rPr>" ? Empty : new RunProps(renamed);
    }

    /// <summary>The same as another element, "" when there is nothing to say.</summary>
    internal string As(string name) => Xml.Length == 0 ? "" : Named(Xml, name);

    /// <summary>The element under another name.</summary>
    internal static string Named(string xml, string name)
    {
        var end = xml.IndexOfAny([' ', '>', '/', '\t', '\r', '\n']);
        var old = xml.AsSpan(1, end - 1);
        if (old.SequenceEqual(name)) return xml;
        var close = xml.LastIndexOf("</", StringComparison.Ordinal);
        return close > 0 && xml.AsSpan(close + 2).StartsWith(old) && !xml.EndsWith("/>", StringComparison.Ordinal)
            ? string.Concat("<", name, xml.AsSpan(end, close - end), "</" + name + ">") : string.Concat("<", name, xml.AsSpan(end));
    }

    public bool Equals(RunProps? other) => other is not null && (ReferenceEquals(this, other) || Xml == other.Xml);

    public override bool Equals(object? obj) => Equals(obj as RunProps);

    public override int GetHashCode() => Xml.GetHashCode(StringComparison.Ordinal);

    public override string ToString() => Xml;
}

/// <summary>The formatting of a paragraph: its a:pPr word for word with a typed view.</summary>
public sealed class ParaProps : IEquatable<ParaProps>
{
    public static readonly ParaProps Empty = new("");

    private Fragment? _fragment;
    private ParaValues? _values;
    private int _level = -1;

    internal ParaProps(string xml) => Xml = xml;

    /// <summary>&lt;a:pPr …&gt; or "".</summary>
    public string Xml { get; }

    public ParaValues Values => _values ??= Xml.Length == 0 ? ParaValues.Nothing : ParaValues.Read(Fragment.Element);

    /// <summary>0 … 8.</summary>
    public int Level => _level >= 0 ? _level : _level = Xml.Length == 0 ? 0 : Math.Clamp(Fragment.Element.Int("lvl") ?? 0, 0, 8);

    internal Fragment Fragment => _fragment ??= Fragment.Parse(Xml.Length == 0 ? "<a:pPr/>" : Xml);

    internal static ParaProps From(string xml) => xml is "" or "<a:pPr/>" or "<a:pPr></a:pPr>" ? Empty : new ParaProps(xml);

    public bool Equals(ParaProps? other) => other is not null && (ReferenceEquals(this, other) || Xml == other.Xml);

    public override bool Equals(object? obj) => Equals(obj as ParaProps);

    public override int GetHashCode() => Xml.GetHashCode(StringComparison.Ordinal);

    public override string ToString() => Xml;
}
