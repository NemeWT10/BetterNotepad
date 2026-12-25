using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Word.Model;

// Properties as written in the file: null = not set here (a style or the document default decides). All records are immutable
// and compare by value, so equal ones can share one instance (PropPool) and results can be cached per instance.
// "Extra" = the raw XML of children this app does not model; it is written back untouched.

/// <summary>A color of Word: automatic, fixed, or a theme color with a tint / shade.</summary>
public readonly record struct WColor(bool Auto, Rgba? Rgb, string? Theme = null, string? Tint = null, string? Shade = null)
{
    public static readonly WColor Automatic = new(true, null);

    public static WColor Of(Rgba c) => new(false, c);

    /// <summary>The color to draw with; null = automatic (black, or white on a dark ground).</summary>
    public Rgba? Resolve(Theme theme) =>
        Theme is not null && theme.Color(Theme) is { } t ? ColorMath.WordTintShade(t, Tint, Shade) : Auto ? null : Rgb;
}

/// <summary>A border line: size in eighths of a point, space in points. Style "nil" / "none" = no line (and overrides an inherited one).</summary>
public sealed record WBorder(string Style, WColor Color, int Size, int Space, bool Shadow = false)
{
    public static readonly WBorder None = new("nil", WColor.Automatic, 0, 0);

    public bool Visible => Style is not ("nil" or "none");
}

/// <summary>Shading: pattern, its color and the fill behind it.</summary>
public sealed record WShading(string Pattern, WColor Color, WColor Fill);

/// <summary>Four sides plus "between" (paragraphs) or inside lines (tables).</summary>
public sealed record WBorders
{
    public WBorder? Top { get; init; }
    public WBorder? Left { get; init; }
    public WBorder? Bottom { get; init; }
    public WBorder? Right { get; init; }
    public WBorder? Between { get; init; }
    public WBorder? Bar { get; init; }
    public WBorder? InsideH { get; init; }
    public WBorder? InsideV { get; init; }
    public WBorder? DiagonalDown { get; init; }
    public WBorder? DiagonalUp { get; init; }
}

/// <summary>Font names per script; the Theme variants ("minorHAnsi") win over the names.</summary>
public sealed record WFonts
{
    public string? Ascii { get; init; }
    public string? HAnsi { get; init; }
    public string? EastAsia { get; init; }
    public string? Complex { get; init; }
    public string? AsciiTheme { get; init; }
    public string? HAnsiTheme { get; init; }
    public string? EastAsiaTheme { get; init; }
    public string? ComplexTheme { get; init; }
    public string? Hint { get; init; }

    /// <summary>One font for everything (picked in the toolbar).</summary>
    public static WFonts All(string name) => new() { Ascii = name, HAnsi = name, EastAsia = name, Complex = name };
}

/// <summary>Formatting of a stretch of text (w:rPr).</summary>
public sealed record RunProps
{
    public static readonly RunProps Empty = new();

    public string? Style { get; init; }
    public WFonts? Fonts { get; init; }
    public bool? Bold { get; init; }
    public bool? Italic { get; init; }
    public bool? BoldComplex { get; init; }
    public bool? ItalicComplex { get; init; }
    /// <summary>"single", "double", "dotted", "wave", "words"…; "none" switches an inherited one off.</summary>
    public string? Underline { get; init; }
    public WColor? UnderlineColor { get; init; }
    public bool? Strike { get; init; }
    public bool? DoubleStrike { get; init; }
    public bool? Caps { get; init; }
    public bool? SmallCaps { get; init; }
    public bool? Hidden { get; init; }
    public bool? Outline { get; init; }
    public bool? Shadow { get; init; }
    public bool? Emboss { get; init; }
    public bool? Imprint { get; init; }
    public WColor? Color { get; init; }
    /// <summary>Font size in half points.</summary>
    public int? Size { get; init; }
    public int? SizeComplex { get; init; }
    /// <summary>"yellow", "darkBlue"…; "none".</summary>
    public string? Highlight { get; init; }
    public WShading? Shading { get; init; }
    public WBorder? Border { get; init; }
    /// <summary>"superscript", "subscript", "baseline".</summary>
    public string? VertAlign { get; init; }
    /// <summary>Raised (+) or lowered (−) in half points.</summary>
    public int? Position { get; init; }
    /// <summary>Extra space after each character in twips.</summary>
    public int? Spacing { get; init; }
    /// <summary>Character width in percent.</summary>
    public int? Scale { get; init; }
    /// <summary>Kern pairs from this size on (half points); 0 = never.</summary>
    public int? Kern { get; init; }
    /// <summary>Ligatures (w14:ligatures): "standard", "none"…</summary>
    public string? Ligatures { get; init; }
    public bool? RightToLeft { get; init; }
    public bool? ComplexScript { get; init; }
    public bool? NoProof { get; init; }
    public string? Lang { get; init; }
    public string? LangEastAsia { get; init; }
    public string? LangComplex { get; init; }
    public string? Extra { get; init; }

    /// <summary>This formatting with everything <paramref name="over"/> sets on top.</summary>
    public RunProps With(RunProps over)
    {
        if (ReferenceEquals(over, Empty) || over == Empty) return this;
        if (this == Empty) return over;
        return new RunProps
        {
            Style = over.Style ?? Style,
            Fonts = Merge(Fonts, over.Fonts),
            Bold = over.Bold ?? Bold, Italic = over.Italic ?? Italic,
            BoldComplex = over.BoldComplex ?? BoldComplex, ItalicComplex = over.ItalicComplex ?? ItalicComplex,
            Underline = over.Underline ?? Underline,
            UnderlineColor = over.UnderlineColor ?? UnderlineColor,
            Strike = over.Strike ?? Strike, DoubleStrike = over.DoubleStrike ?? DoubleStrike,
            Caps = over.Caps ?? Caps, SmallCaps = over.SmallCaps ?? SmallCaps, Hidden = over.Hidden ?? Hidden,
            Outline = over.Outline ?? Outline, Shadow = over.Shadow ?? Shadow, Emboss = over.Emboss ?? Emboss, Imprint = over.Imprint ?? Imprint,
            Color = over.Color ?? Color, Size = over.Size ?? Size, SizeComplex = over.SizeComplex ?? SizeComplex,
            Highlight = over.Highlight ?? Highlight, Shading = over.Shading ?? Shading, Border = over.Border ?? Border,
            VertAlign = over.VertAlign ?? VertAlign, Position = over.Position ?? Position, Spacing = over.Spacing ?? Spacing,
            Scale = over.Scale ?? Scale, Kern = over.Kern ?? Kern, Ligatures = over.Ligatures ?? Ligatures,
            RightToLeft = over.RightToLeft ?? RightToLeft, ComplexScript = over.ComplexScript ?? ComplexScript, NoProof = over.NoProof ?? NoProof,
            Lang = over.Lang ?? Lang, LangEastAsia = over.LangEastAsia ?? LangEastAsia, LangComplex = over.LangComplex ?? LangComplex,
            Extra = over.Extra ?? Extra,
        };
    }

    internal static WFonts? Merge(WFonts? under, WFonts? over)
    {
        if (over is null) return under;
        if (under is null) return over;
        // a name set on top also beats a theme font from below
        return new WFonts
        {
            Ascii = over.Ascii ?? under.Ascii, AsciiTheme = over.AsciiTheme ?? (over.Ascii is null ? under.AsciiTheme : null),
            HAnsi = over.HAnsi ?? under.HAnsi, HAnsiTheme = over.HAnsiTheme ?? (over.HAnsi is null ? under.HAnsiTheme : null),
            EastAsia = over.EastAsia ?? under.EastAsia, EastAsiaTheme = over.EastAsiaTheme ?? (over.EastAsia is null ? under.EastAsiaTheme : null),
            Complex = over.Complex ?? under.Complex, ComplexTheme = over.ComplexTheme ?? (over.Complex is null ? under.ComplexTheme : null),
            Hint = over.Hint ?? under.Hint,
        };
    }
}

public enum ParaAlign { Left, Center, Right, Justify, Distribute }

public enum LineRule { Auto, AtLeast, Exact }

/// <summary>A tab stop: position in twips; Kind "left", "center", "right", "decimal", "bar", "num" or "clear"; Leader "dot", "hyphen", "underscore", "middleDot", "heavy" or null.</summary>
public readonly record struct TabStop(int Position, string Kind, string? Leader);

/// <summary>Tab stops comparing by content.</summary>
public sealed record TabStops(params TabStop[] Items)
{
    public bool Equals(TabStops? other) => other is not null && Items.AsSpan().SequenceEqual(other.Items);

    public override int GetHashCode()
    {
        var h = new HashCode();
        foreach (var t in Items) h.Add(t);
        return h.ToHashCode();
    }
}

/// <summary>A text frame / drop cap (w:framePr). Measures in twips.</summary>
public sealed record FrameProps
{
    public string? DropCap { get; init; }
    public int? Lines { get; init; }
    public int? Width { get; init; }
    public int? Height { get; init; }
    public string? HeightRule { get; init; }
    public int HSpace { get; init; }
    public int VSpace { get; init; }
    public string? Wrap { get; init; }
    public string? HAnchor { get; init; }
    public string? VAnchor { get; init; }
    public int? X { get; init; }
    public string? XAlign { get; init; }
    public int? Y { get; init; }
    public string? YAlign { get; init; }
    public bool AnchorLock { get; init; }
}

/// <summary>Paragraph formatting (w:pPr without the section). Measures in twips unless said otherwise.</summary>
public sealed record ParaProps
{
    public static readonly ParaProps Empty = new();

    public string? Style { get; init; }
    public ParaAlign? Align { get; init; }
    /// <summary>Indents of the start / end side (left / right in left-to-right text).</summary>
    public int? IndentStart { get; init; }
    public int? IndentEnd { get; init; }
    /// <summary>First line: positive = indented, negative = hanging.</summary>
    public int? IndentFirst { get; init; }
    /// <summary>Indents in hundredths of a character (East Asian documents); win over the twips.</summary>
    public int? IndentStartChars { get; init; }
    public int? IndentEndChars { get; init; }
    public int? IndentFirstChars { get; init; }
    public int? SpaceBefore { get; init; }
    public int? SpaceAfter { get; init; }
    /// <summary>In hundredths of a line; wins over the twips.</summary>
    public int? SpaceBeforeLines { get; init; }
    public int? SpaceAfterLines { get; init; }
    public bool? SpaceBeforeAuto { get; init; }
    public bool? SpaceAfterAuto { get; init; }
    /// <summary>Line spacing: 240ths of a line for Auto, twips otherwise.</summary>
    public int? Line { get; init; }
    public LineRule? LineRule { get; init; }
    public bool? KeepNext { get; init; }
    public bool? KeepLines { get; init; }
    public bool? PageBreakBefore { get; init; }
    public bool? WidowControl { get; init; }
    public bool? ContextualSpacing { get; init; }
    public bool? SuppressLineNumbers { get; init; }
    public bool? SuppressHyphens { get; init; }
    public bool? SnapToGrid { get; init; }
    public bool? RightToLeft { get; init; }
    public bool? MirrorIndents { get; init; }
    public bool? WordWrap { get; init; }
    public bool? AutoSpaceDE { get; init; }
    public bool? AutoSpaceDN { get; init; }
    /// <summary>0 = heading 1 … 8, 9 = body text.</summary>
    public int? OutlineLevel { get; init; }
    /// <summary>List: 0 = switched off here.</summary>
    public int? NumId { get; init; }
    public int? NumLevel { get; init; }
    public TabStops? Tabs { get; init; }
    public WBorders? Borders { get; init; }
    public WShading? Shading { get; init; }
    public string? TextAlignment { get; init; }
    public string? TextDirection { get; init; }
    public FrameProps? Frame { get; init; }
    /// <summary>Conditional table formatting recorded by Word (w:cnfStyle); only written back.</summary>
    public string? Extra { get; init; }

    public ParaProps With(ParaProps over)
    {
        if (ReferenceEquals(over, Empty) || over == Empty) return this;
        if (this == Empty) return over;
        return new ParaProps
        {
            Style = over.Style ?? Style, Align = over.Align ?? Align,
            IndentStart = over.IndentStart ?? IndentStart, IndentEnd = over.IndentEnd ?? IndentEnd, IndentFirst = over.IndentFirst ?? IndentFirst,
            IndentStartChars = over.IndentStartChars ?? (over.IndentStart is null ? IndentStartChars : null),
            IndentEndChars = over.IndentEndChars ?? (over.IndentEnd is null ? IndentEndChars : null),
            IndentFirstChars = over.IndentFirstChars ?? (over.IndentFirst is null ? IndentFirstChars : null),
            SpaceBefore = over.SpaceBefore ?? SpaceBefore, SpaceAfter = over.SpaceAfter ?? SpaceAfter,
            SpaceBeforeLines = over.SpaceBeforeLines ?? (over.SpaceBefore is null ? SpaceBeforeLines : null),
            SpaceAfterLines = over.SpaceAfterLines ?? (over.SpaceAfter is null ? SpaceAfterLines : null),
            SpaceBeforeAuto = over.SpaceBeforeAuto ?? (over.SpaceBefore is null ? SpaceBeforeAuto : null),
            SpaceAfterAuto = over.SpaceAfterAuto ?? (over.SpaceAfter is null ? SpaceAfterAuto : null),
            Line = over.Line ?? Line, LineRule = over.LineRule ?? (over.Line is null ? LineRule : Model.LineRule.Auto),
            KeepNext = over.KeepNext ?? KeepNext, KeepLines = over.KeepLines ?? KeepLines, PageBreakBefore = over.PageBreakBefore ?? PageBreakBefore,
            WidowControl = over.WidowControl ?? WidowControl, ContextualSpacing = over.ContextualSpacing ?? ContextualSpacing,
            SuppressLineNumbers = over.SuppressLineNumbers ?? SuppressLineNumbers, SuppressHyphens = over.SuppressHyphens ?? SuppressHyphens,
            SnapToGrid = over.SnapToGrid ?? SnapToGrid, RightToLeft = over.RightToLeft ?? RightToLeft, MirrorIndents = over.MirrorIndents ?? MirrorIndents,
            WordWrap = over.WordWrap ?? WordWrap, AutoSpaceDE = over.AutoSpaceDE ?? AutoSpaceDE, AutoSpaceDN = over.AutoSpaceDN ?? AutoSpaceDN,
            OutlineLevel = over.OutlineLevel ?? OutlineLevel, NumId = over.NumId ?? NumId, NumLevel = over.NumLevel ?? NumLevel,
            Tabs = MergeTabs(Tabs, over.Tabs), Borders = MergeBorders(Borders, over.Borders), Shading = over.Shading ?? Shading,
            TextAlignment = over.TextAlignment ?? TextAlignment, TextDirection = over.TextDirection ?? TextDirection,
            Frame = over.Frame ?? Frame, Extra = over.Extra ?? Extra,
        };
    }

    /// <summary>Tab stops add up through styles; "clear" removes one from below.</summary>
    internal static TabStops? MergeTabs(TabStops? under, TabStops? over)
    {
        if (over is null) return under;
        if (under is null) return over;
        var byPos = new SortedDictionary<int, TabStop>();
        foreach (var t in under.Items) byPos[t.Position] = t;
        foreach (var t in over.Items) byPos[t.Position] = t;
        return new TabStops([.. byPos.Values]);
    }

    internal static WBorders? MergeBorders(WBorders? under, WBorders? over)
    {
        if (over is null) return under;
        if (under is null) return over;
        return new WBorders
        {
            Top = over.Top ?? under.Top, Left = over.Left ?? under.Left, Bottom = over.Bottom ?? under.Bottom, Right = over.Right ?? under.Right,
            Between = over.Between ?? under.Between, Bar = over.Bar ?? under.Bar, InsideH = over.InsideH ?? under.InsideH, InsideV = over.InsideV ?? under.InsideV,
            DiagonalDown = over.DiagonalDown ?? under.DiagonalDown, DiagonalUp = over.DiagonalUp ?? under.DiagonalUp,
        };
    }
}

/// <summary>A width in a table: Type "dxa" (twips), "pct" (fiftieths of a percent), "auto" or "nil".</summary>
public readonly record struct WWidth(int Value, string Type)
{
    public static readonly WWidth Auto = new(0, "auto");
}

/// <summary>Cell margins in twips; null = not set here.</summary>
public sealed record WMargins(int? Top, int? Left, int? Bottom, int? Right);

/// <summary>Where a floating table sits (w:tblpPr). Twips.</summary>
public sealed record TablePosition
{
    public int LeftFromText { get; init; }
    public int RightFromText { get; init; }
    public int TopFromText { get; init; }
    public int BottomFromText { get; init; }
    public string HAnchor { get; init; } = "margin";
    public string VAnchor { get; init; } = "page";
    public int X { get; init; }
    public string? XAlign { get; init; }
    public int Y { get; init; }
    public string? YAlign { get; init; }
}

/// <summary>Which special parts of a table style apply (w:tblLook).</summary>
[Flags]
public enum TableLook
{
    None = 0, FirstRow = 1, LastRow = 2, FirstColumn = 4, LastColumn = 8, NoRowBands = 16, NoColumnBands = 32,
}

/// <summary>Table formatting (w:tblPr).</summary>
public sealed record TableProps
{
    public static readonly TableProps Empty = new();

    public string? Style { get; init; }
    public WWidth? Width { get; init; }
    public ParaAlign? Align { get; init; }
    public int? Indent { get; init; }
    public int? CellSpacing { get; init; }
    public WBorders? Borders { get; init; }
    public WShading? Shading { get; init; }
    public WMargins? CellMargins { get; init; }
    /// <summary>Column widths as given (fixed) or fitted to the content.</summary>
    public bool? FixedLayout { get; init; }
    public bool? RightToLeft { get; init; }
    public TablePosition? Position { get; init; }
    public bool? NoOverlap { get; init; }
    public int? RowBandSize { get; init; }
    public int? ColumnBandSize { get; init; }
    public TableLook? Look { get; init; }
    public string? Extra { get; init; }

    public TableProps With(TableProps over) => over == Empty ? this : this == Empty ? over : new TableProps
    {
        Style = over.Style ?? Style, Width = over.Width ?? Width, Align = over.Align ?? Align, Indent = over.Indent ?? Indent,
        CellSpacing = over.CellSpacing ?? CellSpacing, Borders = ParaProps.MergeBorders(Borders, over.Borders), Shading = over.Shading ?? Shading,
        CellMargins = Merge(CellMargins, over.CellMargins), FixedLayout = over.FixedLayout ?? FixedLayout, RightToLeft = over.RightToLeft ?? RightToLeft,
        Position = over.Position ?? Position, NoOverlap = over.NoOverlap ?? NoOverlap, RowBandSize = over.RowBandSize ?? RowBandSize,
        ColumnBandSize = over.ColumnBandSize ?? ColumnBandSize, Look = over.Look ?? Look, Extra = over.Extra ?? Extra,
    };

    internal static WMargins? Merge(WMargins? under, WMargins? over) => over is null ? under : under is null ? over
        : new WMargins(over.Top ?? under.Top, over.Left ?? under.Left, over.Bottom ?? under.Bottom, over.Right ?? under.Right);
}

/// <summary>Row formatting (w:trPr).</summary>
public sealed record RowProps
{
    public static readonly RowProps Empty = new();

    /// <summary>Row height in twips with its rule (Auto = grows as needed, at least the value).</summary>
    public int? Height { get; init; }
    public LineRule HeightRule { get; init; } = LineRule.Auto;
    public bool? CantSplit { get; init; }
    /// <summary>Repeated at the top of every page.</summary>
    public bool? Header { get; init; }
    public int GridBefore { get; init; }
    public int GridAfter { get; init; }
    public WWidth? WidthBefore { get; init; }
    public WWidth? WidthAfter { get; init; }
    public ParaAlign? Align { get; init; }
    public int? CellSpacing { get; init; }
    /// <summary>Table properties overridden for this row (w:tblPrEx).</summary>
    public TableProps? TableOverride { get; init; }
    public bool? Hidden { get; init; }
    public string? Extra { get; init; }
}

public enum VerticalMerge { None, Restart, Continue }

public enum CellAlign { Top, Center, Bottom }

/// <summary>Cell formatting (w:tcPr).</summary>
public sealed record CellProps
{
    public static readonly CellProps Empty = new();

    public WWidth? Width { get; init; }
    public int Span { get; init; } = 1;
    public VerticalMerge Merge { get; init; }
    public WBorders? Borders { get; init; }
    public WShading? Shading { get; init; }
    public WMargins? Margins { get; init; }
    public CellAlign? VAlign { get; init; }
    public string? TextDirection { get; init; }
    public bool? NoWrap { get; init; }
    public bool? FitText { get; init; }
    public bool? HideMark { get; init; }
    public string? Extra { get; init; }

    public CellProps With(CellProps over) => over == Empty ? this : new CellProps
    {
        Width = over.Width ?? Width, Span = over.Span, Merge = over.Merge, Borders = ParaProps.MergeBorders(Borders, over.Borders),
        Shading = over.Shading ?? Shading, Margins = TableProps.Merge(Margins, over.Margins), VAlign = over.VAlign ?? VAlign,
        TextDirection = over.TextDirection ?? TextDirection, NoWrap = over.NoWrap ?? NoWrap, FitText = over.FitText ?? FitText,
        HideMark = over.HideMark ?? HideMark, Extra = over.Extra ?? Extra,
    };
}

public enum SectionStart { NextPage, Continuous, EvenPage, OddPage, NextColumn }

public readonly record struct ColumnSize(int Width, int SpaceAfter);

/// <summary>A header or footer of a section: Type "default", "first" or "even", linked by relationship id.</summary>
public readonly record struct HeaderRef(bool Footer, string Type, string RelId);

/// <summary>A section: paper, margins, columns, headers (w:sectPr). Measures in twips.</summary>
public sealed record SectionProps
{
    public SectionStart Start { get; init; } = SectionStart.NextPage;
    public int PageWidth { get; init; } = 12240;
    public int PageHeight { get; init; } = 15840;
    public bool Landscape { get; init; }
    /// <summary>Negative top / bottom = exact: a tall header does not push the text down.</summary>
    public int MarginTop { get; init; } = 1440;
    public int MarginBottom { get; init; } = 1440;
    public int MarginLeft { get; init; } = 1440;
    public int MarginRight { get; init; } = 1440;
    public int HeaderDistance { get; init; } = 720;
    public int FooterDistance { get; init; } = 720;
    public int Gutter { get; init; }
    public int Columns { get; init; } = 1;
    public int ColumnSpace { get; init; } = 720;
    public bool ColumnLine { get; init; }
    /// <summary>Unequal columns; null = equal.</summary>
    public IReadOnlyList<ColumnSize>? ColumnSizes { get; init; }
    public IReadOnlyList<HeaderRef> Headers { get; init; } = [];
    public bool TitlePage { get; init; }
    public int? PageNumberStart { get; init; }
    public string? PageNumberFormat { get; init; }
    public WBorders? PageBorders { get; init; }
    /// <summary>"page" or "text".</summary>
    public string PageBordersFrom { get; init; } = "text";
    /// <summary>"allPages", "firstPage", "notFirstPage".</summary>
    public string PageBordersOn { get; init; } = "allPages";
    public CellAlign? VAlign { get; init; }
    public bool VJustify { get; init; }
    /// <summary>"lines", "linesAndChars", "snapToChars", null = no grid.</summary>
    public string? GridType { get; init; }
    public int GridLinePitch { get; init; }
    public int GridCharSpace { get; init; }
    public int? LineNumberEvery { get; init; }
    /// <summary>The number of the first line (one more than the file says).</summary>
    public int LineNumberStart { get; init; } = 1;
    public int LineNumberDistance { get; init; }
    public string? LineNumberRestart { get; init; }
    public bool RightToLeft { get; init; }
    public string? TextDirection { get; init; }
    /// <summary>Footnote settings of the section, raw.</summary>
    public string? FootnotePr { get; init; }
    public string? EndnotePr { get; init; }
    public string? Extra { get; init; }
    /// <summary>The section as in the file; written back when nothing here was changed. Editing sets it to null.</summary>
    public string? Raw { get; init; }
}

/// <summary>Shares equal property objects: a long document has only a few dozen different ones.</summary>
public sealed class PropPool
{
    private readonly Dictionary<object, object> _pool = new();
    private readonly Lock _lock = new();

    public T Share<T>(T value) where T : class
    {
        lock (_lock)
        {
            if (_pool.TryGetValue(value, out var same)) return (T)same;
            _pool[value] = value;
            return value;
        }
    }
}
