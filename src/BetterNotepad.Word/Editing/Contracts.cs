using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

/// <summary>How the text at the selection looks, for the state of the toolbar. Null = different things in the selection.</summary>
public sealed record SelectionFormat
{
    public bool? Bold { get; init; }
    public bool? Italic { get; init; }
    public bool? Strike { get; init; }
    public bool? DoubleStrike { get; init; }
    public bool? Superscript { get; init; }
    public bool? Subscript { get; init; }
    public bool? SmallCaps { get; init; }
    public bool? Caps { get; init; }
    public bool? Hidden { get; init; }
    /// <summary>"single", "double"…; "none" = not underlined.</summary>
    public string? Underline { get; init; }
    public string? Font { get; init; }
    /// <summary>Points.</summary>
    public double? Size { get; init; }
    /// <summary>As written (automatic, fixed or theme color).</summary>
    public WColor? Color { get; init; }
    /// <summary>"yellow"…; "none".</summary>
    public string? Highlight { get; init; }
    public string? Language { get; init; }
    public string? CharacterStyle { get; init; }

    public string? ParagraphStyle { get; init; }
    public ParaAlign? Align { get; init; }
    /// <summary>Paragraph formatting of the first selected paragraph with all styles applied.</summary>
    public required ParaFormat Paragraph { get; init; }
    /// <summary>The list level at the first selected paragraph; null = no list. "bullet" in <see cref="NumberLevel.Format"/> = bullets.</summary>
    public NumberLevel? List { get; init; }
    public bool InTable { get; init; }
    /// <summary>The address or "#bookmark" of the link at the caret.</summary>
    public string? Link { get; init; }
}

/// <summary>One change of character formatting; what is null stays as it is.</summary>
public sealed record TextFormat
{
    public bool? Bold { get; init; }
    public bool? Italic { get; init; }
    public bool? Strike { get; init; }
    public bool? DoubleStrike { get; init; }
    public bool? Superscript { get; init; }
    public bool? Subscript { get; init; }
    public bool? SmallCaps { get; init; }
    public bool? Caps { get; init; }
    public bool? Hidden { get; init; }
    /// <summary>"single", "double", "dotted", "wave"…; "none" switches it off.</summary>
    public string? Underline { get; init; }
    public WColor? UnderlineColor { get; init; }
    public string? Font { get; init; }
    /// <summary>Points, in halves.</summary>
    public double? Size { get; init; }
    public WColor? Color { get; init; }
    /// <summary>"yellow", "green"…; "none".</summary>
    public string? Highlight { get; init; }
    /// <summary>Background; <see cref="WColor.Automatic"/> = none.</summary>
    public WColor? Shading { get; init; }
    /// <summary>Extra space between characters in points.</summary>
    public double? Spacing { get; init; }
    /// <summary>Raised (+) or lowered (−) by points.</summary>
    public double? Raise { get; init; }
    /// <summary>Width of characters in percent.</summary>
    public int? Scale { get; init; }
    public string? Language { get; init; }
}

/// <summary>Formatting taken from one place to be put on another.</summary>
public sealed record FormatPainter(RunProps Run, ParaProps? Paragraph);

/// <summary>How pasted text looks.</summary>
public enum PasteMode
{
    /// <summary>As the text around it; bold, italic, links, lists, headings and tables stay.</summary>
    Match,
    /// <summary>As where it came from.</summary>
    Keep,
    TextOnly,
}

/// <summary>A cross reference whose target is gone: it keeps the text it last showed.</summary>
public sealed record LostReference(DocPosition Position, string Bookmark, string Text);

/// <summary>What <see cref="DocumentEditor.UpdateFields"/> did.</summary>
public sealed record FieldUpdate(bool Changed, IReadOnlyList<LostReference> Lost);

public enum CaseChange { Lower, Upper, Sentence, Title, Toggle }

/// <summary>Sides of a paragraph or cell block to give a border to.</summary>
[Flags]
public enum BorderSides
{
    None = 0, Top = 1, Bottom = 2, Left = 4, Right = 8, InsideH = 16, InsideV = 32, DiagonalDown = 64, DiagonalUp = 128,
    Outside = Top | Bottom | Left | Right, Inside = InsideH | InsideV, All = Outside | Inside,
}

/// <summary>How text flows around a picture.</summary>
public enum WrapKind { Inline, Square, Tight, Through, TopAndBottom, Behind, InFront }

/// <summary>A picture's or shape's place and size as in the file. Measures in points.</summary>
public sealed record DrawingLayout
{
    public required WrapKind Wrap { get; init; }
    public required double Width { get; init; }
    public required double Height { get; init; }
    /// <summary>What <see cref="X"/> is measured from: "column", "margin", "page", "leftMargin", "rightMargin", "character"…</summary>
    public string XFrom { get; init; } = "column";
    public double X { get; init; }
    /// <summary>"left", "center", "right" instead of <see cref="X"/>.</summary>
    public string? XAlign { get; init; }
    /// <summary>"paragraph", "line", "margin", "page"…</summary>
    public string YFrom { get; init; } = "paragraph";
    public double Y { get; init; }
    /// <summary>"top", "center", "bottom" instead of <see cref="Y"/>.</summary>
    public string? YAlign { get; init; }
    /// <summary>Distance to the text around.</summary>
    public double DistanceLeft { get; init; } = 9;
    public double DistanceRight { get; init; } = 9;
    public double DistanceTop { get; init; }
    public double DistanceBottom { get; init; }
    /// <summary>The side text may stand on: "bothSides", "left", "right", "largest".</summary>
    public string WrapSide { get; init; } = "bothSides";
    /// <summary>Stays at its paragraph when moved text would change it.</summary>
    public bool AnchorLocked { get; init; }
    public bool AllowOverlap { get; init; } = true;
    /// <summary>Clockwise degrees.</summary>
    public double Rotation { get; init; }
    /// <summary>Alternative text.</summary>
    public string Description { get; init; } = "";
    /// <summary>Cut off at each side as a part of the whole picture (0…1).</summary>
    public (double Left, double Top, double Right, double Bottom) Crop { get; init; }
}

/// <summary>A picture to put in. The caller converts what Word does not know (webp) to PNG first; an SVG needs a PNG for older programs.</summary>
public sealed record ImageData(byte[] Bytes, byte[]? SvgBytes = null)
{
    /// <summary>Size in points; null = from the picture's own pixels and resolution, at most as wide as the text.</summary>
    public (double Width, double Height)? Size { get; init; }
    public string Description { get; init; } = "";
    public string Name { get; init; } = "";
}

/// <summary>A link: its address ("https://…", "mailto:…") or a bookmark of this document, and where it stands.</summary>
public sealed record LinkInfo(DocRange Range, string? Address, string? Bookmark, string Text, string? Tip);

public sealed record BookmarkInfo(string Name, DocPosition Start, DocPosition End);

public enum HeaderKind { Default, First, Even }

/// <summary>A heading for the navigation pane and the table of contents.</summary>
public sealed record HeadingInfo(int Level, string Text, DocPosition Position, string? Number);

/// <summary>What a cross reference can point to.</summary>
public enum ReferenceKind { Heading, NumberedItem, Bookmark, Footnote, Endnote, Caption }

/// <summary>What of the target a cross reference shows.</summary>
public enum ReferenceShow { Text, Number, Page, LabelAndNumber, AboveBelow }

public sealed record ReferenceTarget(ReferenceKind Kind, string Text, DocPosition Position, string? Label = null, string? Bookmark = null, int NoteId = 0);

/// <summary>Contents settings: levels, the title above, dots in front of the page numbers.</summary>
public sealed record ContentsOptions
{
    public int FromLevel { get; init; } = 1;
    public int ToLevel { get; init; } = 3;
    /// <summary>The title above ("Contents", "Spis treści"); null = none.</summary>
    public string? Title { get; init; }
    public bool Links { get; init; } = true;
    public bool PageNumbers { get; init; } = true;
    /// <summary>"dot", "hyphen", "underscore" or null.</summary>
    public string? Leader { get; init; } = "dot";
    /// <summary>A table of the captions with this label ("Figure") instead of the headings.</summary>
    public string? CaptionLabel { get; init; }
    /// <summary>Where the page numbers stand, in points from the left margin; null = at the right margin of the section.</summary>
    public double? NumberPosition { get; init; }
}

public sealed record FindOptions(string Pattern)
{
    public bool MatchCase { get; init; }
    public bool WholeWords { get; init; }
    public bool Regex { get; init; }
    /// <summary>Only inside this selection.</summary>
    public DocRange? Within { get; init; }
    /// <summary>Also in headers, footers, notes and comments.</summary>
    public bool AllStories { get; init; } = true;
}
