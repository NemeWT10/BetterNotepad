using System.Collections.Immutable;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Timing;

namespace BetterNotepad.Slides.Editing;

/// <summary>What a step did, for the texts of undo and redo (the app names them).</summary>
public enum SlideEditKind
{
    Typing, Delete, Cut, Paste, AutoCorrect, Replace, Format, ParagraphFormat, List, Fit, Language, Fonts,
    Insert, Move, Resize, Rotate, Arrange, Align, Group, Ungroup, ShapeStyle, Geometry, Picture, Media, Table, Chart, Equation, Link, AltText,
    NewSlide, DuplicateSlide, DeleteSlide, MoveSlide, HideSlide, Section, Layout, Theme, Background, PageSetup, Master, Notes, Comment, HeaderFooter, Transition, Animation, Properties,
}

public enum ChangeCause { Edit, Undo, Redo }

public enum PageChangeKind { Changed, Added, Removed }

/// <summary>A page that is different now.</summary>
/// <param name="Shapes">Ids of shapes that changed, came or went, groups and their members alike; the others are the same objects as before.</param>
/// <param name="Frame">Something besides shapes changed: background, transition, animations, name, layout, notes or comments.</param>
public sealed record PageChange(string Page, PageChangeKind Kind, IReadOnlyList<int> Shapes, bool Frame);

/// <summary>One change of the presentation as views need to know it.</summary>
public sealed class PresentationChange
{
    public required Presentation Before { get; init; }
    public required Presentation After { get; init; }
    public required SlideEditKind Kind { get; init; }
    public ChangeCause Cause { get; init; }

    /// <summary>Pages that changed themselves. Slides whose layout or master is among them (<see cref="Look"/>) look different too.</summary>
    public required IReadOnlyList<PageChange> Pages { get; init; }

    /// <summary>Slides came, went or moved, or sections changed.</summary>
    public bool Order { get; init; }

    /// <summary>A layout, master, theme, default style, table style or the slide size changed: every page may look different.</summary>
    public bool Look { get; init; }
}

// ───────────── text ─────────────

/// <summary>One change of character formatting; what is null stays as it is.</summary>
public sealed record TextFormat
{
    public bool? Bold { get; init; }
    public bool? Italic { get; init; }
    /// <summary>"sng", "dbl", "dotted", "wavy"…; "none" switches it off.</summary>
    public string? Underline { get; init; }
    /// <summary>"sngStrike", "dblStrike", "noStrike".</summary>
    public string? Strike { get; init; }
    /// <summary>0.3 = superscript, −0.25 = subscript, 0 = neither.</summary>
    public double? Baseline { get; init; }
    /// <summary>"all", "small", "none".</summary>
    public string? Caps { get; init; }
    /// <summary>A font for all scripts: a name, or "+mn-lt" / "+mj-lt" for the theme's text and heading font.</summary>
    public string? Font { get; init; }
    /// <summary>Points.</summary>
    public double? Size { get; init; }
    public FillSpec? Fill { get; init; }
    public LineSpec? Outline { get; init; }
    public EffectSpec? Effects { get; init; }
    /// <summary>A color; <see cref="ObjectColor"/> without a color = none.</summary>
    public ObjectColor? Highlight { get; init; }
    public ObjectColor? UnderlineColor { get; init; }
    /// <summary>Extra space between characters in points.</summary>
    public double? Spacing { get; init; }
    public string? Language { get; init; }
}

/// <summary>One change of paragraph formatting; what is null stays as it is. Measures in points.</summary>
public sealed record ParagraphFormat
{
    public TextAlign? Align { get; init; }
    public double? MarginLeft { get; init; }
    public double? MarginRight { get; init; }
    public double? Indent { get; init; }
    public TextSpacing? LineSpacing { get; init; }
    public TextSpacing? Before { get; init; }
    public TextSpacing? After { get; init; }
    public bool? RightToLeft { get; init; }
    /// <summary>An empty list removes all tab stops.</summary>
    public IReadOnlyList<TabStop>? Tabs { get; init; }
    public BulletFormat? Bullet { get; init; }
}

/// <summary>Bullets or numbers. Without a font, color or size they stay as they are, or as the text.</summary>
public sealed record BulletFormat(Bullet Bullet)
{
    /// <summary>"Wingdings", "Arial"…; "" = the font of the text.</summary>
    public string? Font { get; init; }
    /// <summary>Without a color: that of the text.</summary>
    public ObjectColor? Color { get; init; }
    /// <summary>A share of the text's size (1 = 100 %).</summary>
    public double? Size { get; init; }
    /// <summary>The bytes for a picture bullet.</summary>
    public ImageData? Image { get; init; }
}

/// <summary>How the selected text looks, for the state of the toolbar. Null = different things in the selection.</summary>
public sealed record SelectionFormat
{
    public bool? Bold { get; init; }
    public bool? Italic { get; init; }
    public string? Underline { get; init; }
    public string? Strike { get; init; }
    public double? Baseline { get; init; }
    public string? Caps { get; init; }
    /// <summary>The font that shows.</summary>
    public string? Font { get; init; }
    /// <summary>The font comes from the theme: "+mn-lt" or "+mj-lt".</summary>
    public string? ThemeFont { get; init; }
    /// <summary>Points as the user sees them: with the shape's font scale.</summary>
    public double? Size { get; init; }
    public Rgba? Color { get; init; }
    public Rgba? Highlight { get; init; }
    public double? Spacing { get; init; }
    public string? Language { get; init; }

    public TextAlign? Align { get; init; }
    public int? Level { get; init; }
    public Bullet? Bullet { get; init; }
    public TextSpacing? LineSpacing { get; init; }
    public TextSpacing? Before { get; init; }
    public TextSpacing? After { get; init; }
    public bool? RightToLeft { get; init; }
    public string? Anchor { get; init; }
    public int? Columns { get; init; }
    public string? Direction { get; init; }
    public AutofitKind? Autofit { get; init; }
    /// <summary>The link at the caret.</summary>
    public LinkSpec? Link { get; init; }
}

/// <summary>Settings of a shape's text as a whole; what is null stays. Measures in points.</summary>
public sealed record BodyFormat
{
    public double? Left { get; init; }
    public double? Top { get; init; }
    public double? Right { get; init; }
    public double? Bottom { get; init; }
    /// <summary>"t", "ctr", "b".</summary>
    public string? Anchor { get; init; }
    public bool? AnchorCenter { get; init; }
    public bool? Wrap { get; init; }
    /// <summary>"horz", "vert", "vert270", "wordArtVert".</summary>
    public string? Direction { get; init; }
    public int? Columns { get; init; }
    public double? ColumnGap { get; init; }
    /// <summary>Another way of fitting: a saved font scale is given up with it (see <see cref="PresentationEditor.FitText"/>).</summary>
    public AutofitKind? Autofit { get; init; }
    /// <summary>"textArchUp"…; "textNoShape" = straight.</summary>
    public string? Warp { get; init; }
}

public enum CaseChange { Lower, Upper, Sentence, Title, Toggle }

/// <summary>Formatting taken from one place to be put on another.</summary>
public sealed record FormatPainter
{
    internal RunProps? Run { get; init; }
    internal ParaProps? Paragraph { get; init; }
    /// <summary>The look of a shape: its fill, line, effects and style.</summary>
    internal string? Shape { get; init; }
    internal string? Style { get; init; }
    /// <summary>The page the relationships in <see cref="Shape"/> belong to.</summary>
    internal string Page { get; init; } = "";
}

public sealed record FindOptions(string Pattern)
{
    public bool MatchCase { get; init; }
    public bool WholeWords { get; init; }
    public bool Regex { get; init; }
    public bool Notes { get; init; } = true;
    /// <summary>Also in layouts and masters.</summary>
    public bool Masters { get; init; }
    /// <summary>Only inside this selection.</summary>
    public TextRange? Within { get; init; }
}

// ───────────── look of shapes ─────────────

/// <summary>What to paint a shape, cell, page or text with.</summary>
public abstract record FillSpec
{
    public static readonly FillSpec None = new NoFillSpec();
    public static FillSpec Of(ObjectColor color, double transparency = 0) => new SolidFillSpec(color, transparency);
}

public sealed record NoFillSpec : FillSpec;

/// <param name="Transparency">0 … 1.</param>
public sealed record SolidFillSpec(ObjectColor Color, double Transparency = 0) : FillSpec;

/// <param name="Position">0 … 1.</param>
public sealed record GradientStop(double Position, ObjectColor Color, double Transparency = 0);

/// <param name="Angle">Degrees clockwise from left-to-right; for linear ones.</param>
/// <param name="Path">Null = linear; "circle", "rect" = from the middle.</param>
public sealed record GradientFillSpec(ImmutableArray<GradientStop> Stops, double Angle = 90, string? Path = null) : FillSpec;

/// <param name="Name">"pct25", "ltUpDiag"….</param>
public sealed record PatternFillSpec(string Name, ObjectColor Foreground, ObjectColor Background) : FillSpec;

/// <param name="Tiled">Repeated in its own size instead of stretched.</param>
public sealed record PictureFillSpec(ImageData Image, bool Tiled = false, double Transparency = 0) : FillSpec;

/// <summary>One change of an outline; what is null stays.</summary>
public sealed record LineSpec
{
    /// <summary><see cref="FillSpec.None"/> = no line.</summary>
    public FillSpec? Fill { get; init; }
    /// <summary>Points.</summary>
    public double? Width { get; init; }
    /// <summary>"solid", "sysDot", "sysDash", "dash", "dashDot", "lgDash"….</summary>
    public string? Dash { get; init; }
    public ArrowHead? Start { get; init; }
    public ArrowHead? End { get; init; }
    /// <summary>"sng", "dbl", "thickThin", "thinThick", "tri".</summary>
    public string? Compound { get; init; }

    public static readonly LineSpec None = new() { Fill = FillSpec.None };
}

/// <summary>Effects to put on; what is null stays, an empty value takes the effect away.</summary>
public sealed record EffectSpec
{
    public ShadowSpec? Shadow { get; init; }
    /// <summary>Radius in points; 0 = none.</summary>
    public (double Radius, ObjectColor Color, double Transparency)? Glow { get; init; }
    /// <summary>Points; 0 = none.</summary>
    public double? SoftEdge { get; init; }
    public ReflectionSpec? Reflection { get; init; }

    public static readonly EffectSpec None = new() { Shadow = ShadowSpec.None, Glow = (0, default, 0), SoftEdge = 0, Reflection = ReflectionSpec.None };
}

/// <summary>Points and degrees (0 = right, 90 = down).</summary>
public sealed record ShadowSpec(ObjectColor Color, double Transparency, double Blur, double Distance, double Angle, double Scale = 1, bool Inner = false)
{
    public static readonly ShadowSpec None = new(default, 1, 0, 0, 0);
}

/// <param name="Size">The part of the shape that is mirrored (0 … 1); 0 = none.</param>
public sealed record ReflectionSpec(double Transparency, double Size, double Distance, double Blur)
{
    public static readonly ReflectionSpec None = new(1, 0, 0, 0);
}

/// <summary>A ready look of the shape gallery: which line, fill and effect of the theme in which color.</summary>
/// <param name="Color">"dk1" or "accent1" … "accent6".</param>
/// <param name="Row">0 … 10 as in PowerPoint's gallery: colored outline, colored fill, colored fill with light outline, subtle, moderate, intense; then without the theme's effects: only text, thin outline, half transparent, plain fill, gradient. Lines: 0 … 2, thin to thick.</param>
public sealed record ShapeStyleSpec(string Color, int Row);

// ───────────── things to insert ─────────────

/// <summary>A picture to put in. The caller converts what PowerPoint does not know (webp) to PNG first; an SVG needs a PNG for older programs.</summary>
/// <param name="Extension">".png", ".jpg", ".gif", ".bmp", ".tiff", ".emf", ".wmf".</param>
public sealed record ImageData(byte[] Bytes, string Extension)
{
    public byte[]? Svg { get; init; }
    /// <summary>Natural size in points (pixels and resolution).</summary>
    public (double Width, double Height) Size { get; init; } = (300, 200);
    public string Name { get; init; } = "";
    public string Description { get; init; } = "";
}

/// <summary>A film or sound to put in; it is always stored in the file.</summary>
/// <param name="Extension">".mp4", ".mp3"….</param>
/// <param name="Poster">The picture that shows until it plays.</param>
public sealed record MediaData(byte[] Bytes, string Extension, bool IsVideo, ImageData Poster)
{
    public string Name { get; init; } = "";
    /// <summary>Starts by itself when its slide comes instead of on a click.</summary>
    public bool PlaysAtOnce { get; init; }
    /// <summary>How long it plays, milliseconds; what comes "after previous" waits for its end. 0 = not known.</summary>
    public double Length { get; init; }
}

/// <summary>What makes a film or sound play in the show.</summary>
public enum MediaStart
{
    /// <summary>The next click, wherever it is made.</summary>
    InSequence,
    /// <summary>By itself when the slide comes.</summary>
    AtOnce,
    /// <summary>A click on it.</summary>
    OnClick,
}

/// <summary>How a film or sound of the page in front plays.</summary>
/// <param name="Volume">0 to 1.</param>
/// <param name="AcrossSlides">It goes on when the next slides come.</param>
/// <param name="Hidden">In the show it is only seen while it plays.</param>
public sealed record MediaSettings(MediaStart Start, double Volume, bool Muted, bool Loops, bool FullScreen, bool AcrossSlides, bool Hidden);

/// <summary>A change of a film or sound; what is null stays.</summary>
public sealed record MediaChange
{
    public MediaStart? Start { get; init; }
    /// <summary>0 to 1.</summary>
    public double? Volume { get; init; }
    public bool? Muted { get; init; }
    public bool? Loops { get; init; }
    /// <summary>Films only.</summary>
    public bool? FullScreen { get; init; }
    public bool? AcrossSlides { get; init; }
    public bool? Hidden { get; init; }
    /// <summary>How long it plays, milliseconds; used when it gets a place among the animations that it did not have.</summary>
    public double Length { get; init; }
}

/// <summary>Where a click leads.</summary>
public sealed record LinkSpec
{
    /// <summary>"https://…", "mailto:…", a file.</summary>
    public string? Address { get; init; }
    /// <summary>A slide of this presentation, by its part.</summary>
    public string? Slide { get; init; }
    /// <summary>"next", "previous", "first", "last", "end", "viewed" (the slide shown last).</summary>
    public string? Jump { get; init; }
    public string? Tip { get; init; }
}

/// <summary>One cell of a table that comes from elsewhere (Excel, HTML, text).</summary>
public sealed record CellData(string Text)
{
    public bool Bold { get; init; }
    public bool Italic { get; init; }
    public TextAlign? Align { get; init; }
    public ObjectColor? Fill { get; init; }
    public ObjectColor? Color { get; init; }
    public int RowSpan { get; init; } = 1;
    public int ColumnSpan { get; init; } = 1;
}

/// <summary>A table from cells: texts as given (numbers as they are shown where they come from).</summary>
/// <param name="Rows">Every row has as many cells as there are columns; null = covered by a merged one.</param>
public sealed record TableData(IReadOnlyList<IReadOnlyList<CellData?>> Rows)
{
    /// <summary>Shares of the width; empty = by the length of the texts.</summary>
    public IReadOnlyList<double> ColumnShares { get; init; } = [];
    public bool HeaderRow { get; init; } = true;
    /// <summary>Points; null = chosen so that the rows fit on the slide.</summary>
    public double? FontSize { get; init; }
}

[Flags]
public enum CellBorders
{
    None = 0, Left = 1, Right = 2, Top = 4, Bottom = 8, InsideHorizontal = 16, InsideVertical = 32, DiagonalDown = 64, DiagonalUp = 128, Outside = Left | Right | Top | Bottom, Inside = InsideHorizontal | InsideVertical, All = Outside | Inside,
}

/// <summary>What of a chart changes; the numbers of its axes and series are those of <see cref="ChartEditor"/>.</summary>
public delegate ChartEditor ChartChange(ChartEditor chart);

// ───────────── arranging ─────────────

public enum OrderMove { ToFront, Forward, Backward, ToBack }

public enum AlignKind { Left, Center, Right, Top, Middle, Bottom }

/// <summary>What happens to content when the slide gets another size.</summary>
public enum SizeScaling
{
    /// <summary>Everything stays on the slide.</summary>
    EnsureFit,
    /// <summary>Everything as large as possible, may stick out.</summary>
    Maximize,
    /// <summary>Nothing is scaled.</summary>
    None,
}

// ───────────── slides ─────────────

/// <summary>Date, footer and number of slides.</summary>
public sealed record HeaderFooter
{
    public bool Number { get; init; }
    public bool Footer { get; init; }
    public string FooterText { get; init; } = "";
    public bool Date { get; init; }
    /// <summary>"datetime1"…: kept up to date; null = <see cref="DateText"/> as typed.</summary>
    public string? DateType { get; init; }
    public string DateText { get; init; } = "";
    /// <summary>For notes pages and handouts.</summary>
    public bool Header { get; init; }
    public string HeaderText { get; init; } = "";
}

/// <summary>How pasted shapes and slides look.</summary>
public enum PasteLook
{
    /// <summary>Colors, fonts and layout of the presentation they come into.</summary>
    Target,
    /// <summary>As where they came from: slides bring their master along (an equal one is used again), shapes their colors and fonts.</summary>
    Source,
}

public sealed record PasteOptions
{
    public PasteLook Look { get; init; } = PasteLook.Target;
    /// <summary>Spelling language pasted text gets; null = its own.</summary>
    public string? Language { get; init; }
    /// <summary>Where the pasted shapes' upper left corner comes, EMU; null = as copied, moved a little when there is one already.</summary>
    public (long X, long Y)? At { get; init; }
}

/// <summary>A place a font is used at.</summary>
/// <param name="Page">The page's part; null = the theme, the presentation's defaults or table styles.</param>
public sealed record FontPlace(string? Page, int Shape, string What);

/// <summary>A font of the presentation and where it is used.</summary>
/// <param name="ThemeSlots">"major" / "minor": it is a font of a theme.</param>
public sealed record FontUse(string Name, IReadOnlyList<string> ThemeSlots, IReadOnlyList<FontPlace> Places);

/// <summary>A picture stored in the file and how large it is shown at most.</summary>
/// <param name="Bytes">Stored size.</param>
/// <param name="Pixels">Null for vector pictures.</param>
/// <param name="Shown">The largest box in EMU in which the whole picture (without cropping) is shown.</param>
public sealed record PictureUse(string Part, long Bytes, (int Width, int Height)? Pixels, (long Width, long Height) Shown, IReadOnlyList<(string Page, int Shape)> Places);

/// <summary>A film or sound of the presentation.</summary>
/// <param name="Target">A part of the file, or the address of one outside.</param>
public sealed record MediaUse(string Page, int Shape, bool IsVideo, bool IsLinked, string Target);

/// <summary>A change of an animation; what is null stays.</summary>
public sealed record EffectChange
{
    public EffectStart? Start { get; init; }
    /// <summary>Milliseconds.</summary>
    public double? Duration { get; init; }
    public double? Delay { get; init; }
    /// <summary>Infinity = until the slide ends.</summary>
    public double? Repeat { get; init; }
    public int? Subtype { get; init; }
    /// <summary>How much: percent for "grow / shrink" and "transparency", degrees for "spin" (negative = counterclockwise).</summary>
    public double? Amount { get; init; }
    /// <summary>The color it changes to, for effects like "fill color", "line color", "font color".</summary>
    public ObjectColor? Color { get; init; }
}

/// <summary>An effect of the galleries, see <see cref="Timing.EffectGallery"/>.</summary>
/// <param name="Subtypes">Its directions or variants, the usual one first; empty = has none.</param>
public sealed record EffectInfo(EffectClass Class, int Preset, string Name, ImmutableArray<int> Subtypes, double Duration);

/// <summary>A set of theme colors; 12 values in the order dk1, lt1, dk2, lt2, accent1 … accent6, hlink, folHlink.</summary>
public sealed record ColorScheme(string Name, ImmutableArray<Rgba> Colors);

/// <summary>A pair of theme fonts.</summary>
public sealed record FontScheme(string Name, string Major, string Minor);

/// <summary>What an operation cannot do, as a word the app has a text for; nothing was changed.</summary>
public sealed class SlideEditException(SlideEditProblem problem) : InvalidOperationException(problem.ToString())
{
    public SlideEditProblem Problem => problem;
}

public enum SlideEditProblem { DamagedPage, LastSlide, LayoutInUse, NothingSelected, NotInGroup, AnimationsNotReadable, MergedCells, NoChartData, NoNotesMaster }
