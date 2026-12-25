using BetterNotepad.Office.Xml;

namespace BetterNotepad.Sheet;

public enum SheetVisibility : byte { Visible, Hidden, VeryHidden }

/// <summary>Neighbouring columns with the same properties. <see cref="Width"/> in characters of the normal font, as in the file.</summary>
public sealed record ColumnInfo(int First, int Last)
{
    public double? Width { get; init; }
    /// <summary>The format of the column's cells, null = none.</summary>
    public int? Style { get; init; }
    public bool Hidden { get; init; }
    public bool CustomWidth { get; init; }
    public bool BestFit { get; init; }
    public int Outline { get; init; }
    public bool Collapsed { get; init; }

    internal bool IsPlain => Width is null && Style is null && !Hidden && Outline == 0 && !Collapsed;
}

/// <summary>Sizes of rows and columns nobody changed.</summary>
public sealed record SheetDefaults
{
    /// <summary>Points.</summary>
    public double RowHeight { get; init; } = 15;
    /// <summary>Characters including padding; null = <see cref="BaseColumnWidth"/> digits and padding.</summary>
    public double? ColumnWidth { get; init; }
    public int BaseColumnWidth { get; init; } = 8;
    public bool CustomHeight { get; init; }
    /// <summary>Rows are hidden unless they say otherwise.</summary>
    public bool RowsHidden { get; init; }
    public int OutlineRows { get; init; }
    public int OutlineColumns { get; init; }
}

public enum PaneState : byte { None, Split, Frozen }

/// <summary>Frozen rows / columns, or a split window (then the split is in twentieths of a point).</summary>
public sealed record SheetPane(PaneState State, double SplitX, double SplitY, CellRef TopLeft)
{
    /// <summary>"topRight", "bottomLeft", "bottomRight".</summary>
    public string Active { get; init; } = "topLeft";

    public int FrozenColumns => State == PaneState.Frozen ? (int)SplitX : 0;
    public int FrozenRows => State == PaneState.Frozen ? (int)SplitY : 0;
}

/// <summary>Selected cells of a pane: the active cell and all ranges.</summary>
public sealed record SheetSelection(CellRef Active, Seq<CellRange> Ranges, string Pane = "topLeft");

public enum SheetViewKind : byte { Normal, PageBreaks, PageLayout }

/// <summary>How a sheet is looked at.</summary>
public sealed record SheetView
{
    public bool GridLines { get; init; } = true;
    public bool Headings { get; init; } = true;
    public bool Zeros { get; init; } = true;
    public bool Formulas { get; init; }
    public bool OutlineSymbols { get; init; } = true;
    public bool RightToLeft { get; init; }
    public bool Ruler { get; init; } = true;
    public SheetViewKind Kind { get; init; }
    /// <summary>Percent.</summary>
    public int Zoom { get; init; } = 100;
    public CellRef TopLeft { get; init; }
    public SheetPane? Pane { get; init; }
    public Seq<SheetSelection> Selections { get; init; }
    public SheetColor GridColor { get; init; }

    public SheetSelection Selection => Selections.Count == 0 ? new SheetSelection(default, new CellRange[] { new(default(CellRef)) })
        : Selections.IndexOf(s => s.Pane == (Pane?.Active ?? "topLeft")) is >= 0 and var i ? Selections[i] : Selections[0];
}

/// <summary>A link of a cell: to the outside (<see cref="Target"/>), a place in the workbook (<see cref="Location"/>), or both.</summary>
public sealed record Hyperlink(CellRange Range) : SheetItem
{
    public string? Target { get; init; }
    public string? Location { get; init; }
    public string? Tooltip { get; init; }
    public string? Display { get; init; }
}

public enum ValidationKind : byte { Any, Whole, Decimal, List, Date, Time, TextLength, Custom }

public enum CompareOp : byte { Between, NotBetween, Equal, NotEqual, Greater, Less, GreaterOrEqual, LessOrEqual }

public enum ValidationAlert : byte { Stop, Warning, Information }

/// <summary>What may be typed into cells (a drop-down list, a number range…). Formulas in the file's form, relative to the first cell.</summary>
public sealed record DataValidation(ValidationKind Kind, Seq<CellRange> Ranges) : SheetItem
{
    public CompareOp Operator { get; init; }
    public string? Formula1 { get; init; }
    public string? Formula2 { get; init; }
    public bool AllowBlank { get; init; }
    /// <summary>The arrow with the list is shown.</summary>
    public bool DropDown { get; init; } = true;
    public bool ShowPrompt { get; init; }
    public bool ShowError { get; init; }
    public ValidationAlert Alert { get; init; }
    public string? PromptTitle { get; init; }
    public string? Prompt { get; init; }
    public string? ErrorTitle { get; init; }
    public string? Error { get; init; }
    /// <summary>Kept in the extension part of the sheet (it refers to another sheet).</summary>
    internal bool Extended { get; init; }

    public bool Contains(int row, int column) => Ranges.IndexOf(r => r.Contains(row, column)) >= 0;
}

public enum RuleKind : byte
{
    CellIs, Expression, ColorScale, DataBar, IconSet, Top10, AboveAverage, UniqueValues, DuplicateValues, ContainsText, NotContainsText, BeginsWith, EndsWith,
    ContainsBlanks, NotContainsBlanks, ContainsErrors, NotContainsErrors, TimePeriod,
}

public enum ThresholdKind : byte { Number, Percent, Max, Min, Formula, Percentile, AutoMin, AutoMax }

/// <summary>A threshold of a color scale, data bar or icon set.</summary>
public sealed record RuleThreshold(ThresholdKind Kind, string? Value = null, bool OrEqual = true);

/// <summary>Colors flowing between two or three thresholds.</summary>
public sealed record ColorScaleRule(Seq<RuleThreshold> Points, Seq<SheetColor> Colors);

public enum BarAxis : byte { Automatic, Middle, None }

/// <summary>Bars inside cells, with the settings newer versions of Excel added.</summary>
public sealed record DataBarRule(RuleThreshold Min, RuleThreshold Max, SheetColor Color)
{
    public bool ShowValue { get; init; } = true;
    /// <summary>Percent of the cell's width.</summary>
    public int MinLength { get; init; } = 10;
    public int MaxLength { get; init; } = 90;
    public bool Gradient { get; init; } = true;
    public SheetColor BorderColor { get; init; }
    public SheetColor NegativeColor { get; init; }
    public SheetColor NegativeBorderColor { get; init; }
    public BarAxis Axis { get; init; }
    public SheetColor AxisColor { get; init; }
    /// <summary>null = by content, false = left to right, true = right to left.</summary>
    public bool? RightToLeft { get; init; }
    /// <summary>Has the settings of Excel 2010 and later (they live in a second rule in the file, joined by this id).</summary>
    internal string? ExtendedId { get; init; }
}

/// <summary>One icon of a set ("3TrafficLights1", 0 = the first one, for the lowest values).</summary>
public readonly record struct IconRef(string Set, int Index);

/// <summary>Icons by thresholds. <see cref="Custom"/>: other icons than the set's own ("NoIcons" = none).</summary>
public sealed record IconSetRule(string Set, Seq<RuleThreshold> Points)
{
    public bool ShowValue { get; init; } = true;
    public bool Reverse { get; init; }
    public Seq<IconRef> Custom { get; init; }
}

/// <summary>A rule of conditional formatting with the cells it is for. A smaller <see cref="Priority"/> wins.</summary>
public sealed record ConditionalFormat(RuleKind Kind, Seq<CellRange> Ranges) : SheetItem
{
    public int Priority { get; init; } = 1;
    public bool StopIfTrue { get; init; }
    public DiffStyle? Style { get; init; }
    public CompareOp Operator { get; init; }
    /// <summary>In the file's form, relative to the first cell of the first range.</summary>
    public Seq<string> Formulas { get; init; }
    public string? Text { get; init; }
    public int Rank { get; init; } = 10;
    public bool Percent { get; init; }
    public bool Bottom { get; init; }
    public bool Below { get; init; }
    public bool EqualAverage { get; init; }
    public int StdDev { get; init; }
    /// <summary>"today", "yesterday", "last7Days", "thisWeek", "nextMonth"…</summary>
    public string? TimePeriod { get; init; }
    public ColorScaleRule? ColorScale { get; init; }
    public DataBarRule? DataBar { get; init; }
    public IconSetRule? IconSet { get; init; }
    public bool Pivot { get; init; }
    /// <summary>Lives only in the extension part of the sheet.</summary>
    internal bool Extended { get; init; }

    public bool Contains(int row, int column) => Ranges.IndexOf(r => r.Contains(row, column)) >= 0;

    /// <summary>The cell its formulas are written for.</summary>
    public CellRef Origin
    {
        get
        {
            int row = int.MaxValue, column = int.MaxValue;
            foreach (var r in Ranges) (row, column) = (Math.Min(row, r.Top), Math.Min(column, r.Left));
            return Ranges.Count == 0 ? default : new CellRef(row, column);
        }
    }
}

public enum TotalsFunction : byte { None, Average, Count, CountNumbers, Max, Min, Sum, StdDev, Var, Custom }

public sealed record TableColumn(int Id, string Name)
{
    public TotalsFunction Totals { get; init; }
    public string? TotalsLabel { get; init; }
    public string? TotalsFormula { get; init; }
    /// <summary>The formula of a calculated column.</summary>
    public string? Formula { get; init; }
}

/// <summary>A table (ListObject): a range with a header, filters and a style of its own.</summary>
public sealed record SheetTable(int Id, string Name, CellRange Range, Seq<TableColumn> Columns) : SheetItem
{
    public bool HasHeader { get; init; } = true;
    public bool HasTotals { get; init; }
    public AutoFilter? Filter { get; init; }
    public string? StyleName { get; init; }
    public bool RowStripes { get; init; } = true;
    public bool ColumnStripes { get; init; }
    public bool FirstColumn { get; init; }
    public bool LastColumn { get; init; }
    /// <summary>The part of the file, null for a new one.</summary>
    internal string? Part { get; init; }

    /// <summary>The rows between header and totals.</summary>
    public CellRange Body => Range with { Top = Range.Top + (HasHeader ? 1 : 0), Bottom = Range.Bottom - (HasTotals ? 1 : 0) };
}

/// <summary>
/// A pivot table: its cells are shown as they are, with its style, and like in Excel nothing may change a part of them. It goes along
/// when rows or columns are inserted, and is deleted together with all its cells.
/// </summary>
public sealed record PivotArea(string Name, CellRange Range) : SheetItem
{
    internal string Part { get; init; } = "";
    /// <summary>Rows of <see cref="Range"/> above the table itself: its page filters and the empty row below them.</summary>
    internal int PageRows { get; init; }
    internal PivotLayout? Layout { get; init; }
    /// <summary>The definition with its fields, read when somebody asks for it.</summary>
    internal Lazy<Pivots.PivotState?>? State { get; init; }

    /// <summary>What stands where in it; null when its description in the file is damaged: then its cells are only shown.</summary>
    public Pivots.PivotTable? Table => State?.Value?.Table;
}

internal enum PivotLookKind : byte { Data, Heading, Subtotal, Blank, Grand }

/// <summary>What a row or column of a pivot table is; <see cref="Level"/> = depth of its group, 0 = outermost.</summary>
internal readonly record struct PivotLookLine(PivotLookKind Kind, int Level);

/// <summary>Which rows and columns of a pivot table are what, and the style they get.</summary>
internal sealed class PivotLayout
{
    public string? StyleName { get; init; }
    public bool RowHeaders { get; init; }
    public bool ColumnHeaders { get; init; }
    public bool RowStripes { get; init; }
    public bool ColumnStripes { get; init; }
    public bool LastColumn { get; init; }
    /// <summary>Rows above the first value, and the one of them the names of columns start in.</summary>
    public int HeaderRows { get; init; }
    public int FirstHeaderRow { get; init; }
    public int LabelColumns { get; init; }
    public PivotLookLine[] Rows { get; init; } = [];
    public PivotLookLine[] Columns { get; init; } = [];
    public int PageFields { get; init; }
    public int PageFieldRows { get; init; }
    /// <summary>The labels of several levels share one column: they stand further in, Excel leaves room for the buttons that fold groups.</summary>
    public bool Buttons { get; init; }

    public PivotLayout With(string? style, bool rowStripes, bool columnStripes, bool rowHeaders, bool columnHeaders) => new()
    {
        StyleName = style, RowHeaders = rowHeaders, ColumnHeaders = columnHeaders, RowStripes = rowStripes, ColumnStripes = columnStripes, LastColumn = LastColumn, HeaderRows = HeaderRows, FirstHeaderRow = FirstHeaderRow,
        LabelColumns = LabelColumns, Rows = Rows, Columns = Columns, PageFields = PageFields, PageFieldRows = PageFieldRows, Buttons = Buttons,
    };
}

/// <summary>What a column of a filter lets through.</summary>
public abstract record FilterCriteria;

/// <summary>Chosen values by the text cells show; dates may be chosen by year, month or day.</summary>
public sealed record ValueFilter(Seq<string> Values, bool Blanks, Seq<DateGroup> Dates = default) : FilterCriteria;

/// <summary>A year, a month or a day (or time) of a filter's date tree; unused parts are 0.</summary>
public sealed record DateGroup(string Grouping, int Year, int Month = 0, int Day = 0, int Hour = 0, int Minute = 0, int Second = 0);

/// <summary>"greater than 5 and less than 10", "contains *x*" (Equal with wildcards).</summary>
public sealed record CustomFilter(CompareOp Op1, string Value1, bool And = false, CompareOp? Op2 = null, string? Value2 = null) : FilterCriteria;

public sealed record Top10Filter(double Count, bool Percent, bool Bottom) : FilterCriteria
{
    /// <summary>The border value Excel found last.</summary>
    public double? Border { get; init; }
}

/// <summary>"aboveAverage", "today", "lastMonth"… with the numbers Excel computed last.</summary>
public sealed record DynamicFilter(string Type) : FilterCriteria
{
    public double? Value { get; init; }
    public double? MaxValue { get; init; }
}

/// <summary>By the color of the cell or of its text.</summary>
public sealed record ColorFilter(SheetColor Color, bool Font) : FilterCriteria
{
    internal int? Dxf { get; init; }
}

/// <summary>By the icon a conditional format shows.</summary>
public sealed record IconFilter(string Set, int? Index) : FilterCriteria;

/// <summary>A column of a filter, counted from the left edge of its range.</summary>
public sealed record FilterColumn(int Column, FilterCriteria? Criteria)
{
    public bool HideButton { get; init; }
}

/// <summary>A column the rows under a filter were last sorted by, counted from the left edge of the filter.</summary>
public readonly record struct SortMark(int Column, bool Descending);

/// <summary>The same with what only the file knows (sorting by color or icon, an own order): then its tag is kept.</summary>
internal readonly record struct SortCondition(int Column, bool Descending, string? Tag);

/// <summary>Filter arrows over a range and what they let through.</summary>
public sealed record AutoFilter(CellRange Range) : SheetItem
{
    public Seq<FilterColumn> Columns { get; init; }

    /// <summary>How the rows were last sorted, for the arrows on the buttons; first key first. Sorting by color or icon has no mark.</summary>
    public Seq<SortMark> Sorted => Seq<SortMark>.Of(((IEnumerable<SortCondition>)Conditions).Where(c => c.Tag?.Contains(" sortBy=", StringComparison.Ordinal) != true).Select(c => new SortMark(c.Column, c.Descending)));

    internal Seq<SortCondition> Conditions { get; init; }
    internal bool SortMatchCase { get; init; }

    public bool IsActive => Columns.IndexOf(c => c.Criteria is not null) >= 0;
}

/// <summary>A name for a range, a constant or a formula; <see cref="Sheet"/> = the only sheet it is for.</summary>
public sealed record DefinedName(string Name, string Formula, Worksheet? Sheet = null) : SheetItem
{
    public bool Hidden { get; init; }
    public string? Comment { get; init; }

    /// <summary>Print areas, titles and filter ranges are kept as names by Excel.</summary>
    public bool IsBuiltIn => Name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase);

    public const string PrintArea = "_xlnm.Print_Area", PrintTitles = "_xlnm.Print_Titles", FilterDatabase = "_xlnm._FilterDatabase";
}

/// <summary>A classic note of a cell.</summary>
public sealed record CellNote(CellRef Cell, string Author, RichText Text) : SheetItem
{
    /// <summary>
    /// Only the plain text of a conversation (<see cref="Worksheet.Comments"/>) that is kept beside it for programs that do not know
    /// conversations. It follows by itself; a view shows the conversation instead.
    /// </summary>
    public bool IsConversation => Author.StartsWith("tc=", StringComparison.Ordinal);
    /// <summary>Always shown, not only while the mouse is over the cell.</summary>
    public bool Visible { get; init; }
    /// <summary>Where its box stands: left column, offset, top row, offset, right column, offset, bottom row, offset (pixels), as in the file.</summary>
    public Seq<int> Anchor { get; init; }
}

/// <summary>
/// A comment of a conversation; answers name the first one in <see cref="ParentId"/>. The time is UTC. <see cref="Done"/> stands at the
/// first one and counts for all.
/// </summary>
public sealed record ThreadedComment(CellRef Cell, string Id, string Author, string Text, DateTime? Time, string? ParentId, bool Done) : SheetItem;

public enum DrawingKind : byte { Picture, Shape, Connector, Group, Chart, Other, Slicer, Timeline }

public enum AnchorKind : byte { TwoCell, OneCell, Absolute }

/// <summary>A place on a sheet: a cell and how far into it, in EMU.</summary>
public readonly record struct AnchorPoint(int Column, long X, int Row, long Y);

/// <summary>Where a drawing stands: between two cells, at one cell with a size, or at a fixed place (then <see cref="From"/> has only offsets).</summary>
public sealed record DrawingAnchor(AnchorKind Kind, AnchorPoint From, AnchorPoint To, long Width, long Height)
{
    /// <summary>"twoCell" (moves and grows with the cells), "oneCell" (moves), "absolute".</summary>
    public string EditAs { get; init; } = "twoCell";
}

/// <summary>A picture, shape or chart over the cells. <see cref="Element"/> is its raw DrawingML; relationship ids in it belong to <see cref="Part"/>.</summary>
public sealed record SheetDrawing(DrawingKind Kind, DrawingAnchor Anchor, XElem? Element) : SheetItem
{
    public int Id { get; init; }
    public string Name { get; init; } = "";
    public string? Description { get; init; }
    public bool Hidden { get; init; }
    /// <summary>A protected sheet keeps the object as it is, unless the protection leaves objects free.</summary>
    public bool Locked { get; init; } = true;
    /// <summary>The drawing part the ids in <see cref="Element"/> belong to ("xl/drawings/drawing1.xml"); a new object has one of its own until it is saved.</summary>
    public string? Part { get; init; }
    /// <summary>The picture's part, or the chart's.</summary>
    public string? Target { get; init; }
}

public enum SparklineKind : byte { Line, Column, WinLoss }

public sealed record Sparkline(CellRef Cell, string? Source);

/// <summary>Small charts inside cells sharing one look.</summary>
public sealed record SparklineGroup(SparklineKind Kind, Seq<Sparkline> Items) : SheetItem
{
    public double LineWeight { get; init; } = 0.75;
    public SheetColor Color { get; init; }
    public SheetColor NegativeColor { get; init; }
    public SheetColor AxisColor { get; init; }
    public SheetColor MarkerColor { get; init; }
    public SheetColor FirstColor { get; init; }
    public SheetColor LastColor { get; init; }
    public SheetColor HighColor { get; init; }
    public SheetColor LowColor { get; init; }
    public bool Markers { get; init; }
    public bool High { get; init; }
    public bool Low { get; init; }
    public bool First { get; init; }
    public bool Last { get; init; }
    public bool Negative { get; init; }
    public bool ShowAxis { get; init; }
    public bool RightToLeft { get; init; }
    /// <summary>"gap", "zero", "span".</summary>
    public string EmptyCells { get; init; } = "zero";
    /// <summary>"individual", "group", "custom".</summary>
    public string MinAxis { get; init; } = "individual";
    public string MaxAxis { get; init; } = "individual";
    public double? ManualMin { get; init; }
    public double? ManualMax { get; init; }
}

/// <summary>What cells with errors print: "#DIV/0!", nothing, "--" or "#N/A".</summary>
public enum PrintedErrors : byte { Displayed, Blank, Dash, NA }

/// <summary>Everything about printing a sheet. Lengths in inches, as Excel keeps them.</summary>
public sealed record PageSetup
{
    public double Left { get; init; } = 0.7;
    public double Right { get; init; } = 0.7;
    public double Top { get; init; } = 0.75;
    public double Bottom { get; init; } = 0.75;
    public double Header { get; init; } = 0.3;
    public double Footer { get; init; } = 0.3;
    public bool Landscape { get; init; }
    /// <summary>Windows paper number: 1 = Letter, 8 = A3, 9 = A4, 11 = A5…</summary>
    public int Paper
    {
        get => _paper;
        init => (_paper, IsDefaultPaper) = (value, false);
    }

    private readonly int _paper = 1;

    /// <summary>Nobody chose a paper yet: the usual one of the country is meant (see <see cref="Workbook.UsualPaper"/>), whatever <see cref="Paper"/> says.</summary>
    public bool IsDefaultPaper { get; private init; } = true;

    /// <summary>
    /// The same with its paper named when the file has to say something about the page anyway: without a number Excel would take Letter,
    /// whatever the country.
    /// </summary>
    public PageSetup Settled(int usualPaper) =>
        IsDefaultPaper && (Landscape || Scale != 100 || FitWidth != 1 || FitHeight != 1 || OverThenDown || BlackAndWhite || Draft || FirstPage is not null || Errors != PrintedErrors.Displayed || Notes is not null) ? this with { Paper = usualPaper } : this;
    /// <summary>Percent.</summary>
    public int Scale { get; init; } = 100;
    public bool FitToPage { get; init; }
    /// <summary>Pages; 0 = as many as needed.</summary>
    public int FitWidth { get; init; } = 1;
    public int FitHeight { get; init; } = 1;
    public int? FirstPage { get; init; }
    public bool OverThenDown { get; init; }
    public bool BlackAndWhite { get; init; }
    public bool Draft { get; init; }
    public bool GridLines { get; init; }
    public bool Headings { get; init; }
    public PrintedErrors Errors { get; init; }
    /// <summary>Header and footer shrink with the sheet.</summary>
    public bool HeaderScales { get; init; } = true;
    /// <summary>Header and footer begin and end at the page's margins (else 0.7 inch from the edges).</summary>
    public bool HeaderAlignsWithMargins { get; init; } = true;
    /// <summary>Where notes print: null = not at all, "atEnd", "asDisplayed". Kept, not used yet.</summary>
    public string? Notes { get; init; }
    public bool CenterHorizontally { get; init; }
    public bool CenterVertically { get; init; }
    public bool DifferentOddEven { get; init; }
    public bool DifferentFirst { get; init; }
    /// <summary>With Excel's codes: &amp;L, &amp;C, &amp;R, &amp;P…</summary>
    public string? OddHeader { get; init; }
    public string? OddFooter { get; init; }
    public string? EvenHeader { get; init; }
    public string? EvenFooter { get; init; }
    public string? FirstHeader { get; init; }
    public string? FirstFooter { get; init; }
    /// <summary>Rows / columns a page starts at (set by hand).</summary>
    public Seq<int> RowBreaks { get; init; }
    public Seq<int> ColumnBreaks { get; init; }
}

/// <summary>What a protected sheet still allows. The password stays in the file as it is; this program does not check it.</summary>
public sealed record SheetProtection : SheetItem
{
    public bool Enabled { get; init; }
    public bool FormatCells { get; init; }
    public bool FormatColumns { get; init; }
    public bool FormatRows { get; init; }
    public bool InsertColumns { get; init; }
    public bool InsertRows { get; init; }
    public bool InsertHyperlinks { get; init; }
    public bool DeleteColumns { get; init; }
    public bool DeleteRows { get; init; }
    public bool SelectLocked { get; init; } = true;
    public bool SelectUnlocked { get; init; } = true;
    public bool Sort { get; init; }
    public bool AutoFilter { get; init; }
    public bool PivotTables { get; init; }
    public bool Objects { get; init; } = true;
    public bool Scenarios { get; init; } = true;
    public bool HasPassword => Key is not null;
    internal SheetKey? Key { get; init; }

    /// <summary>The same with a password (null or empty = without one).</summary>
    public SheetProtection WithPassword(string? password) => this with { Key = string.IsNullOrEmpty(password) ? null : SheetKey.Of(password) };

    /// <summary>Whether this password ends the protection; null when the file keeps it in a way not known here.</summary>
    public bool? Opens(string password) => Key is null ? true : Key.Fits(password);
}
