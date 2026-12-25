using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Charts;

public enum ChartKind : byte { Column, Bar, Line, Area, Pie, Doughnut, Scatter, Bubble, Radar, Stock, Surface }

public enum ChartGrouping : byte { Clustered, Stacked, PercentStacked }

public enum ChartAxisKind : byte { Category, Value, Date, Series }

/// <summary>A place given as fractions of the chart (c:manualLayout); parts that are not given stay automatic.</summary>
public sealed record ChartPlace(double? X, double? Y, double? Width, double? Height, bool Inner);

/// <summary>A range a chart reads (or fixed values), with the values saved next to it.</summary>
public sealed class ChartData
{
    /// <summary>"Sheet1!$B$2:$B$5", null for values typed into the chart.</summary>
    public string? Formula { get; init; }
    /// <summary>One entry per point; null = an empty cell.</summary>
    public double?[] Numbers { get; init; } = [];
    /// <summary>Texts of the points; for a category axis with several levels the innermost level.</summary>
    public string?[] Texts { get; init; } = [];
    /// <summary>True when the points are numbers (a formula may give either).</summary>
    public bool IsNumeric { get; init; }
    /// <summary>Outer levels of a category axis, nearest first: point index → text starting there.</summary>
    public IReadOnlyList<SortedDictionary<int, string>> OuterLevels { get; init; } = [];
    /// <summary>The number format of the source cells.</summary>
    public string? Format { get; init; }

    public int Count => IsNumeric ? Numbers.Length : Texts.Length;

    public double? Number(int i) => i >= 0 && i < Numbers.Length ? Numbers[i] : null;
}

/// <summary>Words in a chart: typed (rich text), taken from a cell, or automatic when both are null.</summary>
public sealed class ChartText
{
    /// <summary>c:rich.</summary>
    public XElem? Rich { get; init; }
    public string? CellText { get; init; }
    public ChartPlace? Place { get; init; }
    public bool Overlay { get; init; }
    /// <summary>c:spPr and c:txPr of the title.</summary>
    public XElem? Shape { get; init; }
    public XElem? TextLook { get; init; }

    /// <summary>The plain text of what is typed or in the cell.</summary>
    public string? Plain => Rich is null ? CellText
        : string.Join('\n', Rich.ChildrenNamed("a:p").Select(p => string.Concat(p.Children.Select(r => r.Name == "a:br" ? "\n" : r.Child("a:t")?.Text ?? ""))));
}

/// <summary>What data labels show and where.</summary>
public sealed class ChartLabels
{
    public bool Deleted { get; init; }
    public bool Value { get; init; }
    public bool Category { get; init; }
    public bool Series { get; init; }
    public bool Percent { get; init; }
    public bool Key { get; init; }
    public bool BubbleSize { get; init; }
    /// <summary>"outEnd", "inEnd", "inBase", "ctr", "t", "b", "l", "r", "bestFit"; null = the chart type's own.</summary>
    public string? Position { get; init; }
    public string? Separator { get; init; }
    public string? Format { get; init; }
    public bool FormatFromSource { get; init; } = true;
    public XElem? Shape { get; init; }
    public XElem? TextLook { get; init; }
    public bool LeaderLines { get; init; }
    /// <summary>Labels of single points: other settings, own text (c:tx) or a moved place.</summary>
    public IReadOnlyDictionary<int, (ChartLabels Labels, XElem? Rich, ChartPlace? Place)> Points { get; init; } = new Dictionary<int, (ChartLabels, XElem?, ChartPlace?)>();

    public bool Any => !Deleted && (Value || Category || Series || Percent || BubbleSize);
}

/// <summary>A marker of a line or scatter chart; a null symbol means the automatic one.</summary>
public sealed record ChartMarker(string? Symbol, double Size, XElem? Shape);

public sealed record ChartTrendline(string Type, XElem? Shape, string? Name, double Forward, double Backward, double? Intercept, int Order, int Period, bool ShowEquation, bool ShowRSquared);

/// <summary>Error bars of one direction; a custom kind has its own values.</summary>
public sealed record ChartErrorBars(bool Vertical, string Sides, string Kind, double Amount, ChartData? Plus, ChartData? Minus, bool NoCaps, XElem? Shape);

/// <summary>Lines from the end of one column to the next one: waterfall charts.</summary>
/// <param name="Ends">The value where each column ends.</param>
/// <param name="Shape">c:spPr of the lines.</param>
public sealed record ChartLinks(IReadOnlyList<double> Ends, XElem Shape);

public sealed class ChartSeries
{
    public int Index { get; init; }
    public int Order { get; init; }
    public string? NameFormula { get; init; }
    public string? Name { get; init; }
    public ChartData? Categories { get; init; }
    public ChartData Values { get; init; } = new();
    /// <summary>Where each column begins, when that is not the axis: it reaches from there by its value. Not for stacks.</summary>
    public IReadOnlyList<double>? Bases { get; init; }
    public ChartData? BubbleSizes { get; init; }
    public XElem? Shape { get; init; }
    public ChartMarker? Marker { get; init; }
    public bool Smooth { get; init; }
    public bool InvertIfNegative { get; init; }
    public double Explosion { get; init; }
    public ChartLabels? Labels { get; init; }
    /// <summary>Points with a look of their own.</summary>
    public IReadOnlyDictionary<int, (XElem? Shape, ChartMarker? Marker, double? Explosion)> Points { get; init; } = new Dictionary<int, (XElem?, ChartMarker?, double?)>();
    public IReadOnlyList<ChartTrendline> Trendlines { get; init; } = [];
    public IReadOnlyList<ChartErrorBars> ErrorBars { get; init; } = [];
}

/// <summary>Series drawn the same way on the same axes (one c:barChart, c:lineChart…); a combination chart has several.</summary>
public sealed class ChartGroup
{
    public required ChartKind Kind { get; init; }
    public ChartGrouping Grouping { get; init; }
    public bool VaryColors { get; init; }
    public IReadOnlyList<ChartSeries> Series { get; init; } = [];
    public IReadOnlyList<string> AxisIds { get; init; } = [];
    public ChartLabels? Labels { get; init; }
    /// <summary>Space between groups of columns, in percent of a column's width.</summary>
    public double GapWidth { get; init; } = 150;
    public double Overlap { get; init; }
    public double HoleSize { get; init; } = 10;
    public double FirstAngle { get; init; }
    public double BubbleScale { get; init; } = 100;
    public bool BubbleByWidth { get; init; }
    /// <summary>Line and radar charts: markers are on; scatter charts: "lineMarker", "marker", "smoothMarker"…; radar: "standard", "marker", "filled".</summary>
    public bool Markers { get; init; }
    public string? Style { get; init; }
    public XElem? HighLowLines { get; init; }
    public XElem? DropLines { get; init; }
    /// <summary>c:upDownBars.</summary>
    public XElem? UpDownBars { get; init; }
    public ChartLinks? Links { get; init; }
}

public sealed class ChartAxis
{
    public required string Id { get; init; }
    public string? CrossId { get; init; }
    public required ChartAxisKind Kind { get; init; }
    /// <summary>"b", "l", "r", "t".</summary>
    public string Position { get; init; } = "b";
    public bool Deleted { get; init; }
    public double? Min { get; init; }
    public double? Max { get; init; }
    public double? Major { get; init; }
    public double? Minor { get; init; }
    public double? LogBase { get; init; }
    public bool Reversed { get; init; }
    /// <summary>c:majorGridlines / c:minorGridlines (their c:spPr inside), null without gridlines.</summary>
    public XElem? MajorGrid { get; init; }
    public XElem? MinorGrid { get; init; }
    public ChartText? Title { get; init; }
    public string? Format { get; init; }
    public bool FormatFromSource { get; init; } = true;
    /// <summary>"none", "in", "out", "cross".</summary>
    public string MajorTicks { get; init; } = "out";
    public string MinorTicks { get; init; } = "none";
    /// <summary>"nextTo", "low", "high", "none".</summary>
    public string LabelPosition { get; init; } = "nextTo";
    /// <summary>Where this axis cuts the other one: "autoZero", "min", "max" or a value.</summary>
    public string Crosses { get; init; } = "autoZero";
    public double? CrossesAt { get; init; }
    /// <summary>For the value axis: points sit between the tick marks of the category axis, not on them.</summary>
    public bool Between { get; init; } = true;
    public int? LabelSkip { get; init; }
    public int? TickSkip { get; init; }
    public double LabelOffset { get; init; } = 100;
    public bool SingleLevel { get; init; }
    /// <summary>A category axis that turns into a date axis when its cells hold dates.</summary>
    public bool Automatic { get; init; }
    /// <summary>Dates: "days", "months", "years"; null = found from the data.</summary>
    public string? BaseUnit { get; init; }
    public string? MajorUnit { get; init; }
    /// <summary>What values are divided by for the labels (thousands, millions), and the word shown for it.</summary>
    public double DisplayUnit { get; init; } = 1;
    public ChartText? DisplayUnitLabel { get; init; }
    public string? DisplayUnitName { get; init; }
    public XElem? Shape { get; init; }
    public XElem? TextLook { get; init; }
}

public sealed class ChartLegend
{
    /// <summary>"r", "l", "t", "b", "tr".</summary>
    public string Position { get; init; } = "r";
    public bool Overlay { get; init; }
    public ChartPlace? Place { get; init; }
    /// <summary>Entries that were removed.</summary>
    public IReadOnlySet<int> Hidden { get; init; } = new HashSet<int>();
    public XElem? Shape { get; init; }
    public XElem? TextLook { get; init; }
}

/// <summary>A chart as c:chartSpace describes it. Looks stay as their elements (c:spPr, c:txPr) until somebody draws them.</summary>
public sealed class ChartModel
{
    public required XElem Root { get; init; }
    public IReadOnlyList<ChartGroup> Groups { get; init; } = [];
    public IReadOnlyList<ChartAxis> Axes { get; init; } = [];
    /// <summary>Null = no title element (a chart of one series may still show its name, see <see cref="AutoTitleDeleted"/>).</summary>
    public ChartText? Title { get; init; }
    public bool AutoTitleDeleted { get; init; }
    public ChartLegend? Legend { get; init; }
    public ChartPlace? PlotPlace { get; init; }
    /// <summary>1…48: the look of everything that has none of its own (Office 2007–2010 charts, files of other programs).</summary>
    public int Style { get; init; } = 2;
    /// <summary>Without the mark Office 2010 and later leave next to the style number (c14:style), as in files of other programs: lines are thinner and black.</summary>
    public bool Unstyled { get; init; }
    /// <summary>One of the kinds of Office 2016 (<see cref="NewChartReader"/>), which take their distances a little differently.</summary>
    public bool IsNew { get; init; }
    public bool RoundedCorners { get; init; }
    /// <summary>"gap", "zero", "span".</summary>
    public string BlanksAs { get; init; } = "gap";
    public bool Date1904 { get; init; }
    public XElem? Shape { get; init; }
    public XElem? PlotShape { get; init; }
    public XElem? TextLook { get; init; }

    /// <summary>All series in the order of the legend.</summary>
    public IEnumerable<(ChartGroup Group, ChartSeries Series)> AllSeries => Groups.SelectMany(g => g.Series.Select(s => (g, s)));
}
