using System.Globalization;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Charts;

/// <summary>Current values of a range for a chart: numbers, texts or nulls (empty cells), in reading order.</summary>
public sealed record ChartCells(IReadOnlyList<object?> Values, string? Format);

/// <summary>Reads c:chartSpace.</summary>
public sealed class ChartReader
{
    /// <summary>
    /// What a yes / no element that is missing means. The standard says "yes"; Office 2007 left elements out to say "no", and Office
    /// tells its files apart by their version. Files of other programs follow the standard — often to their authors' surprise.
    /// </summary>
    private readonly bool _missing;
    private readonly Func<string, ChartCells?>? _live;

    private ChartReader(bool office2007, Func<string, ChartCells?>? live)
    {
        _missing = !office2007;
        _live = live;
    }

    /// <param name="live">Gives the current cells of a formula; null (or a null answer) = the values saved in the chart.</param>
    public static ChartModel Read(XElem root, bool office2007 = false, Func<string, ChartCells?>? live = null) =>
        // the ranges of a pivot chart also cover totals and headings it does not show: only its saved points are right
        new ChartReader(office2007, root.Child("c:pivotSource") is null ? live : null).Space(root);

    private ChartModel Space(XElem root)
    {
        var chart = root.Child("c:chart");
        var plot = chart?.Child("c:plotArea");
        var groups = new List<ChartGroup>();
        var axes = new List<ChartAxis>();
        foreach (var e in plot?.Children ?? [])
        {
            if (e.Local.EndsWith("Chart", StringComparison.Ordinal)) groups.Add(Group(e));
            else if (e.Name is "c:catAx" or "c:valAx" or "c:dateAx" or "c:serAx") axes.Add(Axis(e));
        }
        var legend = chart?.Child("c:legend");
        var unstyled = _missing && root.Child("mc:AlternateContent") is null;
        var style = root.Child("c:style")?.Int("val") ?? root.Child("mc:AlternateContent")?.Path("mc:Fallback", "c:style")?.Int("val") ?? 2;
        return new ChartModel
        {
            Root = root, Groups = groups, Axes = axes, Title = Text(chart?.Child("c:title")), AutoTitleDeleted = Flag(chart, "c:autoTitleDeleted", _missing),
            PlotPlace = Place(plot?.Child("c:layout")), Style = Math.Clamp(style > 100 ? style - 100 : style, 1, 48), Unstyled = unstyled, RoundedCorners = Flag(root, "c:roundedCorners", _missing), BlanksAs = Val(chart, "c:dispBlanksAs") ?? "zero",
            Date1904 = Flag(root, "c:date1904", _missing), Shape = root.Child("c:spPr"), PlotShape = plot?.Child("c:spPr"), TextLook = root.Child("c:txPr"),
            Legend = legend is null ? null : new ChartLegend
            {
                Position = Val(legend, "c:legendPos") ?? "r", Overlay = Flag(legend, "c:overlay", _missing), Place = Place(legend.Child("c:layout")), Shape = legend.Child("c:spPr"), TextLook = legend.Child("c:txPr"),
                Hidden = legend.ChildrenNamed("c:legendEntry").Where(x => Flag(x, "c:delete", false)).Select(x => Number(x, "c:idx") is { } i ? (int)i : -1).ToHashSet(),
            },
        };
    }

    private ChartGroup Group(XElem e)
    {
        var name = e.Local.Replace("3D", "", StringComparison.Ordinal);
        var bars = Val(e, "c:barDir") == "bar";
        var kind = name switch
        {
            "barChart" => bars ? ChartKind.Bar : ChartKind.Column, "lineChart" => ChartKind.Line, "areaChart" => ChartKind.Area, "pieChart" or "ofPieChart" => ChartKind.Pie, "doughnutChart" => ChartKind.Doughnut,
            "scatterChart" => ChartKind.Scatter, "bubbleChart" => ChartKind.Bubble, "radarChart" => ChartKind.Radar, "stockChart" => ChartKind.Stock, _ => ChartKind.Surface,
        };
        var grouping = Val(e, "c:grouping") switch { "stacked" => ChartGrouping.Stacked, "percentStacked" => ChartGrouping.PercentStacked, _ => ChartGrouping.Clustered };
        return new ChartGroup
        {
            Kind = kind, Grouping = grouping, VaryColors = Flag(e, "c:varyColors", _missing), Labels = Labels(e.Child("c:dLbls")), AxisIds = [.. e.ChildrenNamed("c:axId").Select(a => a["val"] ?? "")],
            GapWidth = Number(e, "c:gapWidth") ?? 150, Overlap = Number(e, "c:overlap") ?? 0, HoleSize = Number(e, "c:holeSize") ?? 10, FirstAngle = Number(e, "c:firstSliceAng") ?? 0, BubbleScale = Number(e, "c:bubbleScale") ?? 100,
            BubbleByWidth = Val(e, "c:sizeRepresents") == "w", Style = Val(e, "c:scatterStyle") ?? Val(e, "c:radarStyle"),
            Markers = kind switch { ChartKind.Line => Flag(e, "c:marker", _missing), ChartKind.Radar => Val(e, "c:radarStyle") == "marker", ChartKind.Scatter or ChartKind.Stock => true, _ => false },
            HighLowLines = e.Child("c:hiLowLines"), DropLines = e.Child("c:dropLines"), UpDownBars = e.Child("c:upDownBars"),
            Series = [.. e.ChildrenNamed("c:ser").Select((s, i) => Series(s, i, kind)).OrderBy(s => s.Order)],
        };
    }

    private ChartSeries Series(XElem e, int position, ChartKind kind)
    {
        var lines = kind is ChartKind.Line or ChartKind.Scatter;
        var points = new Dictionary<int, (XElem?, ChartMarker?, double?)>();
        foreach (var p in e.ChildrenNamed("c:dPt"))
            if (Number(p, "c:idx") is { } i) points[(int)i] = (p.Child("c:spPr"), Marker(p.Child("c:marker")), Number(p, "c:explosion"));
        var tx = e.Child("c:tx");
        var formula = tx?.Path("c:strRef", "c:f")?.Text;
        var name = formula is not null && _live?.Invoke(formula) is { } cells ? string.Join(' ', cells.Values.Select(v => Convert.ToString(v, CultureInfo.CurrentCulture)))
            : tx?.Child("c:v")?.Text ?? (tx?.Path("c:strRef", "c:strCache") is { } cache ? string.Join(' ', cache.ChildrenNamed("c:pt").Select(p => p.Child("c:v")?.Text ?? "")) : null);
        return new ChartSeries
        {
            Index = (int)(Number(e, "c:idx") ?? position), Order = (int)(Number(e, "c:order") ?? position), NameFormula = formula, Name = string.IsNullOrEmpty(name) ? null : name,
            Categories = Data(e.Child("c:cat") ?? e.Child("c:xVal")), Values = Data(e.Child("c:val") ?? e.Child("c:yVal")) ?? new ChartData(), BubbleSizes = Data(e.Child("c:bubbleSize")),
            Shape = e.Child("c:spPr"), Marker = Marker(e.Child("c:marker")), Smooth = lines && Flag(e, "c:smooth", _missing), InvertIfNegative = kind is ChartKind.Column or ChartKind.Bar && Flag(e, "c:invertIfNegative", _missing), Explosion = Number(e, "c:explosion") ?? 0,
            Labels = Labels(e.Child("c:dLbls")), Points = points,
            Trendlines = [.. e.ChildrenNamed("c:trendline").Select(t => new ChartTrendline(Val(t, "c:trendlineType") ?? "linear", t.Child("c:spPr"), t.Child("c:name")?.Text, Number(t, "c:forward") ?? 0, Number(t, "c:backward") ?? 0,
                Number(t, "c:intercept"), (int)(Number(t, "c:order") ?? 2), (int)(Number(t, "c:period") ?? 2), Flag(t, "c:dispEq", false), Flag(t, "c:dispRSqr", false)))],
            ErrorBars = [.. e.ChildrenNamed("c:errBars").Select(b => new ChartErrorBars(Val(b, "c:errDir") != "x", Val(b, "c:errBarType") ?? "both", Val(b, "c:errValType") ?? "fixedVal", Number(b, "c:val") ?? 0,
                Data(b.Child("c:plus")), Data(b.Child("c:minus")), Flag(b, "c:noEndCap", _missing), b.Child("c:spPr")))],
        };
    }

    private static ChartMarker? Marker(XElem? e) => e is null ? null : new ChartMarker(Val(e, "c:symbol") is { } s && s != "auto" ? s : null, Number(e, "c:size") ?? 5, e.Child("c:spPr"));

    private ChartLabels? Labels(XElem? e)
    {
        if (e is null) return null;
        var points = new Dictionary<int, (ChartLabels, XElem?, ChartPlace?)>();
        foreach (var p in e.ChildrenNamed("c:dLbl"))
            if (Number(p, "c:idx") is { } i) points[(int)i] = (One(p, null), p.Path("c:tx", "c:rich"), Place(p.Child("c:layout")));
        return One(e, points);

        ChartLabels One(XElem x, Dictionary<int, (ChartLabels, XElem?, ChartPlace?)>? own)
        {
            var deleted = Flag(x, "c:delete", false);
            var format = x.Child("c:numFmt");
            return new ChartLabels
            {
                Deleted = deleted, Value = !deleted && Flag(x, "c:showVal", _missing), Category = !deleted && Flag(x, "c:showCatName", _missing), Series = !deleted && Flag(x, "c:showSerName", _missing),
                Percent = !deleted && Flag(x, "c:showPercent", _missing), Key = !deleted && Flag(x, "c:showLegendKey", _missing), BubbleSize = !deleted && Flag(x, "c:showBubbleSize", _missing), Position = Val(x, "c:dLblPos"),
                Separator = x.Child("c:separator")?.Text, Format = format?["formatCode"], FormatFromSource = format?.Bool("sourceLinked") ?? format is null, Shape = x.Child("c:spPr"), TextLook = x.Child("c:txPr"),
                LeaderLines = Flag(x, "c:showLeaderLines", false), Points = own ?? [],
            };
        }
    }

    private ChartAxis Axis(XElem e)
    {
        var scaling = e.Child("c:scaling");
        var format = e.Child("c:numFmt");
        var units = e.Child("c:dispUnits");
        var unit = units is null ? null : Val(units, "c:builtInUnit");
        return new ChartAxis
        {
            Id = Val(e, "c:axId") ?? "", CrossId = Val(e, "c:crossAx"), Kind = e.Name switch { "c:valAx" => ChartAxisKind.Value, "c:dateAx" => ChartAxisKind.Date, "c:serAx" => ChartAxisKind.Series, _ => ChartAxisKind.Category },
            Position = Val(e, "c:axPos") ?? "b", Deleted = Flag(e, "c:delete", _missing), Min = Number(scaling, "c:min"), Max = Number(scaling, "c:max"), LogBase = Number(scaling, "c:logBase"), Reversed = Val(scaling, "c:orientation") == "maxMin",
            Major = Number(e, "c:majorUnit") is > 0 and var major ? major : null, Minor = Number(e, "c:minorUnit") is > 0 and var minor ? minor : null, MajorGrid = e.Child("c:majorGridlines"), MinorGrid = e.Child("c:minorGridlines"), Title = Text(e.Child("c:title")),
            Format = format?["formatCode"], FormatFromSource = format?.Bool("sourceLinked") ?? format is null, MajorTicks = Val(e, "c:majorTickMark") ?? (_missing ? "cross" : "out"), MinorTicks = Val(e, "c:minorTickMark") ?? (_missing ? "cross" : "none"), LabelPosition = Val(e, "c:tickLblPos") ?? "nextTo",
            Crosses = Val(e, "c:crosses") ?? "autoZero", CrossesAt = Number(e, "c:crossesAt"), Between = Val(e, "c:crossBetween") != "midCat", LabelSkip = Number(e, "c:tickLblSkip") is { } ls ? (int)ls : null, TickSkip = Number(e, "c:tickMarkSkip") is { } ts ? (int)ts : null,
            LabelOffset = Number(e, "c:lblOffset") ?? 100, SingleLevel = Flag(e, "c:noMultiLvlLbl", _missing), Automatic = Flag(e, "c:auto", _missing), BaseUnit = Val(e, "c:baseTimeUnit"), MajorUnit = Val(e, "c:majorTimeUnit"),
            DisplayUnit = Number(units, "c:custUnit") ?? unit switch
            {
                "hundreds" => 1e2, "thousands" => 1e3, "tenThousands" => 1e4, "hundredThousands" => 1e5, "millions" => 1e6, "tenMillions" => 1e7, "hundredMillions" => 1e8, "billions" => 1e9, "trillions" => 1e12, _ => 1,
            },
            DisplayUnitName = unit, DisplayUnitLabel = Text(units?.Child("c:dispUnitsLbl")), Shape = e.Child("c:spPr"), TextLook = e.Child("c:txPr"),
        };
    }

    private ChartText? Text(XElem? e)
    {
        if (e is null) return null;
        var tx = e.Child("c:tx");
        var reference = tx?.Child("c:strRef");
        var formula = reference?.Child("c:f")?.Text;
        var text = formula is not null && _live?.Invoke(formula) is { } cells ? string.Join(' ', cells.Values.Select(v => Convert.ToString(v, CultureInfo.CurrentCulture)))
            : reference?.Child("c:strCache") is { } cache ? string.Join(' ', cache.ChildrenNamed("c:pt").Select(p => p.Child("c:v")?.Text ?? "")) : null;
        return new ChartText { Rich = tx?.Child("c:rich"), CellText = text, Place = Place(e.Child("c:layout")), Overlay = Flag(e, "c:overlay", _missing), Shape = e.Child("c:spPr"), TextLook = e.Child("c:txPr") };
    }

    private static ChartPlace? Place(XElem? layout)
    {
        if (layout?.Child("c:manualLayout") is not { } m) return null;
        double? w = Number(m, "c:w"), h = Number(m, "c:h"), x = Number(m, "c:x"), y = Number(m, "c:y");
        // "edge" for the size gives the right / bottom side instead
        if (Val(m, "c:wMode") == "edge" && w is { } right && x is { } left) w = right - left;
        if (Val(m, "c:hMode") == "edge" && h is { } bottom && y is { } top) h = bottom - top;
        return new ChartPlace(x, y, w, h, Val(m, "c:layoutTarget") == "inner");
    }

    // ───────────── values ─────────────

    private ChartData? Data(XElem? e)
    {
        if (e is null || e.Children.Count == 0) return null;
        var source = e.Children[0]; // c:numRef, c:strRef, c:multiLvlStrRef, c:numLit, c:strLit
        var formula = source.Child("c:f")?.Text;
        if (formula is not null && _live?.Invoke(formula) is { } cells) return FromCells(formula, cells);
        var cache = source.Child("c:numCache") ?? source.Child("c:strCache") ?? source.Child("c:multiLvlStrCache") ?? source;
        var count = (int)Math.Clamp(Number(cache, "c:ptCount") ?? cache.ChildrenNamed("c:pt").Count(), 0, 1_048_576);
        if (cache.Name == "c:multiLvlStrCache")
        {
            var levels = cache.ChildrenNamed("c:lvl").ToList();
            var inner = new string?[count];
            if (levels.Count > 0) Fill(levels[0], inner);
            var outer = new List<SortedDictionary<int, string>>();
            foreach (var l in levels.Skip(1))
            {
                var d = new SortedDictionary<int, string>();
                foreach (var p in l.ChildrenNamed("c:pt")) d[p.Int("idx") ?? 0] = p.Child("c:v")?.Text ?? "";
                outer.Add(d);
            }
            return new ChartData { Formula = formula, Texts = inner, OuterLevels = outer };
        }
        if (source.Name is "c:strRef" or "c:strLit")
        {
            var texts = new string?[count];
            Fill(cache, texts);
            return new ChartData { Formula = formula, Texts = texts };
        }
        var numbers = new double?[count];
        foreach (var p in cache.ChildrenNamed("c:pt"))
            if (p.Int("idx") is { } i && i >= 0 && i < count && double.TryParse(p.Child("c:v")?.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out var v)) numbers[i] = v;
        return new ChartData { Formula = formula, Numbers = numbers, IsNumeric = true, Format = cache.Child("c:formatCode")?.Text };

        static void Fill(XElem from, string?[] to)
        {
            foreach (var p in from.ChildrenNamed("c:pt"))
                if (p.Int("idx") is { } i && i >= 0 && i < to.Length) to[i] = p.Child("c:v")?.Text;
        }
    }

    private static ChartData FromCells(string formula, ChartCells cells)
    {
        var numeric = cells.Values.All(v => v is null or double) && cells.Values.Any(v => v is double);
        return new ChartData
        {
            Formula = formula, IsNumeric = numeric, Format = cells.Format, Numbers = [.. cells.Values.Select(v => v as double?)],
            Texts = numeric ? [] : [.. cells.Values.Select(v => v is null ? null : Convert.ToString(v, CultureInfo.CurrentCulture))],
        };
    }

    private static bool Flag(XElem? parent, string name, bool missing) => parent?.Child(name) is { } c ? c.Bool("val") ?? true : missing;

    private static string? Val(XElem? parent, string name) => parent?.Child(name)?["val"];

    /// <summary>A number; percent signs of strict files are dropped.</summary>
    private static double? Number(XElem? parent, string name) =>
        Val(parent, name) is { } s && double.TryParse(s.EndsWith('%') ? s.AsSpan(0, s.Length - 1) : s, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : null;
}
