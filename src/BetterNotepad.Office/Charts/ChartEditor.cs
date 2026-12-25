using System.Globalization;
using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Charts;

/// <summary>
/// Changes a chart part. Every operation gives a new editor over the changed text; what it does not touch stays as the file has
/// it, also elements this app does not know. Undo = keep the old editor.
/// </summary>
public sealed class ChartEditor
{
    private static readonly string[] ChartOrder = ["c:title", "c:autoTitleDeleted", "c:pivotFmts", "c:view3D", "c:floor", "c:sideWall", "c:backWall", "c:plotArea", "c:legend", "c:plotVisOnly", "c:dispBlanksAs", "c:showDLblsOverMax", "c:extLst"];

    private static readonly string[] AxisOrder =
    [
        "c:axId", "c:scaling", "c:delete", "c:axPos", "c:majorGridlines", "c:minorGridlines", "c:title", "c:numFmt", "c:majorTickMark", "c:minorTickMark", "c:tickLblPos", "c:spPr", "c:txPr", "c:crossAx", "c:crosses", "c:crossesAt",
        "c:auto", "c:lblAlgn", "c:lblOffset", "c:crossBetween", "c:baseTimeUnit", "c:majorUnit", "c:majorTimeUnit", "c:minorUnit", "c:minorTimeUnit", "c:tickLblSkip", "c:tickMarkSkip", "c:noMultiLvlLbl", "c:dispUnits", "c:extLst",
    ];

    /// <summary>The parts of a series; one order serves all chart types.</summary>
    private static readonly string[] SeriesOrder =
    [
        "c:idx", "c:order", "c:tx", "c:spPr", "c:invertIfNegative", "c:pictureOptions", "c:marker", "c:explosion", "c:dPt", "c:dLbls", "c:trendline", "c:errBars", "c:cat", "c:xVal", "c:val", "c:yVal", "c:bubbleSize", "c:bubble3D", "c:shape", "c:smooth", "c:extLst",
    ];

    private static readonly string[] GroupOrder =
    [
        "c:barDir", "c:scatterStyle", "c:radarStyle", "c:grouping", "c:varyColors", "c:ser", "c:dLbls", "c:gapWidth", "c:overlap", "c:dropLines", "c:hiLowLines", "c:upDownBars", "c:marker", "c:firstSliceAng", "c:holeSize", "c:bubbleScale", "c:axId",
    ];

    private readonly XElem _root;
    private readonly XElem _chart;
    private readonly XElem _plot;

    public ChartEditor(string xml)
    {
        Xml = xml;
        _root = XmlParser.Parse(xml);
        _chart = _root.Child("c:chart") ?? throw new InvalidDataException("This is not a chart.");
        _plot = _chart.Child("c:plotArea") ?? throw new InvalidDataException("The chart has no plot area.");
    }

    /// <summary>The text of the chart part.</summary>
    public string Xml { get; }

    public ChartModel Read(Func<string, ChartCells?>? live = null) => ChartReader.Read(_root, false, live);

    private ChartEditor Change(Action<XmlPatch> change)
    {
        var p = new XmlPatch(Xml, _root);
        change(p);
        return new ChartEditor(p.Apply());
    }

    private IEnumerable<XElem> Groups => _plot.Children.Where(e => e.Local.EndsWith("Chart", StringComparison.Ordinal));

    private List<XElem> Series => [.. Groups.SelectMany(g => g.ChildrenNamed("c:ser"))];

    // ───────────── title, legend, axis titles ─────────────

    /// <summary>Typed title; null removes it. The look of an existing title is kept.</summary>
    public ChartEditor SetTitle(string? text) => Change(p =>
    {
        if (text is null)
        {
            p.Set(_chart, "c:title", null, ChartOrder);
            p.Set(_chart, "c:autoTitleDeleted", "<c:autoTitleDeleted val=\"1\"/>", ChartOrder);
            return;
        }
        p.Set(_chart, "c:title", Retyped(_chart.Child("c:title"), text) ?? ChartBuilder.Title(text), ChartOrder);
        p.Set(_chart, "c:autoTitleDeleted", "<c:autoTitleDeleted val=\"0\"/>", ChartOrder);
    });

    /// <summary>A title above the chart, or over it, where it takes no room away.</summary>
    public ChartEditor SetTitle(string? text, bool overlay)
    {
        var made = SetTitle(text);
        return text is null ? made : made.Change(p => p.Set(made._chart.Child("c:title")!, "c:overlay", $"<c:overlay val=\"{(overlay ? 1 : 0)}\"/>", ["c:tx", "c:layout", "c:overlay", "c:spPr", "c:txPr"]));
    }

    /// <summary>The title of an axis by its id (<see cref="ChartAxis.Id"/>); null removes it.</summary>
    public ChartEditor SetAxisTitle(string axisId, string? text) => Change(p =>
    {
        var axis = Axis(axisId);
        var upright = axis.Child("c:axPos")?["val"] is "b" or "t";
        p.Set(axis, "c:title", text is null ? null : Retyped(axis.Child("c:title"), text) ?? ChartBuilder.AxisTitle(text, upright), AxisOrder);
    });

    /// <summary>"b", "r", "t", "l"; null removes the legend.</summary>
    public ChartEditor SetLegend(string? position) => Change(p =>
    {
        if (position is not null && _chart.Child("c:legend") is { } legend)
        {
            string[] order = ["c:legendPos", "c:legendEntry", "c:layout", "c:overlay", "c:spPr", "c:txPr"];
            p.Set(legend, "c:legendPos", $"<c:legendPos val=\"{position}\"/>", order);
            p.Set(legend, "c:layout", null, order); // a place chosen by hand belonged to the old side
            return;
        }
        p.Set(_chart, "c:legend", position is null ? null : ChartBuilder.Legend(position), ChartOrder);
    });

    /// <summary>A title with other words: the paragraph and run looks of the old one are used again. Null when it has none to keep.</summary>
    private string? Retyped(XElem? title, string text)
    {
        if (title is null) return null;
        var rich = title.Path("c:tx", "c:rich");
        var properties = rich?.Child("a:p")?.Child("a:pPr") ?? title.Path("c:txPr", "a:p", "a:pPr");
        var run = rich?.Descendant("a:rPr");
        var body = rich ?? title.Child("c:txPr");
        if (body is null) return null;
        string Raw(XElem? e) => e is null ? "" : Xml[e.Start..e.End];
        var head = Raw(body.Child("a:bodyPr")) is { Length: > 0 } b ? b : "<a:bodyPr/>";
        var paragraphs = string.Concat(text.Replace("\r\n", "\n", StringComparison.Ordinal).Split('\n').Select(l => $"<a:p>{Raw(properties)}<a:r>{Raw(run)}<a:t>{XmlText.Content(l)}</a:t></a:r></a:p>"));
        // the kept pieces may come from a file with other prefixes: they are only reused when the usual ones are declared
        if (!Xml.AsSpan(_root.Start, _root.ContentStart - _root.Start).Contains("xmlns:a=", StringComparison.Ordinal) || !Xml.AsSpan(_root.Start, _root.ContentStart - _root.Start).Contains("xmlns:c=", StringComparison.Ordinal)) return null;
        return $"<c:title><c:tx><c:rich>{head}<a:lstStyle/>{paragraphs}</c:rich></c:tx>{Raw(title.Child("c:layout"))}{(title.Child("c:overlay") is { } o ? Raw(o) : "<c:overlay val=\"0\"/>")}{Raw(title.Child("c:spPr"))}</c:title>";
    }

    // ───────────── axes ─────────────

    private XElem Axis(string id) => _plot.Children.FirstOrDefault(a => a.Child("c:axId")?["val"] == id && a.Local.EndsWith("Ax", StringComparison.Ordinal)) ?? throw new ArgumentException("The chart has no such axis.", nameof(id));

    /// <summary>Fixed ends and step of a value axis; null = automatic.</summary>
    public ChartEditor SetScale(string axisId, double? min, double? max, double? major) => Change(p =>
    {
        var axis = Axis(axisId);
        string[] order = ["c:logBase", "c:orientation", "c:max", "c:min"];
        if (axis.Child("c:scaling") is { } scaling)
        {
            p.Set(scaling, "c:max", Value("c:max", max), order);
            p.Set(scaling, "c:min", Value("c:min", min), order);
        }
        else p.Set(axis, "c:scaling", $"<c:scaling><c:orientation val=\"minMax\"/>{Value("c:max", max)}{Value("c:min", min)}</c:scaling>", AxisOrder);
        p.Set(axis, "c:majorUnit", Value("c:majorUnit", major), AxisOrder);

        static string? Value(string name, double? v) => v is { } x ? string.Create(CultureInfo.InvariantCulture, $"<{name} val=\"{x:R}\"/>") : null;
    });

    public ChartEditor SetGridlines(string axisId, bool on) => Change(p =>
    {
        var axis = Axis(axisId);
        if (on && axis.Child("c:majorGridlines") is not null) return;
        p.Set(axis, "c:majorGridlines", on ? "<c:majorGridlines><c:spPr><a:ln w=\"9525\"><a:solidFill><a:schemeClr val=\"tx1\"><a:lumMod val=\"15000\"/><a:lumOff val=\"85000\"/></a:schemeClr></a:solidFill></a:ln></c:spPr></c:majorGridlines>" : null, AxisOrder);
    });

    /// <summary>Shows an axis with its line and labels, or hides it; what it looks like stays for the next time.</summary>
    public ChartEditor SetAxisShown(string axisId, bool on) => Change(p => p.Set(Axis(axisId), "c:delete", $"<c:delete val=\"{(on ? 0 : 1)}\"/>", AxisOrder));

    // ───────────── the chart as an object ─────────────

    private static readonly string[] SpaceOrder =
    [
        "c:date1904", "c:lang", "c:roundedCorners", "mc:AlternateContent", "c:style", "c:clrMapOvr", "c:pivotSource", "c:protection", "c:chart", "c:spPr", "c:txPr", "c:externalData", "c:printSettings", "c:userShapes", "c:extLst",
    ];

    /// <summary>The ground of the chart and the line around it; what is null stays. Width in points, dash by its DrawingML name.</summary>
    public ChartEditor SetArea(ObjectColor? fill = null, ObjectColor? line = null, double? width = null, string? dash = null) => Change(p =>
    {
        string[] order = ["a:xfrm", "a:custGeom", "a:prstGeom", .. Fills, "a:ln", "a:effectLst"];
        var shape = _root.Child("c:spPr");
        var outline = line is not null || width is not null || dash is not null;
        if (shape is null)
        {
            var ln = outline ? ObjectEditor.LineXml(Xml, null, false, line, width, dash) : "";
            p.Set(_root, "c:spPr", $"<c:spPr>{(fill is { } f ? ObjectEditor.FillXml(f) : "")}{ln}</c:spPr>", SpaceOrder);
            return;
        }
        if (fill is { } color) ObjectEditor.PutFill(p, shape, ObjectEditor.FillXml(color), order);
        if (outline) p.Set(shape, "a:ln", ObjectEditor.LineXml(Xml, shape.Child("a:ln"), false, line, width, dash), order);
    });

    // ───────────── pivot charts ─────────────

    private const string PivotOptionsUri = "{781A3756-C4B2-4CAC-9D66-4F8BD8637D16}";

    /// <summary>The pivot table a chart takes its data from ("[Book.xlsx]Sheet1!PivotTable1"), null for an ordinary chart; and whether its field buttons are shown.</summary>
    public static (string? Source, bool Buttons) PivotOf(string xml)
    {
        if (!xml.Contains("pivotSource", StringComparison.Ordinal)) return (null, false);
        var root = XmlParser.Parse(xml);
        if (root.Child("c:pivotSource")?.Child("c:name")?.Text is not { Length: > 0 } name) return (null, false);
        // Excel writes the options only when something is shown; without them there are no buttons
        var options = root.Child("c:extLst")?.Children.FirstOrDefault(static e => string.Equals(e["uri"], PivotOptionsUri, StringComparison.OrdinalIgnoreCase))?.Children.FirstOrDefault(static e => e.Local == "pivotOptions");
        return (name, options is not null && options.Children.Any(static e => e.Local.StartsWith("dropZone", StringComparison.Ordinal) && e["val"] is not ("0" or "false")));
    }

    /// <summary>Shows or hides all field buttons of a pivot chart.</summary>
    public ChartEditor SetFieldButtons(bool on) => Change(p =>
    {
        var options = on ? $"<c:ext uri=\"{PivotOptionsUri}\" xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:c14=\"http://schemas.microsoft.com/office/drawing/2007/8/2/chart\"><c14:pivotOptions><c14:dropZoneFilter val=\"1\"/><c14:dropZoneCategories val=\"1\"/><c14:dropZoneData val=\"1\"/><c14:dropZoneSeries val=\"1\"/><c14:dropZonesVisible val=\"1\"/></c14:pivotOptions></c:ext>" : "";
        if (_root.Child("c:extLst") is not { } list) p.Set(_root, "c:extLst", on ? $"<c:extLst>{options}</c:extLst>" : null, SpaceOrder);
        else if (list.Children.FirstOrDefault(static e => string.Equals(e["uri"], PivotOptionsUri, StringComparison.OrdinalIgnoreCase)) is { } old) p.Splice(old.Start, old.End, options);
        else if (on && list.ContentStart < list.End) p.Splice(list.ContentStart, list.ContentStart, options);
        else p.Set(_root, "c:extLst", on ? $"<c:extLst>{options}</c:extLst>" : null, SpaceOrder);
    });

    // ───────────── labels and colors ─────────────

    /// <summary>Data labels on all series: values, or shares in pies.</summary>
    public ChartEditor SetLabels(bool on) => Change(p =>
    {
        foreach (var g in Groups)
        {
            var kind = KindOf(g);
            p.Set(g, "c:dLbls", ChartBuilder.Labels(on, kind), GroupOrder);
            foreach (var s in g.ChildrenNamed("c:ser")) p.Set(s, "c:dLbls", null, SeriesOrder);
        }
    });

    /// <summary>The color of a series (by its place in the chart).</summary>
    public ChartEditor SetSeriesColor(int series, Rgba color) => SetSeriesColor(series, new ObjectColor(color));

    /// <summary>The color of a series; one of the theme goes on following it.</summary>
    public ChartEditor SetSeriesColor(int series, ObjectColor color) => Change(p =>
    {
        var s = Series[series];
        var group = Groups.First(g => g.Children.Contains(s));
        var kind = KindOf(group);
        var fill = ObjectEditor.FillXml(color);
        if (kind is ChartKind.Pie or ChartKind.Doughnut)
        {
            foreach (var d in s.ChildrenNamed("c:dPt")) p.Remove(d);
            p.Set(s, "c:spPr", ChartBuilder.SeriesShape(kind, fill), SeriesOrder);
            return;
        }
        var lines = kind is ChartKind.Line or ChartKind.Radar || (kind == ChartKind.Scatter && s.Path("c:spPr", "a:ln", "a:noFill") is null);
        if (s.Child("c:spPr") is not { } shape) p.Set(s, "c:spPr", ChartBuilder.SeriesShape(kind, fill, lines), SeriesOrder);
        else if (!lines && kind != ChartKind.Scatter) SetFill(p, shape, fill);
        else if (lines && shape.Child("a:ln") is { } ln) SetFill(p, ln, fill);
        else if (lines) p.Set(s, "c:spPr", ChartBuilder.SeriesShape(kind, fill), SeriesOrder);
        if (kind is ChartKind.Line or ChartKind.Scatter or ChartKind.Radar && s.Child("c:marker") is { } marker && marker.Child("c:symbol")?["val"] != "none")
            p.Set(marker, "c:spPr", $"<c:spPr>{fill}<a:ln w=\"9525\">{fill}</a:ln></c:spPr>", ["c:symbol", "c:size", "c:spPr"]);
    });

    /// <summary>The color of one slice or column.</summary>
    public ChartEditor SetPointColor(int series, int point, Rgba color) => SetPointColor(series, point, new ObjectColor(color));

    /// <summary>The color of one slice or column; one of the theme goes on following it.</summary>
    public ChartEditor SetPointColor(int series, int point, ObjectColor color) => Change(p =>
    {
        var s = Series[series];
        var kind = KindOf(Groups.First(g => g.Children.Contains(s)));
        var shape = ChartBuilder.SeriesShape(kind, ObjectEditor.FillXml(color));
        var own = s.ChildrenNamed("c:dPt").FirstOrDefault(d => d.Child("c:idx")?.Int("val") == point);
        if (own is not null) p.Set(own, "c:spPr", shape, ["c:idx", "c:invertIfNegative", "c:marker", "c:bubble3D", "c:explosion", "c:spPr"]);
        else
        {
            var piece = $"<c:dPt><c:idx val=\"{point}\"/>{(kind is ChartKind.Column or ChartKind.Bar ? "<c:invertIfNegative val=\"0\"/>" : "")}<c:bubble3D val=\"0\"/>{shape}</c:dPt>";
            // points are kept in order
            var before = s.ChildrenNamed("c:dPt").LastOrDefault(d => d.Child("c:idx")?.Int("val") < point);
            if (before is not null) p.Replace(before, Xml[before.Start..before.End] + piece);
            else if (s.Child("c:dPt") is { } first) p.Replace(first, piece + Xml[first.Start..first.End]);
            else p.Set(s, "c:dPt", piece, SeriesOrder);
        }
    });

    private static readonly string[] Fills = ["a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill"];

    private static void SetFill(XmlPatch p, XElem shape, string fill)
    {
        if (shape.Children.FirstOrDefault(c => Fills.Contains(c.Name)) is { } old) p.Replace(old, fill);
        else p.Set(shape, "a:solidFill", fill, ["a:xfrm", "a:custGeom", "a:prstGeom", "a:solidFill"]);
    }

    // ───────────── type and data ─────────────

    private static ChartKind KindOf(XElem group) => group.Local.Replace("3D", "", StringComparison.Ordinal) switch
    {
        "lineChart" => ChartKind.Line, "areaChart" => ChartKind.Area, "pieChart" or "ofPieChart" => ChartKind.Pie, "doughnutChart" => ChartKind.Doughnut, "scatterChart" => ChartKind.Scatter, "bubbleChart" => ChartKind.Bubble,
        "radarChart" => ChartKind.Radar, "stockChart" => ChartKind.Stock, "surfaceChart" => ChartKind.Surface, _ => group.Child("c:barDir")?["val"] == "bar" ? ChartKind.Bar : ChartKind.Column,
    };

    /// <summary>
    /// Makes the whole chart another type. Data, title, legend and axis titles stay; the series get the standard look of the new
    /// type (their own colors when they had plain ones).
    /// </summary>
    public ChartEditor SetKind(ChartKind kind, ChartGrouping grouping = ChartGrouping.Clustered, bool markers = false, bool smooth = false)
    {
        var model = Read();
        var colors = Series.Select(ColorOf).ToList();
        var data = model.AllSeries.OrderBy(s => s.Series.Order).Select(s => DataOf(s.Series)).ToList();
        var titles = model.Axes.Where(a => a.Title is not null).ToLookup(a => a.Kind is ChartAxisKind.Value && !(model.Groups[0].Kind is ChartKind.Scatter or ChartKind.Bubble && a.Id == model.Groups[0].AxisIds.FirstOrDefault()), a => a.Title!.Plain);
        var spec = new ChartSpec
        {
            Kind = kind, Grouping = grouping, Markers = markers, Smooth = smooth, Series = kind == ChartKind.Pie ? [.. data.Take(1)] : data, Labels = model.Groups.Any(g => g.Labels?.Any == true || g.Series.Any(s => s.Labels?.Any == true)),
            CategoryTitle = titles[false].FirstOrDefault(), ValueTitle = titles[true].FirstOrDefault(),
        };
        var next = Change(p => p.Replace(_plot, ChartBuilder.PlotArea(spec)));
        // explicit colors move along when a series is one color before and after
        if (kind is not (ChartKind.Pie or ChartKind.Doughnut))
            for (var i = 0; i < colors.Count && i < spec.Series.Count; i++)
                if (colors[i] is { } c) next = next.SetSeriesColor(i, c);
        return next;
    }

    private static Rgba? ColorOf(XElem series)
    {
        var shape = series.Child("c:spPr");
        return Rgba.Parse((shape?.Path("a:solidFill", "a:srgbClr") ?? shape?.Path("a:ln", "a:solidFill", "a:srgbClr"))?["val"]);
    }

    private static ChartSeriesData DataOf(ChartSeries s) => new()
    {
        NameFormula = s.NameFormula, Name = s.Name, CategoriesFormula = s.Categories?.Formula, CategoriesFormat = s.Categories?.Format,
        Categories = s.Categories is null ? [] : s.Categories.IsNumeric ? [.. s.Categories.Numbers.Select(n => (object?)n)] : [.. s.Categories.Texts],
        ValuesFormula = s.Values.Formula, Values = s.Values.Numbers, ValuesFormat = s.Values.Format, SizesFormula = s.BubbleSizes?.Formula, Sizes = s.BubbleSizes?.Numbers ?? [],
    };

    /// <summary>
    /// Gives the chart other data: series are matched by place and keep their look; new ones are added to the last group with the
    /// standard look, surplus ones go.
    /// </summary>
    public ChartEditor SetData(IReadOnlyList<ChartSeriesData> data)
    {
        var series = Series;
        if (series.Count == 0 || data.Count == 0) return SetAll(data);
        var last = Groups.Last(g => g.Child("c:ser") is not null);
        var kind = KindOf(last);
        return Change(p =>
        {
            for (var i = 0; i < series.Count; i++)
            {
                var s = series[i];
                if (i >= data.Count) { p.Remove(s); continue; }
                WriteData(p, s, data[i], KindOf(Groups.First(g => g.Children.Contains(s))));
            }
            if (data.Count <= series.Count) return;
            var spec = new ChartSpec { Kind = kind is ChartKind.Stock or ChartKind.Surface ? ChartKind.Line : kind, Markers = series[^1].Path("c:marker", "c:symbol") is { } m && m["val"] != "none", Series = data };
            var text = ChartBuilder.Build(spec);
            var fresh = XmlParser.Parse(text);
            var added = string.Concat(fresh.Path("c:chart", "c:plotArea")!.Children.First(g => g.Local.EndsWith("Chart", StringComparison.Ordinal)).ChildrenNamed("c:ser").Skip(series.Count).Select(s => text[s.Start..s.End]));
            p.Set(last, "c:newSeries", added, [.. GroupOrder.TakeWhile(n => n != "c:dLbls"), "c:newSeries"]);
        });
    }

    private ChartEditor SetAll(IReadOnlyList<ChartSeriesData> data) => Change(p => p.Replace(_plot, ChartBuilder.PlotArea(new ChartSpec { Kind = Groups.FirstOrDefault() is { } g ? KindOf(g) : ChartKind.Column, Series = data })));

    /// <summary>Writes the current values of the cells into the chart, so that other programs show them without the sheet.</summary>
    public ChartEditor Refresh(Func<string, ChartCells?> live) => Change(p =>
    {
        foreach (var e in _root.Descendants().Where(e => e.Name is "c:numRef" or "c:strRef"))
        {
            if (e.Child("c:f")?.Text is not { Length: > 0 } f || live(f) is not { } cells) continue;
            var numeric = cells.Values.Any(v => v is double) && cells.Values.All(v => v is double or null);
            // a reference may turn from texts into numbers; the name of a series is always a text
            var text = e.Name == "c:strRef" && !numeric || IsName(e) ? ChartBuilder.Texts(f, [.. cells.Values.Select(v => Convert.ToString(v, CultureInfo.CurrentCulture))])
                : ChartBuilder.Numbers(f, [.. cells.Values.Select(v => v as double?)], cells.Format ?? e.Path("c:numCache", "c:formatCode")?.Text);
            if (text != Xml[e.Start..e.End]) p.Replace(e, text);
        }

        bool IsName(XElem reference) => _root.Descendants().Any(t => t.Name == "c:tx" && t.Children.Contains(reference));
    });

    private static void WriteData(XmlPatch p, XElem s, ChartSeriesData d, ChartKind kind)
    {
        p.Set(s, "c:tx", ChartBuilder.NameOf(d) is { Length: > 0 } title ? title : null, SeriesOrder);
        var text = $"<c:ser xmlns:c=\"{Namespaces.C}\">{ChartBuilder.DataOf(d, kind)}</c:ser>";
        var parts = XmlParser.Parse(text);
        foreach (var name in new[] { "c:cat", "c:xVal", "c:val", "c:yVal", "c:bubbleSize" })
            p.Set(s, name, parts.Child(name) is { } e ? text[e.Start..e.End] : null, SeriesOrder);
    }
}
