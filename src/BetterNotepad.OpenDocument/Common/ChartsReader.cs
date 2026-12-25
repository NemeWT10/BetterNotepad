using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using BetterNotepad.Office;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Editing;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>A chart read from an OpenDocument file: the chart part of Office and the workbook with its data (null when the data stand in a sheet).</summary>
public sealed record OdfChart(string Xml, byte[]? Workbook);

/// <summary>Turns an embedded chart document into c:chartSpace.</summary>
public sealed class OdfChartReader
{
    /// <summary>The mark of a chart by Office 2010 or later: what is not said looks the usual way then, not like in files of other programs.</summary>
    private const string StyleMark = "<mc:AlternateContent xmlns:mc=\"" + Namespaces.Mc + "\"><mc:Choice Requires=\"c14\" xmlns:c14=\"http://schemas.microsoft.com/office/drawing/2007/8/2/chart\"><c14:style val=\"102\"/></mc:Choice><mc:Fallback><c:style val=\"2\"/></mc:Fallback></mc:AlternateContent>";

    /// <summary>The name the table of the chart gets in its workbook.</summary>
    public const string SheetName = "Sheet1";

    private readonly OdfDocument _document;
    private readonly OdfStyles _styles;
    private readonly OdfPaint _paint;
    private readonly OdfShapeText _text;
    private readonly OdfChartTable? _table;
    private readonly Func<OdfRange, IReadOnlyList<object?>?>? _live;
    private readonly XElem _chart;
    private readonly double _width, _height;
    private bool _usesTable;

    private OdfChartReader(OdfDocument document, XElem chart, double width, double height, Func<OdfRange, IReadOnlyList<object?>?>? live)
    {
        (_document, _chart, _live) = (document, chart, live);
        _styles = new OdfStyles(document);
        _paint = new OdfPaint(_styles);
        _text = new OdfShapeText(document, _styles, _paint);
        _table = OdfChartTable.Read(document, chart.Child("table:table"));
        (_width, _height) = (OdfUnits.Points(chart["svg:width"]) ?? width, OdfUnits.Points(chart["svg:height"]) ?? height);
    }

    /// <summary>Null when the document holds no chart that can be shown.</summary>
    /// <param name="width">The size of its frame in points, used when the chart does not say its own.</param>
    /// <param name="live">The cells of a sheet the chart reads: text, double or null for each; null = not known (the values saved with the chart are taken).</param>
    public static OdfChart? Read(OdfDocument document, double width, double height, Func<OdfRange, IReadOnlyList<object?>?>? live = null)
    {
        if (document.Body is not { Name: "office:chart" } body || body.Child("chart:chart") is not { } chart || chart.Child("chart:plot-area") is null) return null;
        var reader = new OdfChartReader(document, chart, width, height, live);
        var xml = reader.Space();
        return xml is null ? null : new OdfChart(xml, reader._usesTable && reader._table is { } t ? ChartWorkbook.Create(SheetName, t.ToCells()) : null);
    }

    // ───────────── styles ─────────────

    private OdfStyle? Style(XElem? e) => _styles.Find("chart", e?["chart:style-name"]);

    private string? Prop(OdfStyle? style, string attribute) => _styles.Get(style, "style:chart-properties", attribute);

    private bool Is(OdfStyle? style, string attribute, bool missing = false) => XElem.ParseBool(Prop(style, attribute)) ?? missing;

    private double? Number(OdfStyle? style, string attribute) => OdfUnits.Number(Prop(style, attribute));

    private static string S(double v) => v.ToString("R", CultureInfo.InvariantCulture);

    private static string Flag(string element, bool on) => $"<c:{element} val=\"{(on ? 1 : 0)}\"/>";

    /// <summary>c:spPr with fill and line.</summary>
    private string Shape(OdfStyle? style, bool fill = true, bool line = true)
    {
        if (style is null) return "";
        var g = new OdfGraphics(_styles, style);
        var inside = (fill ? _paint.Fill(g, "", _width, _height) : "") + (line ? Line(g) : "") + _paint.Effects(g);
        return inside.Length == 0 ? "" : $"<c:spPr>{inside}</c:spPr>";
    }

    private string Line(OdfGraphics g) => _paint.Line(g);

    /// <summary>c:txPr: letters and their turn.</summary>
    private string Text(OdfStyle? style, bool turned = true)
    {
        if (style is null) return "";
        var letters = _text.Letters("a:defRPr", _text.LettersOf(style));
        return $"<c:txPr>{Body(style, turned)}<a:lstStyle/><a:p><a:pPr>{letters}</a:pPr><a:endParaRPr lang=\"en-US\"/></a:p></c:txPr>";
    }

    private string Body(OdfStyle? style, bool turned)
    {
        var turn = turned ? OdfUnits.Degrees(Prop(style, "style:rotation-angle")) : null;
        if (Prop(style, "style:direction") == "ttb") return "<a:bodyPr rot=\"0\" vert=\"wordArtVert\"/>";
        if (turn is not { } t) return "<a:bodyPr/>";
        t = (t % 360 + 360) % 360;
        if (t > 180) t -= 360;
        return $"<a:bodyPr rot=\"{((long)Math.Round(-t * 60000)).ToString(CultureInfo.InvariantCulture)}\" vert=\"horz\"/>";
    }

    /// <summary>c:title; "" without words.</summary>
    private string Title(XElem? e, bool overlay = false)
    {
        if (e is null || _document.Content.PlainText(e).Trim().Length == 0) return "";
        var style = Style(e);
        var letters = _text.LettersOf(style);
        var paragraphs = new StringBuilder();
        foreach (var p in e.ChildrenNamed("text:p"))
        {
            var runs = _text.Write(XElem.Around("text:box", p), new OdfShapeText.Setting { Size = _ => OdfShapeText.SizeOf(letters, 13) ?? 13 });
            // every paragraph names the look of the title
            var props = $"<a:pPr>{_text.Letters("a:defRPr", letters, 13)}</a:pPr>";
            runs = Regex.Replace(runs, "^<a:p>(<a:pPr[^>]*/>|<a:pPr[^>]*>.*?</a:pPr>)?", _ => "<a:p>" + props, RegexOptions.Singleline);
            paragraphs.Append(runs);
        }
        return $"<c:title><c:tx><c:rich>{Body(style, true)}<a:lstStyle/>{paragraphs}</c:rich></c:tx>{Place(e, false)}{Flag("overlay", overlay)}{Shape(style)}</c:title>";
    }

    /// <summary>c:layout from svg:x… of a title, legend or plot; "" when the program places it.</summary>
    private string Place(XElem e, bool size, bool inner = false)
    {
        if (Is(Style(e), "chart:auto-position") && Is(Style(e), "chart:auto-size", true)) return "";
        if (OdfUnits.Points(e["svg:x"]) is not { } x || OdfUnits.Points(e["svg:y"]) is not { } y || _width <= 0 || _height <= 0) return "";
        double? w = OdfUnits.Points(e["svg:width"]), h = OdfUnits.Points(e["svg:height"]);
        if (size && (w is null || h is null)) return "";
        if (x < 0 || y < 0 || x > _width || y > _height) return "";
        string Share(string name, double v) => $"<c:{name} val=\"{S(Math.Round(v, 6))}\"/>";
        return $"<c:layout><c:manualLayout>{(inner ? "<c:layoutTarget val=\"inner\"/>" : "")}<c:xMode val=\"edge\"/><c:yMode val=\"edge\"/>{Share("x", x / _width)}{Share("y", y / _height)}{(size ? Share("w", Math.Min(1, w!.Value / _width)) + Share("h", Math.Min(1, h!.Value / _height)) : "")}</c:manualLayout></c:layout>";
    }

    private string? Format(string? name) => _styles.FindData(name) is { } data ? OdfNumbers.ToCode(data, n => _styles.FindData(n)) : null;

    // ───────────── data ─────────────

    private sealed record Column(string? Formula, IReadOnlyList<object?> Values);

    private Column? Data(string? address)
    {
        var ranges = OdfRange.Parse(address);
        if (ranges.Count == 0) return null;
        var values = new List<object?>();
        var local = false;
        foreach (var r in ranges)
        {
            if (!r.IsLocal && _live?.Invoke(r) is { } cells) values.AddRange(cells);
            else if (_table is not null)
            {
                local = true;
                values.AddRange(_table.Values(r));
            }
        }
        _usesTable |= local;
        if (values.Count == 0) return null;
        // cells of a sheet nobody knows any more: the table of the chart takes their place only when the addresses fit
        var formula = string.Join(',', ranges.Select(r => r.Formula(SheetName)));
        return new Column(ranges.Count > 1 ? $"({formula})" : formula, values);
    }

    private static string Numbers(Column c, string? format = null) => ChartBuilder.Numbers(c.Formula, [.. c.Values.Select(v => v as double?)], format);

    private static string TextsOrNumbers(Column c) => c.Values.Any(v => v is double) && c.Values.All(v => v is double or null) ? Numbers(c) : ChartBuilder.Texts(c.Formula, [.. c.Values.Select(v => Convert.ToString(v, CultureInfo.InvariantCulture))]);

    private sealed record Series(XElem Element, string Class, bool Secondary, Column? Name, Column? Values, List<Column?> Domains, int Index);

    /// <summary>The series; old files only give one range for all of them.</summary>
    private List<Series> SeriesOf(XElem plot, string kind)
    {
        var list = new List<Series>();
        foreach (var s in plot.ChildrenNamed("chart:series").Take(1000))
            list.Add(new Series(s, Local(s["chart:class"]) ?? kind, s["chart:attached-axis"] == "secondary-y", Data(s["chart:label-cell-address"]), Data(s["chart:values-cell-range-address"]), [.. s.ChildrenNamed("chart:domain").Select(d => Data(d["table:cell-range-address"]))], list.Count));
        if (list.Count > 0 && list.All(s => s.Values is null) && _table is { } t)
        {
            var byRows = Prop(Style(plot), "chart:series-source") == "rows";
            for (var i = 0; i < list.Count; i++)
            {
                var values = byRows ? new OdfRange(OdfRange.Local, i + 1, 1, i + 1, Math.Max(1, t.Columns - 1)) : new OdfRange(OdfRange.Local, 1, i + 1, Math.Max(1, t.Rows.Count - 1), i + 1);
                var name = byRows ? new OdfRange(OdfRange.Local, i + 1, 0, i + 1, 0) : new OdfRange(OdfRange.Local, 0, i + 1, 0, i + 1);
                list[i] = list[i] with { Values = Data(values.ToString()), Name = Data(name.ToString()) };
            }
        }
        return list;
    }

    private static string? Local(string? name) => name is null ? null : name[(name.IndexOf(':') + 1)..];

    // ───────────── the whole ─────────────

    private string? Space()
    {
        var plot = _chart.Child("chart:plot-area")!;
        var plotStyle = Style(plot);
        var chartStyle = Style(_chart);
        var kind = Local(_chart["chart:class"]) ?? "bar";
        var series = SeriesOf(plot, kind);
        if (series.Count == 0) return null;
        // Office writes what belongs to the plot into the style of the chart, LibreOffice into that of the plot
        bool On(string attribute) => Is(plotStyle, attribute) || Is(chartStyle, attribute) || (plotStyle is null || Prop(plotStyle, attribute) is null) && series.Exists(s => Is(Style(s.Element), attribute));
        var how = new How(On("chart:vertical"), On("chart:stacked"), On("chart:percentage"));

        var axes = plot.ChildrenNamed("chart:axis").ToList();
        XElem? Axis(string dimension, bool second) => axes.Find(a => a["chart:dimension"] == dimension && (a["chart:name"]?.StartsWith("secondary", StringComparison.Ordinal) ?? false) == second) ?? (second ? axes.Where(a => a["chart:dimension"] == dimension).Skip(1).FirstOrDefault(a => a["chart:name"] is null) : null);
        var categories = axes.Select(a => a.Child("chart:categories")?["table:cell-range-address"]).FirstOrDefault(a => a is not null);
        var names = Data(categories);
        if (names is null && _table is { } t && t.Rows.Count > 1 && kind is not ("scatter" or "bubble") && series.Exists(s => s.Values?.Formula?.Contains(SheetName, StringComparison.Ordinal) == true) && Enumerable.Range(1, t.Rows.Count - 1).Any(r => t[r, 0] is string))
            names = Data(new OdfRange(OdfRange.Local, 1, 0, t.Rows.Count - 1, 0).ToString());

        var body = new StringBuilder();
        var single = kind is "circle" or "ring";
        var groups = kind == "stock" ? [.. series.GroupBy(s => (Class: s.Class == "bar" ? "bar" : "stock", s.Secondary))] : series.GroupBy(s => (s.Class, s.Secondary)).ToList();
        var secondary = !single && series.Exists(s => s.Secondary) && series.Exists(s => !s.Secondary);
        foreach (var g in groups)
        {
            var ids = g.Key.Secondary && secondary ? "<c:axId val=\"500000003\"/><c:axId val=\"500000004\"/>" : "<c:axId val=\"500000001\"/><c:axId val=\"500000002\"/>";
            var axisStyle = Style(Axis("y", g.Key.Secondary && secondary) ?? Axis("y", false));
            body.Append(Group(g.Key.Class, [.. g], how, names, ids, axisStyle, plotStyle ?? chartStyle));
        }
        if (!single)
        {
            var xy = kind is "scatter" or "bubble";
            var area = groups.All(g => g.Key.Class == "area");
            body.Append(AxisXml(Axis("x", false), xy ? "valAx" : "catAx", "500000001", "500000002", how.Bars ? "l" : "b", false, Axis("y", false), xy || area, kind is "radar" or "filled-radar"));
            body.Append(AxisXml(Axis("y", false), "valAx", "500000002", "500000001", how.Bars ? "b" : "l", false, Axis("x", false), xy || area, kind is "radar" or "filled-radar"));
            if (secondary)
            {
                body.Append(AxisXml(null, xy ? "valAx" : "catAx", "500000003", "500000004", how.Bars ? "l" : "b", true, null, xy, false));
                body.Append(AxisXml(Axis("y", true), "valAx", "500000004", "500000003", how.Bars ? "t" : "r", false, null, xy || area, false, true));
            }
        }
        XElem? title = _chart.Child("chart:title"), subtitle = _chart.Child("chart:subtitle");
        // Office has one title: the second one becomes further lines of it
        if (title is not null && subtitle is not null) title = Joined(title, subtitle);
        var head = Title(title ?? subtitle);
        var wall = Shape(Style(plot.Child("chart:wall")));
        var blanks = (Prop(plotStyle, "chart:treat-empty-cells") ?? Prop(chartStyle, "chart:treat-empty-cells")) switch { "use-zero" => "zero", "ignore" => "span", _ => "gap" };
        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<c:chartSpace xmlns:c=\"{Namespaces.C}\" xmlns:a=\"{Namespaces.A}\" xmlns:r=\"{Namespaces.R}\"><c:date1904 val=\"0\"/><c:roundedCorners val=\"0\"/>{StyleMark}"
            + $"<c:chart>{head}{Flag("autoTitleDeleted", head.Length == 0)}<c:plotArea>{(Place(plot, true) is { Length: > 0 } place ? place : "<c:layout/>")}{body}{(wall.Length == 0 ? "<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>" : wall)}</c:plotArea>{Legend()}<c:plotVisOnly val=\"{(Is(plotStyle, "chart:include-hidden-cells") ? 0 : 1)}\"/><c:dispBlanksAs val=\"{blanks}\"/></c:chart>"
            + $"{(Shape(chartStyle) is { Length: > 0 } look ? look : "<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>")}<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr>{Letters(chartStyle)}</a:pPr><a:endParaRPr lang=\"en-US\"/></a:p></c:txPr></c:chartSpace>";
    }

    private string Letters(OdfStyle? style) => _text.LettersOf(style) is { Count: > 0 } l ? _text.Letters("a:defRPr", l) : "<a:defRPr sz=\"1000\"/>";

    private static XElem Joined(XElem a, XElem b)
    {
        var all = XElem.Around(a.Name, [.. a.Children, .. b.ChildrenNamed("text:p")]);
        return new XElem { Name = a.Name, Attrs = a.Attrs, ChildList = [.. all.Children], Start = a.Start, End = b.End, ContentStart = a.ContentStart, ContentEnd = b.ContentEnd };
    }

    private string Legend()
    {
        if (_chart.Child("chart:legend") is not { } e) return "";
        var position = e["chart:legend-position"] switch { "start" => "l", "top" => "t", "bottom" => "b", "top-end" => "tr", _ => "r" };
        return $"<c:legend><c:legendPos val=\"{position}\"/>{Place(e, false)}{Flag("overlay", e.Bool("loext:overlay") == true)}{Shape(Style(e))}{Text(Style(e), false)}</c:legend>";
    }

    private readonly record struct How(bool Bars, bool Stacked, bool Percent);

    // ───────────── groups and series ─────────────

    private string Group(string kind, List<Series> all, How how, Column? names, string ids, OdfStyle? axis, OdfStyle? plot)
    {
        // the first area lies in front here, and behind in Office
        if (kind == "area" && !how.Percent && !how.Stacked) all = [.. all.AsEnumerable().Reverse().Select((s, i) => s with { Index = all[i].Index })];
        var grouping = how.Percent ? "percentStacked" : how.Stacked ? "stacked" : null;
        string Members(string element) => string.Concat(all.Select(s => One(s, element, names, plot)));
        switch (kind)
        {
            case "line":
                return $"<c:lineChart><c:grouping val=\"{grouping ?? "standard"}\"/><c:varyColors val=\"0\"/>{Members("line")}<c:marker val=\"1\"/>{ids}</c:lineChart>";
            case "area": return $"<c:areaChart><c:grouping val=\"{grouping ?? "standard"}\"/><c:varyColors val=\"0\"/>{Members("area")}{ids}</c:areaChart>";
            case "circle": return $"<c:pieChart><c:varyColors val=\"1\"/>{One(all[0], "pie", names, plot)}<c:firstSliceAng val=\"{Angle(plot)}\"/></c:pieChart>";
            case "ring": return $"<c:doughnutChart><c:varyColors val=\"1\"/>{string.Concat(all.AsEnumerable().Reverse().Select(s => One(s, "pie", names, plot)))}<c:firstSliceAng val=\"{Angle(plot)}\"/><c:holeSize val=\"{S(Math.Clamp(Math.Round((OdfUnits.Percent(Prop(plot, "chart:hole-size")) ?? OdfUnits.Percent(Prop(plot, "loext:hole-size")) ?? 0.5) * 100), 10, 90))}\"/></c:doughnutChart>";
            case "scatter": return $"<c:scatterChart><c:scatterStyle val=\"lineMarker\"/><c:varyColors val=\"0\"/>{Members("scatter")}{ids}</c:scatterChart>";
            case "bubble": return $"<c:bubbleChart><c:varyColors val=\"0\"/>{Members("bubble")}<c:bubbleScale val=\"100\"/>{ids}</c:bubbleChart>";
            case "radar" or "filled-radar": return $"<c:radarChart><c:radarStyle val=\"{(kind == "radar" ? "marker" : "filled")}\"/><c:varyColors val=\"0\"/>{Members("radar")}{ids}</c:radarChart>";
            case "stock":
            {
                // opening, lowest, highest, closing value here; Office wants the highest before the lowest
                var order = all.Count == 4 ? new[] { all[0], all[2], all[1], all[3] } : all.Count == 3 ? [all[1], all[0], all[2]] : [.. all];
                const string none = "<c:spPr><a:ln w=\"19050\"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val=\"none\"/></c:marker>";
                var line = Shape(Style(_chart.Child("chart:plot-area")!.Child("chart:stock-range-line")), false);
                string Bar(string element, string mark, string usual) => $"<c:{element}>{(Shape(Style(_chart.Child("chart:plot-area")!.Child(mark))) is { Length: > 0 } s ? s : $"<c:spPr><a:solidFill><a:srgbClr val=\"{usual}\"/></a:solidFill><a:ln w=\"9525\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill></a:ln></c:spPr>")}</c:{element}>";
                return $"<c:stockChart>{string.Concat(order.Select((s, i) => $"<c:ser><c:idx val=\"{s.Index}\"/><c:order val=\"{all[0].Index + i}\"/>{NameOf(s)}{none}{Categories(names)}<c:val>{Numbers(s.Values ?? new Column(null, []))}</c:val><c:smooth val=\"0\"/></c:ser>"))}"
                    + $"<c:hiLowLines>{line}</c:hiLowLines>{(all.Count == 4 ? $"<c:upDownBars><c:gapWidth val=\"150\"/>{Bar("upBars", "chart:stock-gain-marker", "FFFFFF")}{Bar("downBars", "chart:stock-loss-marker", "000000")}</c:upDownBars>" : "")}{ids}</c:stockChart>";
            }
            default:
            {
                // surfaces and bars with time have no counterpart that shows the same: columns do
                double gap = Number(axis, "chart:gap-width") ?? Number(plot, "chart:gap-width") ?? 100, overlap = grouping is null ? Number(axis, "chart:overlap") ?? Number(plot, "chart:overlap") ?? 0 : 100;
                return $"<c:barChart><c:barDir val=\"{(how.Bars ? "bar" : "col")}\"/><c:grouping val=\"{grouping ?? "clustered"}\"/><c:varyColors val=\"0\"/>{Members("bar")}<c:gapWidth val=\"{S(Math.Clamp(Math.Round(gap), 0, 500))}\"/><c:overlap val=\"{S(Math.Clamp(Math.Round(overlap), -100, 100))}\"/>{ids}</c:barChart>";
            }
        }
    }

    /// <summary>Where the first piece begins: against the clock from the right here, with it from the top in Office.</summary>
    private string Angle(OdfStyle? plot)
    {
        if (Number(plot, "chart:angle-offset") is not { } at) return "0";
        // Office counts from the top here too, but against the clock
        return S(Math.Round((((_paint.IsOffice ? 0 : 90) - at) % 360 + 360) % 360));
    }

    private static string NameOf(Series s) => s.Name is { } n ? $"<c:tx>{ChartBuilder.Texts(n.Formula, [string.Join(' ', n.Values.Select(v => Convert.ToString(v, CultureInfo.InvariantCulture)))])}</c:tx>" : "";

    private static string Categories(Column? names) => names is null ? "" : $"<c:cat>{TextsOrNumbers(names)}</c:cat>";

    private string One(Series s, string element, Column? names, OdfStyle? plot)
    {
        var style = Style(s.Element);
        var lines = element is "line" or "scatter" or "radar";
        var sb = new StringBuilder($"<c:ser><c:idx val=\"{s.Index}\"/><c:order val=\"{s.Index}\"/>").Append(NameOf(s));
        if (lines)
        {
            var g = new OdfGraphics(_styles, style);
            // a scatter chart may show only its points
            var on = element != "scatter" || Is(plot, "chart:lines", true) && Is(style, "chart:lines", true);
            var line = on ? Line(g) : "<a:ln w=\"19050\"><a:noFill/></a:ln>";
            sb.Append(line.Length == 0 ? "" : $"<c:spPr>{line}</c:spPr>").Append(Marker(style, plot, true));
        }
        else sb.Append(Shape(style));
        if (element is "bar" or "bubble") sb.Append("<c:invertIfNegative val=\"0\"/>");
        if (element == "pie" && Number(style, "chart:pie-offset") is > 0 and var away) sb.Append($"<c:explosion val=\"{S(Math.Min(Math.Round(away), 400))}\"/>");

        var count = s.Values?.Values.Count ?? 0;
        var labels = new StringBuilder();
        var index = 0;
        foreach (var p in s.Element.ChildrenNamed("chart:data-point"))
        {
            var repeat = Math.Clamp(p.Int("chart:repeated") ?? 1, 1, Math.Max(1, count - index));
            var own = Style(p);
            if (own is not null)
                for (var i = index; i < index + repeat && i < Math.Max(count, 1); i++)
                {
                    var look = lines ? Line(new OdfGraphics(_styles, own)) is { Length: > 0 } l ? $"<c:spPr>{l}</c:spPr>" : "" : Shape(own);
                    var explode = element == "pie" && Number(own, "chart:pie-offset") is > 0 and var far ? $"<c:explosion val=\"{S(Math.Min(Math.Round(far), 400))}\"/>" : "";
                    var marker = lines ? Marker(own, plot, false) : "";
                    if (look.Length + explode.Length + marker.Length > 0) sb.Append($"<c:dPt><c:idx val=\"{i}\"/>{(element is "bar" or "bubble" ? "<c:invertIfNegative val=\"0\"/>" : "")}{marker}<c:bubble3D val=\"0\"/>{explode}{look}</c:dPt>");
                    if (LabelOf(p, own, element, i) is { Length: > 0 } label) labels.Append(label);
                }
            index += repeat;
        }
        sb.Append(Labels(s.Element, style, plot, element, labels.ToString()));
        if (element is not ("pie" or "radar"))
        {
            foreach (var curve in s.Element.ChildrenNamed("chart:regression-curve").Take(20)) sb.Append(Trend(curve));
            if (s.Element.Child("chart:mean-value") is { } mean && names is not null) sb.Append($"<c:trendline><c:name>Ø</c:name>{Shape(Style(mean), false)}<c:trendlineType val=\"movingAvg\"/><c:period val=\"{Math.Max(2, count)}\"/><c:dispRSqr val=\"0\"/><c:dispEq val=\"0\"/></c:trendline>");
            foreach (var bars in s.Element.ChildrenNamed("chart:error-indicator").Take(2)) sb.Append(Errors(bars, element));
        }
        var values = s.Values ?? new Column(null, []);
        if (element is "scatter" or "bubble")
        {
            // the first series may name the x values for all
            var x = s.Domains.Count > 0 ? s.Domains[^1] : _shared;
            var y = values;
            if (element == "bubble")
            {
                y = s.Domains.Count > 0 ? s.Domains[0] ?? values : values;
                x = s.Domains.Count > 1 ? s.Domains[1] : _shared;
            }
            if (x is not null) _shared = x;
            if (x is not null) sb.Append($"<c:xVal>{TextsOrNumbers(x)}</c:xVal>");
            sb.Append($"<c:yVal>{Numbers(y)}</c:yVal>");
            if (element == "bubble") sb.Append($"<c:bubbleSize>{Numbers(values)}</c:bubbleSize><c:bubble3D val=\"0\"/>");
        }
        else sb.Append(Categories(names)).Append($"<c:val>{Numbers(values, Prop(style, "chart:link-data-style-to-source") == "false" ? Format(style?.DataStyle) : null)}</c:val>");
        if (element is "line" or "scatter") sb.Append(Flag("smooth", (Prop(plot, "chart:interpolation") ?? Prop(style, "chart:interpolation")) is "cubic-spline" or "b-spline"));
        return sb.Append("</c:ser>").ToString();
    }

    private Column? _shared;

    private string Marker(OdfStyle? style, OdfStyle? plot, bool always)
    {
        var type = Prop(style, "chart:symbol-type") ?? (always ? Prop(plot, "chart:symbol-type") : null);
        if (type is null) return always ? "<c:marker><c:symbol val=\"none\"/></c:marker>" : "";
        if (type == "none") return "<c:marker><c:symbol val=\"none\"/></c:marker>";
        var symbol = type != "named-symbol" ? null : Prop(style, "chart:symbol-name") switch
        {
            "square" => "square", "diamond" => "diamond", "circle" => "circle", "star" or "asterisk" => "star", "x" => "x", "plus" => "plus", "horizontal-bar" => "dash", { } n when n.StartsWith("arrow", StringComparison.Ordinal) || n is "bow-tie" or "hourglass" => "triangle", _ => "square",
        };
        var size = OdfUnits.Points(Prop(style, "chart:symbol-width")) is { } w ? $"<c:size val=\"{S(Math.Clamp(Math.Round(w), 2, 72))}\"/>" : "";
        var g = new OdfGraphics(_styles, style);
        // the marker has the fill, or the color of the line when there is none
        var fill = OdfUnits.Color(g.Said("draw:fill-color")) ?? OdfUnits.Color(g.Said("svg:stroke-color"));
        var look = fill is { } c ? $"<c:spPr>{_paint.Solid(c)}<a:ln w=\"9525\">{_paint.Solid(c)}</a:ln></c:spPr>" : "";
        return $"<c:marker>{(symbol is null ? "" : $"<c:symbol val=\"{symbol}\"/>")}{size}{look}</c:marker>";
    }

    // ───────────── labels ─────────────

    private string Shown(OdfStyle? style, string element, XElem? holder)
    {
        var number = Prop(style, "chart:data-label-number") ?? "none";
        var text = Is(style, "chart:data-label-text");
        var series = Is(style, "chart:data-label-series") || Is(style, "loext:data-label-series");
        var key = Is(style, "chart:data-label-symbol");
        var position = (Prop(style, "chart:label-position"), element) switch
        {
            ("outside", "bar" or "pie") => "outEnd", ("inside", "bar" or "pie") => "inEnd", ("near-origin", "bar") => "inBase", ("center", not "area") => "ctr", ("avoid-overlap", "pie") => "bestFit",
            ("top", "line" or "scatter" or "bubble") => "t", ("bottom", "line" or "scatter" or "bubble") => "b", ("left", "line" or "scatter" or "bubble") => "l", ("right", "line" or "scatter" or "bubble") => "r", _ => null,
        };
        var separator = (holder?.Child("chart:label-separator") ?? style?.Element.Path("style:chart-properties", "chart:label-separator")) is { } sep ? _document.Content.PlainText(sep) : null;
        var format = Format(number is "percentage" ? Prop(style, "style:percentage-data-style-name") ?? style?.Element["style:percentage-data-style-name"] ?? style?.DataStyle : style?.DataStyle);
        return (format is null || format == "General" ? "" : $"<c:numFmt formatCode=\"{XmlText.Attr(format)}\" sourceLinked=\"0\"/>") + "@" + (position is null ? "" : $"<c:dLblPos val=\"{position}\"/>") + Flag("showLegendKey", key) + Flag("showVal", number is "value" or "value-and-percentage") + Flag("showCatName", text) + Flag("showSerName", series)
            + Flag("showPercent", number is "percentage" or "value-and-percentage") + Flag("showBubbleSize", false) + (separator is null ? "" : $"<c:separator>{XmlText.Content(separator.Length == 0 ? " " : separator)}</c:separator>");
    }

    private bool HasLabels(OdfStyle? style) => Prop(style, "chart:data-label-number") is not (null or "none") || Is(style, "chart:data-label-text") || Is(style, "chart:data-label-series") || Is(style, "loext:data-label-series");

    private bool SaysLabels(OdfStyle? style) => Prop(style, "chart:data-label-number") is not null || Prop(style, "chart:data-label-text") is not null;

    private string Labels(XElem series, OdfStyle? style, OdfStyle? plot, string element, string points)
    {
        // Office has the settings of the labels at the label, LibreOffice at the series
        var label = series.Child("chart:data-label");
        var look = Style(label);
        var from = HasLabels(look) ? look : HasLabels(style) ? style : SaysLabels(style) ? null : HasLabels(plot) ? plot : null;
        if (from is null && points.Length == 0) return "";
        if (from is null) return $"<c:dLbls>{points}{Flag("showLegendKey", false)}{Flag("showVal", false)}{Flag("showCatName", false)}{Flag("showSerName", false)}{Flag("showPercent", false)}{Flag("showBubbleSize", false)}</c:dLbls>";
        var shown = Shown(from, element, label).Split('@', 2);
        var letters = look is not null && _text.LettersOf(look).Count > 0 ? look : _text.LettersOf(style).Count > 0 ? style : from;
        return $"<c:dLbls>{points}{shown[0]}{(look is null ? "" : Shape(look))}{Text(letters)}{shown[1]}{(element == "pie" ? "<c:showLeaderLines val=\"1\"/>" : "")}</c:dLbls>";
    }

    /// <summary>The label of one point when it differs from the others.</summary>
    private string LabelOf(XElem point, OdfStyle? own, string element, int index)
    {
        var label = point.Child("chart:data-label");
        var from = Style(label) is { } l && SaysLabels(l) ? l : SaysLabels(own) ? own : null;
        if (from is null) return "";
        if (!HasLabels(from)) return $"<c:dLbl><c:idx val=\"{index}\"/><c:delete val=\"1\"/></c:dLbl>";
        var words = label is not null && label.ChildrenNamed("text:p").Any() ? _text.Write(label, new OdfShapeText.Setting { Size = static _ => 10 }) : null;
        var shown = Shown(from, element, label).Split('@', 2);
        return $"<c:dLbl><c:idx val=\"{index}\"/>{(words is null ? "" : $"<c:tx><c:rich><a:bodyPr/><a:lstStyle/>{words}</c:rich></c:tx>")}{shown[0]}{(label is null ? "" : Shape(Style(label)))}{Text(_text.LettersOf(from).Count > 0 ? from : null)}{shown[1]}</c:dLbl>";
    }

    // ───────────── trend and error ─────────────

    private string Trend(XElem e)
    {
        var style = Style(e);
        var type = Prop(style, "chart:regression-type") switch { "logarithmic" => "log", "exponential" => "exp", "power" => "power", "polynomial" => "poly", "moving-average" => "movingAvg", _ => "linear" };
        if (Prop(style, "chart:regression-type") == "none") return "";
        var more = type == "poly" ? $"<c:order val=\"{S(Math.Clamp(Number(style, "chart:regression-max-degree") ?? Number(style, "loext:regression-max-degree") ?? 2, 2, 6))}\"/>" : type == "movingAvg" ? $"<c:period val=\"{S(Math.Clamp(Number(style, "chart:regression-period") ?? Number(style, "loext:regression-period") ?? 2, 2, 255))}\"/>" : "";
        double? Extra(string name) => Number(style, "chart:regression-" + name) ?? Number(style, "loext:regression-" + name);
        if (Extra("extrapolate-forward") is > 0 and var ahead) more += $"<c:forward val=\"{S(ahead)}\"/>";
        if (Extra("extrapolate-backward") is > 0 and var back) more += $"<c:backward val=\"{S(back)}\"/>";
        if ((Prop(style, "chart:regression-force-intercept") ?? Prop(style, "loext:regression-force-intercept")) == "true") more += $"<c:intercept val=\"{S(Extra("intercept-value") ?? 0)}\"/>";
        var equation = e.Child("chart:equation");
        var shown = equation?.Bool("chart:display-equation") ?? Is(style, "chart:display-equation");
        var square = equation?.Bool("chart:display-r-square") ?? Is(style, "chart:display-r-square");
        var label = shown || square ? $"<c:trendlineLbl>{Shape(Style(equation))}{Text(Style(equation))}</c:trendlineLbl>" : "";
        var name = Prop(style, "chart:regression-name") ?? Prop(style, "loext:regression-name") ?? "";
        return $"<c:trendline>{(name.Length == 0 ? "" : $"<c:name>{XmlText.Content(name)}</c:name>")}{Shape(style, false)}<c:trendlineType val=\"{type}\"/>{more}{Flag("dispRSqr", square)}{Flag("dispEq", shown)}{label}</c:trendline>";
    }

    private string Errors(XElem e, string element)
    {
        var style = Style(e);
        var category = Prop(style, "chart:error-category") ?? "none";
        bool up = Is(style, "chart:error-upper-indicator"), down = Is(style, "chart:error-lower-indicator");
        if (category == "none" || (!up && !down)) return "";
        var sideways = e["chart:dimension"] == "x";
        var sides = up && down ? "both" : up ? "plus" : "minus";
        var (kind, value) = category switch
        {
            "percentage" => ("percentage", Number(style, "chart:error-percentage") ?? 0), "error-margin" => ("percentage", Number(style, "chart:error-margin") ?? 0), "constant" => ("fixedVal", Number(style, "chart:error-upper-limit") ?? Number(style, "chart:error-lower-limit") ?? 0),
            "standard-deviation" => ("stdDev", 1), "standard-error" => ("stdErr", 0), "cell-range" => ("cust", 0), _ => ("stdErr", 0.0),
        };
        var own = "";
        if (kind == "cust" || (category == "constant" && up && down && Number(style, "chart:error-upper-limit") != Number(style, "chart:error-lower-limit")))
        {
            string Side(string name, string range, string limit) => Data(Prop(style, range)) is { } d ? $"<c:{name}>{Numbers(d)}</c:{name}>" : $"<c:{name}><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>{S(Number(style, limit) ?? 0)}</c:v></c:pt></c:numLit></c:{name}>";
            kind = "cust";
            own = Side("plus", "chart:error-upper-range", "chart:error-upper-limit") + Side("minus", "chart:error-lower-range", "chart:error-lower-limit");
        }
        return $"<c:errBars>{(element is "scatter" or "bubble" ? $"<c:errDir val=\"{(sideways ? "x" : "y")}\"/>" : "")}<c:errBarType val=\"{sides}\"/><c:errValType val=\"{kind}\"/><c:noEndCap val=\"0\"/>{own}{(kind is "cust" or "stdErr" ? "" : $"<c:val val=\"{S(value)}\"/>")}{Shape(style, false)}</c:errBars>";
    }

    // ───────────── axes ─────────────

    /// <param name="cross">The other axis: it says where this one stands on it.</param>
    private string AxisXml(XElem? e, string element, string id, string other, string position, bool hidden, XElem? cross, bool onTicks, bool radar, bool atEnd = false)
    {
        var style = Style(e);
        var value = element == "valAx";
        var visible = !hidden && e is not null && Is(style, "chart:visible", true);
        var labels = Is(style, "chart:display-label", true);
        var sb = new StringBuilder($"<c:{element}><c:axId val=\"{id}\"/><c:scaling>");
        if (value && Is(style, "chart:logarithmic")) sb.Append("<c:logBase val=\"10\"/>");
        sb.Append($"<c:orientation val=\"{(Is(style, "chart:reverse-direction") ? "maxMin" : "minMax")}\"/>");
        if (value && Number(style, "chart:maximum") is { } max) sb.Append($"<c:max val=\"{S(max)}\"/>");
        if (value && Number(style, "chart:minimum") is { } min) sb.Append($"<c:min val=\"{S(min)}\"/>");
        sb.Append("</c:scaling>").Append(Flag("delete", hidden || (!visible && !labels))).Append($"<c:axPos val=\"{position}\"/>");
        foreach (var grid in e?.ChildrenNamed("chart:grid") ?? [])
        {
            // the major one comes first
            if ((grid["chart:class"] ?? "major") != "major") continue;
            sb.Append($"<c:majorGridlines>{Shape(Style(grid), false)}</c:majorGridlines>");
            break;
        }
        if (e?.ChildrenNamed("chart:grid").FirstOrDefault(g => g["chart:class"] == "minor") is { } minor) sb.Append($"<c:minorGridlines>{Shape(Style(minor), false)}</c:minorGridlines>");
        sb.Append(Title(e?.Child("chart:title")));
        var linked = Is(style, "chart:link-data-style-to-source", style?.DataStyle is null);
        sb.Append($"<c:numFmt formatCode=\"{XmlText.Attr(Format(style?.DataStyle) ?? "General")}\" sourceLinked=\"{(linked ? 1 : 0)}\"/>");
        string Ticks(string which) => (Is(style, $"chart:tick-marks-{which}-inner"), Is(style, $"chart:tick-marks-{which}-outer", which == "major")) switch { (true, true) => "cross", (true, false) => "in", (false, true) => "out", _ => "none" };
        sb.Append($"<c:majorTickMark val=\"{Ticks("major")}\"/><c:minorTickMark val=\"{Ticks("minor")}\"/><c:tickLblPos val=\"{(!labels ? "none" : Prop(style, "chart:axis-label-position") switch { "outside-start" => "low", "outside-end" => "high", "near-axis-other-side" => "high", _ => "nextTo" })}\"/>");
        sb.Append(visible || e is null ? Shape(style, false) : "<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>").Append(Text(style));
        sb.Append($"<c:crossAx val=\"{other}\"/>");
        // where it stands is said by the axis itself here: at the start, at the end or at a value of the other one
        var at = Prop(style, "chart:axis-position");
        sb.Append(atEnd || at == "end" ? "<c:crosses val=\"max\"/>" : at == "start" && cross is not null && (Number(Style(cross), "chart:minimum") ?? 0) != 0 ? "<c:crosses val=\"min\"/>" : OdfUnits.Number(at) is { } v && v != 0 ? $"<c:crossesAt val=\"{S(v)}\"/>" : "<c:crosses val=\"autoZero\"/>");
        if (value)
        {
            sb.Append($"<c:crossBetween val=\"{(onTicks && !radar ? "midCat" : "between")}\"/>");
            if (Number(style, "chart:interval-major") is > 0 and var major)
            {
                sb.Append($"<c:majorUnit val=\"{S(major)}\"/>");
                if (Number(style, "chart:interval-minor-divisor") is > 1 and var parts) sb.Append($"<c:minorUnit val=\"{S(major / parts)}\"/>");
            }
        }
        else sb.Append($"<c:auto val=\"{(Prop(style, "chart:axis-type") == "text" ? 0 : 1)}\"/><c:lblAlgn val=\"ctr\"/><c:lblOffset val=\"100\"/><c:noMultiLvlLbl val=\"0\"/>");
        return sb.Append($"</c:{element}>").ToString();
    }
}
