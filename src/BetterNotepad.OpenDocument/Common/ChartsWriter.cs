using System.Globalization;
using System.Text;
using BetterNotepad.Office;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>Writes a chart part of Office as an embedded chart document. Everything Office leaves to its programs (colors, sizes) is written out.</summary>
public sealed class OdfChartWriter
{
    private readonly OdfPackageWriter _to;
    private readonly ChartModel _model;
    private readonly Theme _theme;
    private readonly OdfAutoStyles _auto = new("ch");
    private readonly OdfInk _ink;
    private readonly OdfShapeTextWriter _text;
    private readonly RunValues _letters;
    private readonly bool _ranges, _onPaper;

    /// <summary>The thinnest line of the theme: what Office draws where nothing is said.</summary>
    private readonly double _thin;
    private readonly List<List<object?>> _columns = [];
    private readonly double _width, _height;
    private readonly string _part;
    private readonly int _count;

    private OdfChartWriter(OdfPackageWriter to, XElem root, Theme theme, double width, double height, string part, bool ranges, bool onPaper)
    {
        (_to, _theme, _width, _height, _part, _ranges, _onPaper) = (to, theme, width, height, part, ranges, onPaper);
        _thin = theme.FormatScheme?.Child("a:lnStyleLst")?.Child("a:ln")?.Int("w") is > 0 and var w ? w / 12700.0 : 0.75;
        _model = ChartReader.Read(root);
        // fills made of pictures have no place inside of a chart
        _ink = new OdfInk(to, static (_, _) => null);
        _text = new OdfShapeTextWriter(_auto, _ink);
        _letters = Letters(_model.TextLook).Over(new RunValues { Size = 10 });
        _count = _model.AllSeries.Count();
    }

    /// <summary>
    /// Adds the document of the chart and gives the address for draw:object ("./Object 1").
    /// </summary>
    /// <param name="root">c:chartSpace.</param>
    /// <param name="width">The size of its frame in points.</param>
    /// <param name="part">The chart part.</param>
    /// <param name="ranges">The data stand in the sheets of the same file (spreadsheets): the chart names their cells. Else it carries a table of its own.</param>
    /// <param name="onPaper">A chart that says nothing about its ground is white with a thin line around (documents, sheets); on slides it has neither.</param>
    /// <returns>Null for a chart without data or of a kind OpenDocument does not know.</returns>
    public static string? Write(OdfPackageWriter to, XElem root, Theme theme, double width, double height, string part, bool ranges = false, bool onPaper = false)
    {
        if (root.Name != "c:chartSpace") return null;
        var w = new OdfChartWriter(to, root, theme, width, height, part, ranges, onPaper);
        if (w._model.Groups.Count == 0 || w._count == 0) return null;
        var body = w.Chart();
        var folder = to.NewObject(OdfPackageWriter.ChartType);
        to.AddXml("content", $"<office:automatic-styles>{w._auto.Xml}</office:automatic-styles><office:body><office:chart>{body}</office:chart></office:body>", folder);
        to.AddXml("styles", $"<office:styles>{w._ink.Named}</office:styles>", folder);
        return "./" + folder.TrimEnd('/');
    }

    // ───────────── looks ─────────────

    private static string S(double v) => v.ToString("R", CultureInfo.InvariantCulture);

    private static RunValues Letters(XElem? txPr) => RunValues.Read(txPr?.Child("a:p")?.Path("a:pPr", "a:defRPr"));

    private RunLook Look(RunValues own) => new TextStyles(_theme, TextStyles.Merge([TextStyles.Everywhere(own.Over(_letters))])).Of(RunProps.Empty, 0);

    /// <summary>style:text-properties for a part with letters of its own.</summary>
    private string LettersOf(XElem? txPr, RunValues? usual = null) => _text.Letters(Look(usual is null ? Letters(txPr) : Letters(txPr).Over(usual)), null);

    private string FillOf(XElem? shape, Fill usual)
    {
        XElem? source = null;
        var fill = usual;
        foreach (var c in shape?.Children ?? [])
            if (ShapeLook.ReadFill(c, _theme) is { } f) (fill, source) = (f, c);
        return _ink.Fill(fill, source, _part, _width, _height).Attributes;
    }

    private string LineOf(XElem? shape, LineLook usual) => _ink.Line(shape?.Child("a:ln") is { } ln ? ShapeLook.ReadLine(ln, _theme, null, usual) : usual, null).Attributes;

    private static string Graphic(string attributes) => attributes.Length == 0 ? "" : $"<style:graphic-properties{attributes}/>";

    private string Style(string chart, string graphic, string letters = "", string attributes = "") =>
        _auto.Style("chart", "", (chart.Length == 0 ? "" : chart.StartsWith('<') ? chart : $"<style:chart-properties{chart}/>") + Graphic(graphic) + letters, attributes);

    private string? DataStyle(string? code) => string.IsNullOrEmpty(code) || code == "General" ? null : _auto.Add("N", code, n => OdfNumbers.ToXml(code, n));

    private LineLook AutoLine => new(new SolidFill(_model.Unstyled ? _theme.Color("tx1") ?? Rgba.Black : ChartColors.Lines(_theme)), 0.75);

    private Rgba Auto(int index, int count) => ChartColors.Series(_theme, _model.Style, index, count);

    // ───────────── the data ─────────────

    /// <summary>The address of values: cells of a sheet, or a new column of the chart's own table.</summary>
    private string Address(string? formula, IReadOnlyList<object?> values, string? name, out string? label)
    {
        label = null;
        if (_ranges && Cells(formula) is { } there) return there;
        _columns.Add([name, .. values]);
        var column = _columns.Count - 1;
        label = new OdfRange(OdfRange.Local, 0, column, 0, column).ToString();
        return new OdfRange(OdfRange.Local, 1, column, Math.Max(1, values.Count), column).ToString();
    }

    private static string? Cells(string? formula)
    {
        if (formula is null) return null;
        var parts = formula.Trim('(', ')').Split(',');
        var list = parts.Select(ChartWorkbook.Parse).ToList();
        return list.Exists(p => p is null) ? null : string.Join(' ', list.Select(p => new OdfRange(p!.Value.Sheet, p.Value.Row1, p.Value.Column1, p.Value.Row2, p.Value.Column2)));
    }

    private static List<object?> Values(ChartData d) => d.IsNumeric ? [.. d.Numbers.Select(n => (object?)n)] : [.. d.Texts];

    /// <summary>The categories with their outer levels in front.</summary>
    private static List<object?> Categories(ChartData d)
    {
        if (d.IsNumeric)
        {
            // dates are shown as their cells show them
            var date = d.Format is { } f && f.Any(c => c is 'y' or 'Y' or 'd' or 'D' || c is 'm' or 'M');
            return [.. d.Numbers.Select(n => n is not { } v ? null : date && v is > 0 and < 2958466 ? (object?)new DateTime(1899, 12, 30).AddDays(v).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) : v)];
        }
        var texts = d.Texts.Select(t => (object?)t).ToList();
        foreach (var level in d.OuterLevels)
        {
            var now = "";
            for (var i = 0; i < texts.Count; i++)
            {
                if (level.TryGetValue(i, out var t)) now = t;
                if (now.Length > 0) texts[i] = $"{now} {texts[i]}";
            }
        }
        return texts;
    }

    private string Table()
    {
        var rows = _columns.Max(c => c.Count);
        var sb = new StringBuilder($"<table:table table:name=\"{OdfRange.Local}\"><table:table-header-columns><table:table-column/></table:table-header-columns><table:table-columns><table:table-column table:number-columns-repeated=\"{Math.Max(1, _columns.Count - 1)}\"/></table:table-columns>");
        for (var r = 0; r < Math.Max(rows, 2); r++)
        {
            sb.Append(r == 0 ? "<table:table-header-rows>" : r == 1 ? "</table:table-header-rows><table:table-rows>" : "").Append("<table:table-row>");
            foreach (var c in _columns)
                sb.Append((r < c.Count ? c[r] : null) switch
                {
                    double v when double.IsFinite(v) => $"<table:table-cell office:value-type=\"float\" office:value=\"{S(v)}\"><text:p>{S(v)}</text:p></table:table-cell>",
                    string { Length: > 0 } s => $"<table:table-cell office:value-type=\"string\"><text:p>{XmlText.Content(s)}</text:p></table:table-cell>",
                    _ => "<table:table-cell><text:p/></table:table-cell>",
                });
            sb.Append("</table:table-row>");
        }
        return sb.Append("</table:table-rows></table:table>").ToString();
    }

    // ───────────── the chart ─────────────

    private static string Kind(ChartKind kind) => kind switch
    {
        ChartKind.Line => "line", ChartKind.Area => "area", ChartKind.Pie => "circle", ChartKind.Doughnut => "ring", ChartKind.Scatter => "scatter", ChartKind.Bubble => "bubble", ChartKind.Radar => "radar", ChartKind.Stock => "stock", ChartKind.Surface => "surface", _ => "bar",
    };

    private string Chart()
    {
        var first = _model.Groups[0];
        var kind = first.Kind == ChartKind.Radar && first.Style == "filled" ? "filled-radar" : Kind(first.Kind);
        var stock = first.Kind == ChartKind.Stock || _model.Groups.Any(g => g.Kind == ChartKind.Stock);
        if (stock) kind = "stock";
        var white = _model.Shape is null && !_onPaper ? Fill.None : (Fill)new SolidFill(_theme.Color("bg1") ?? Rgba.White);
        var frame = _onPaper ? new LineLook(new SolidFill(ChartColors.Lines(_theme)), _thin) : LineLook.None;
        var sb = new StringBuilder($"<chart:chart chart:class=\"chart:{kind}\" svg:width=\"{OdfUnits.EmuToCm(_width * 12700)}\" svg:height=\"{OdfUnits.EmuToCm(_height * 12700)}\" chart:style-name=\"{Style("", FillOf(_model.Shape, white) + LineOf(_model.Shape, frame), _text.Letters(Look(RunValues.Nothing), null))}\">");
        // what a title without a look of its own has in Office: 1.8 times the text and bold; words typed without any formatting around them are not bold
        sb.Append(Title(_model.Title, new RunValues { Size = (_letters.Size ?? 10) * 1.8, Bold = _model.Title?.Rich is not { } rich || rich.Descendant("a:defRPr") is not null }, AutomaticTitle()));
        if (_model.Legend is { } legend)
        {
            var position = legend.Position switch { "l" => "start", "t" => "top", "b" => "bottom", "tr" => "top-end", _ => "end" };
            sb.Append($"<chart:legend chart:legend-position=\"{position}\"{Place(legend.Place, false)} style:legend-expansion=\"{(position is "top" or "bottom" ? "wide" : "high")}\"{(legend.Overlay ? " loext:overlay=\"true\"" : "")} chart:style-name=\"{Style("", FillOf(legend.Shape, Fill.None) + LineOf(legend.Shape, LineLook.None), LettersOf(legend.TextLook))}\"/>");
        }

        // names of points stand in the first column
        var names = _model.AllSeries.Select(s => s.Series.Categories).FirstOrDefault(c => c is { Count: > 0 });
        var xy = first.Kind is ChartKind.Scatter or ChartKind.Bubble;
        string? categories = null;
        if (!xy)
        {
            var points = _model.AllSeries.Max(s => s.Series.Values.Count);
            categories = Address(names?.Formula, names is null ? [.. Enumerable.Range(1, points).Select(i => (object?)i.ToString(CultureInfo.InvariantCulture))] : Categories(names), null, out _);
        }
        var series = new StringBuilder();
        var bars = _model.Groups.FirstOrDefault(g => g.Kind is ChartKind.Column or ChartKind.Bar);
        // the second pair of axes is the one the later group names
        var firstAxes = _model.Groups[0].AxisIds.ToHashSet();
        foreach (var g in _model.Groups)
        {
            var second = g.AxisIds.Count > 0 && !g.AxisIds.Any(firstAxes.Contains);
            foreach (var s in Ordered(g)) series.Append(Series(g, s, second));
        }
        var grouping = _model.Groups.Select(g => g.Grouping).FirstOrDefault(g => g != ChartGrouping.Clustered);
        var smooth = _model.AllSeries.Any(s => s.Series.Smooth && s.Group.Kind is ChartKind.Line or ChartKind.Scatter);
        var plot = $" chart:vertical=\"{(bars?.Kind == ChartKind.Bar ? "true" : "false")}\" chart:three-dimensional=\"false\"{(grouping == ChartGrouping.Stacked ? " chart:stacked=\"true\"" : grouping == ChartGrouping.PercentStacked ? " chart:percentage=\"true\"" : "")}{(smooth ? " chart:interpolation=\"cubic-spline\"" : "")}"
            + $" chart:treat-empty-cells=\"{_model.BlanksAs switch { "span" => "ignore", "gap" => "leave-gap", _ => "use-zero" }}\"{(first.Kind is ChartKind.Pie or ChartKind.Doughnut ? $" chart:angle-offset=\"{S(((90 - first.FirstAngle) % 360 + 360) % 360)}\"" : "")}{(first.Kind == ChartKind.Doughnut ? $" loext:hole-size=\"{S(first.HoleSize)}%\"" : "")}"
            + (stock ? $" chart:japanese-candle-stick=\"{(first.UpDownBars is not null ? "true" : "false")}\"" : "") + " chart:auto-position=\"" + (_model.PlotPlace is { X: not null, Width: not null } ? "false" : "true") + "\"";
        sb.Append($"<chart:plot-area chart:data-source-has-labels=\"both\"{Place(_model.PlotPlace, true)} chart:style-name=\"{Style(plot, "")}\">").Append(Axes(categories, bars)).Append(series);
        if (stock)
        {
            static XElem? Bar(ChartGroup g, string name) => g.UpDownBars?.Path(name, "c:spPr");
            var line = new LineLook(new SolidFill(Rgba.Black), 0.75);
            sb.Append($"<chart:stock-gain-marker chart:style-name=\"{Style("", FillOf(Bar(first, "c:upBars"), new SolidFill(Rgba.White)) + LineOf(Bar(first, "c:upBars"), line))}\"/><chart:stock-loss-marker chart:style-name=\"{Style("", FillOf(Bar(first, "c:downBars"), new SolidFill(Rgba.Black)) + LineOf(Bar(first, "c:downBars"), line))}\"/>"
                + $"<chart:stock-range-line chart:style-name=\"{Style("", LineOf(first.HighLowLines?.Child("c:spPr"), line))}\"/>");
        }
        sb.Append($"<chart:wall chart:style-name=\"{Style("", FillOf(_model.PlotShape, Fill.None) + LineOf(_model.PlotShape, LineLook.None))}\"/></chart:plot-area>");
        if (_columns.Count > 0) sb.Append(Table());
        return sb.Append("</chart:chart>").ToString();
    }

    /// <summary>Opening, lowest, highest, closing is the order here, and the first area lies in front.</summary>
    private static IEnumerable<ChartSeries> Ordered(ChartGroup g) => g is { Kind: ChartKind.Area, Grouping: ChartGrouping.Clustered } ? g.Series.Reverse() : g.Kind != ChartKind.Stock ? g.Series : g.Series.Count == 4 ? [g.Series[0], g.Series[2], g.Series[1], g.Series[3]] : g.Series.Count == 3 ? [g.Series[1], g.Series[0], g.Series[2]] : g.Series;

    private string? AutomaticTitle() => _model.Title is not null || _model.AutoTitleDeleted ? _model.Title is null ? null : _count == 1 ? _model.AllSeries.First().Series.Name : null : _count == 1 ? _model.AllSeries.First().Series.Name : null;

    private string Title(ChartText? title, RunValues usual, string? automatic, bool upright = true)
    {
        var words = title?.Plain ?? automatic;
        if (string.IsNullOrWhiteSpace(words)) return "";
        var paragraph = title?.Rich?.Child("a:p");
        var own = RunValues.Read(paragraph?.Child("a:r")?.Child("a:rPr")).Over(RunValues.Read(paragraph?.Path("a:pPr", "a:defRPr")).Over(Letters(title?.TextLook).Over(usual)));
        var turn = (title?.Rich?.Child("a:bodyPr") ?? title?.TextLook?.Child("a:bodyPr"))?.Double("rot") is { } r ? -r / 60000 : upright ? 0 : 90;
        var style = Style($" chart:auto-position=\"{(title?.Place is null ? "true" : "false")}\" style:rotation-angle=\"{S((turn % 360 + 360) % 360)}\"", FillOf(title?.Shape, Fill.None) + LineOf(title?.Shape, LineLook.None), _text.Letters(Look(own), null));
        return $"<chart:title{Place(title?.Place, false)} chart:style-name=\"{style}\">{string.Concat(words.Split('\n').Select(l => $"<text:p>{XmlText.Content(l)}</text:p>"))}</chart:title>";
    }

    private string Place(ChartPlace? p, bool size)
    {
        if (p is not { X: { } x, Y: { } y }) return "";
        static string Cm(double points) => OdfUnits.EmuToCm(points * 12700);
        var at = $" svg:x=\"{Cm(x * _width)}\" svg:y=\"{Cm(y * _height)}\"";
        return !size ? at : p is { Width: { } w, Height: { } h } ? at + $" svg:width=\"{Cm(w * _width)}\" svg:height=\"{Cm(h * _height)}\"" : "";
    }

    // ───────────── axes ─────────────

    private string Axes(string? categories, ChartGroup? bars)
    {
        var list = categories is null ? "" : $"<chart:categories table:cell-range-address=\"{XmlText.Attr(categories)}\"/>";
        if (_model.Axes.Count == 0) return $"<chart:axis chart:dimension=\"x\" chart:name=\"primary-x\">{list}</chart:axis><chart:axis chart:dimension=\"y\" chart:name=\"primary-y\"/>";
        var sb = new StringBuilder();
        for (var pair = 0; pair < 2; pair++)
        {
            var ids = pair == 0 ? _model.Groups[0].AxisIds : _model.Groups.FirstOrDefault(g => !g.AxisIds.Any(_model.Groups[0].AxisIds.Contains))?.AxisIds;
            if (ids is null) break;
            var both = _model.Axes.Where(a => ids.Contains(a.Id) && a.Kind != ChartAxisKind.Series).ToList();
            var y = both.FindLast(a => a.Kind == ChartAxisKind.Value);
            var x = both.Find(a => a != y);
            var name = pair == 0 ? "primary" : "secondary";
            // of the second pair the hidden one is not named
            if (x is not null && (pair == 0 || !x.Deleted)) sb.Append(Axis(x, y, "x", name, pair == 0 ? list : "", bars));
            if (y is not null) sb.Append(Axis(y, x, "y", name, "", bars));
        }
        return sb.ToString();
    }

    private string Axis(ChartAxis a, ChartAxis? other, string dimension, string pair, string inside, ChartGroup? bars)
    {
        static string B(bool v) => v ? "true" : "false";
        var sb = new StringBuilder($" chart:visible=\"{B(!a.Deleted)}\" chart:display-label=\"{B(!a.Deleted && a.LabelPosition != "none")}\" chart:logarithmic=\"{B(a.LogBase is not null)}\" chart:reverse-direction=\"{B(a.Reversed)}\"");
        foreach (var (ticks, which) in new[] { (a.MajorTicks, "major"), (a.MinorTicks, "minor") }) sb.Append($" chart:tick-marks-{which}-inner=\"{B(ticks is "in" or "cross")}\" chart:tick-marks-{which}-outer=\"{B(ticks is "out" or "cross")}\"");
        if (a.Min is { } min) sb.Append($" chart:minimum=\"{S(min)}\"");
        if (a.Max is { } max) sb.Append($" chart:maximum=\"{S(max)}\"");
        if (a.Kind == ChartAxisKind.Value && a.Major is { } major) sb.Append($" chart:interval-major=\"{S(major)}\"").Append(a.Minor is { } minor && minor < major ? $" chart:interval-minor-divisor=\"{S(Math.Round(major / minor))}\"" : "");
        sb.Append($" chart:axis-label-position=\"{a.LabelPosition switch { "low" => "outside-start", "high" => "outside-end", _ => "near-axis" }}\"");
        // the place on the other axis stands with that one in Office
        sb.Append($" chart:axis-position=\"{(a.CrossesAt is { } at ? S(at) : a.Crosses switch { "max" => "end", "min" => "start", _ => pair == "secondary" && dimension == "y" ? "end" : other is { Kind: ChartAxisKind.Value } ? "0" : "start" })}\"");
        if (dimension == "y" && bars is not null) sb.Append($" chart:gap-width=\"{S(bars.GapWidth)}\" chart:overlap=\"{S(bars.Overlap)}\"");
        sb.Append($" chart:link-data-style-to-source=\"{B(a.FormatFromSource)}\"");
        if (a.TextLook?.Child("a:bodyPr")?.Double("rot") is { } r && Math.Abs(r) < 5400001) sb.Append($" style:rotation-angle=\"{S((-r / 60000 % 360 + 360) % 360)}\"");
        var format = DataStyle(a.Format ?? _model.AllSeries.Select(s => s.Series.Values.Format).FirstOrDefault(f => f is not null));
        var line = LineOf(a.Shape, AutoLine);
        var style = Style(sb.ToString(), line, LettersOf(a.TextLook), format is null || a.Kind != ChartAxisKind.Value ? "" : $" style:data-style-name=\"{format}\"");
        string Grid(XElem? grid, string which) => grid is null ? "" : $"<chart:grid chart:class=\"{which}\" chart:style-name=\"{Style("", LineOf(grid.Child("c:spPr"), AutoLine))}\"/>";
        var upright = a.Position is "b" or "t";
        return $"<chart:axis chart:dimension=\"{dimension}\" chart:name=\"{pair}-{dimension}\" chart:style-name=\"{style}\">{Title(a.Title, new RunValues { Size = _letters.Size ?? 10, Bold = a.Title?.Rich is not { } said || said.Descendant("a:defRPr") is not null }, null, upright)}{inside}{Grid(a.MajorGrid, "major")}{Grid(a.MinorGrid, "minor")}</chart:axis>";
    }

    // ───────────── series ─────────────

    private string Series(ChartGroup g, ChartSeries s, bool second)
    {
        var pie = g.Kind is ChartKind.Pie or ChartKind.Doughnut;
        var lines = g.Kind is ChartKind.Line or ChartKind.Scatter or ChartKind.Stock || (g.Kind == ChartKind.Radar && g.Style != "filled");
        var labels = s.Labels ?? g.Labels;
        var index = pie ? 0 : s.Index;
        var domains = new List<string>();
        if (g.Kind is ChartKind.Scatter or ChartKind.Bubble)
        {
            var x = s.Categories is { Count: > 0 } c ? c.IsNumeric ? Values(c) : [.. Enumerable.Range(1, c.Count).Select(i => (object?)(double)i)] : [.. Enumerable.Range(1, s.Values.Count).Select(i => (object?)(double)i)];
            var from = Address(s.Categories is { IsNumeric: true } ? s.Categories.Formula : null, x, null, out _);
            // the first domain of bubbles are their heights
            if (g.Kind == ChartKind.Bubble) domains.Add(Address(s.Values.Formula, Values(s.Values), null, out _));
            domains.Add(from);
        }
        var data = g.Kind == ChartKind.Bubble ? s.BubbleSizes ?? new ChartData { IsNumeric = true, Numbers = [.. s.Values.Numbers.Select(_ => (double?)1)] } : s.Values;
        var values = Address(data.Formula, Values(data), s.Name, out var label);
        if (label is null || (_ranges && Cells(s.NameFormula) is not null)) label = Cells(s.NameFormula);

        var sb = new StringBuilder($"<chart:series chart:values-cell-range-address=\"{XmlText.Attr(values)}\"{(label is null || s.Name is null ? "" : $" chart:label-cell-address=\"{XmlText.Attr(label)}\"")} chart:class=\"chart:{Kind(g.Kind)}\"{(second ? " chart:attached-axis=\"secondary-y\"" : " chart:attached-axis=\"primary-y\"")}");
        sb.Append($" chart:style-name=\"{SeriesStyle(g, s, s.Shape, s.Marker, Auto(index, _count), lines, labels, s.Explosion, false)}\">");
        foreach (var d in domains) sb.Append($"<chart:domain table:cell-range-address=\"{XmlText.Attr(d)}\"/>");
        if (labels is { Any: true, Shape: not null }) sb.Append($"<chart:data-label chart:style-name=\"{Style(LabelLook(labels, g.Kind), FillOf(labels.Shape, Fill.None) + LineOf(labels.Shape, LineLook.None), LettersOf(labels.TextLook))}\"/>");
        foreach (var t in s.Trendlines) sb.Append(Trend(t));
        foreach (var e in s.ErrorBars) sb.Append(Errors(e));

        // pieces have a color each
        var vary = pie || (g.VaryColors && _count == 1 && g.Kind is ChartKind.Column or ChartKind.Bar or ChartKind.Bubble);
        var count = Math.Min(s.Values.Count, 10_000);
        var same = 0;
        for (var i = 0; i < count; i++)
        {
            var has = s.Points.TryGetValue(i, out var p);
            (ChartLabels Labels, XElem? Rich, ChartPlace? Place) own = default;
            var hasLabel = labels is not null && labels.Points.TryGetValue(i, out own);
            if (!has && !vary && !hasLabel)
            {
                same++;
                continue;
            }
            Same();
            var style = SeriesStyle(g, s, p.Shape ?? s.Shape, p.Marker ?? s.Marker, vary ? Auto(i, count) : Auto(index, _count), lines, hasLabel ? own.Labels : labels, p.Explosion ?? s.Explosion, true);
            var words = own.Rich is { } rich ? new ChartText { Rich = rich }.Plain : null;
            sb.Append($"<chart:data-point chart:style-name=\"{style}\"{(words is null ? "/>" : $"><chart:data-label chart:style-name=\"{Style(LabelLook(own.Labels, g.Kind), "", LettersOf(own.Labels?.TextLook ?? labels?.TextLook))}\"><text:p>{XmlText.Content(words)}</text:p></chart:data-label></chart:data-point>")}");
        }
        Same();
        return sb.Append("</chart:series>").ToString();

        void Same()
        {
            if (same > 0) sb.Append($"<chart:data-point chart:repeated=\"{same}\"/>");
            same = 0;
        }
    }

    private string SeriesStyle(ChartGroup g, ChartSeries s, XElem? shape, ChartMarker? marker, Rgba color, bool lines, ChartLabels? labels, double explosion, bool point)
    {
        var chart = new StringBuilder(LabelLook(labels, g.Kind));
        if (explosion > 0) chart.Append($" chart:pie-offset=\"{S(explosion)}\"");
        string look;
        if (lines)
        {
            var line = LineOf(shape, new LineLook(new SolidFill(color), 2.25) { Cap = LineCap.Round });
            var on = g.Kind == ChartKind.Scatter ? marker?.Symbol != "none" : g.Markers && marker?.Symbol != "none";
            var fill = color;
            foreach (var c in marker?.Shape?.Children ?? (shape?.Child("a:ln") is { } ln ? ln.Children : []))
                if (ShapeLook.ReadFill(c, _theme) is { } f and not NoFill) fill = OdfShapeTextWriter.ColorOf(f);
            if (on)
            {
                var name = (marker?.Symbol ?? ChartColors.Symbol(s.Index)) switch { "diamond" => "diamond", "triangle" => "arrow-up", "x" => "x", "star" => "asterisk", "circle" or "dot" => "circle", "plus" => "plus", "dash" => "horizontal-bar", _ => "square" };
                chart.Append($" chart:symbol-type=\"named-symbol\" chart:symbol-name=\"{name}\" chart:symbol-width=\"{OdfUnits.Pt(marker?.Size ?? 2.9 + 6 * _thin)}\" chart:symbol-height=\"{OdfUnits.Pt(marker?.Size ?? 2.9 + 6 * _thin)}\"");
            }
            else chart.Append(" chart:symbol-type=\"none\"");
            if (g.Kind == ChartKind.Scatter && line.Contains("draw:stroke=\"none\"", StringComparison.Ordinal)) chart.Append(" chart:lines=\"false\"");
            look = line + $" draw:fill-color=\"{OdfUnits.Color(fill)}\"";
        }
        else look = FillOf(shape, new SolidFill(color)) + LineOf(shape, LineLook.None);
        var separator = labels is { Any: true, Separator: { } sep } ? $"<chart:label-separator><text:p>{(sep == "\n" ? "<text:line-break/>" : XmlText.Content(sep))}</text:p></chart:label-separator>" : "";
        var properties = $"<style:chart-properties{chart} chart:link-data-style-to-source=\"{(labels is { FormatFromSource: false } ? "false" : "true")}\"{(separator.Length == 0 ? "/>" : $">{separator}</style:chart-properties>")}";
        var format = DataStyle(labels is { FormatFromSource: false } ? labels.Format : s.Values.Format);
        var percent = labels is { Percent: true } ? DataStyle(labels is { FormatFromSource: false, Format: { } f1 } && f1.Contains('%') ? f1 : "0%") : null;
        return Style(properties, look, LettersOf(labels?.TextLook), (format is null ? "" : $" style:data-style-name=\"{format}\"") + (percent is null ? "" : $" style:percentage-data-style-name=\"{percent}\""));
    }

    private static string LabelLook(ChartLabels? l, ChartKind kind)
    {
        if (l is not { Any: true }) return " chart:data-label-number=\"none\"";
        var position = l.Position switch { "outEnd" => "outside", "inEnd" => "inside", "inBase" => "near-origin", "ctr" => "center", "bestFit" => "avoid-overlap", "t" => "top", "b" => "bottom", "l" => "left", "r" => "right", _ => kind is ChartKind.Pie ? "avoid-overlap" : kind is ChartKind.Column or ChartKind.Bar ? "outside" : null };
        return $" chart:data-label-number=\"{(l.Value || l.BubbleSize ? l.Percent ? "value-and-percentage" : "value" : l.Percent ? "percentage" : "none")}\" chart:data-label-text=\"{(l.Category ? "true" : "false")}\" chart:data-label-symbol=\"{(l.Key ? "true" : "false")}\"{(l.Series ? " loext:data-label-series=\"true\"" : "")}{(position is null ? "" : $" chart:label-position=\"{position}\"")}";
    }

    private string Trend(ChartTrendline t)
    {
        var type = t.Type switch { "log" => "logarithmic", "exp" => "exponential", "power" => "power", "poly" => "polynomial", "movingAvg" => "moving-average", _ => "linear" };
        var more = (type == "polynomial" ? $" loext:regression-max-degree=\"{t.Order}\"" : "") + (type == "moving-average" ? $" loext:regression-period=\"{t.Period}\"" : "") + (t.Forward > 0 ? $" loext:regression-extrapolate-forward=\"{S(t.Forward)}\"" : "") + (t.Backward > 0 ? $" loext:regression-extrapolate-backward=\"{S(t.Backward)}\"" : "")
            + (t.Intercept is { } at ? $" loext:regression-force-intercept=\"true\" loext:regression-intercept-value=\"{S(at)}\"" : "") + (t.Name is { Length: > 0 } n ? $" loext:regression-name=\"{XmlText.Attr(n)}\"" : "");
        var equation = t.ShowEquation || t.ShowRSquared ? $"<chart:equation chart:display-equation=\"{(t.ShowEquation ? "true" : "false")}\" chart:display-r-square=\"{(t.ShowRSquared ? "true" : "false")}\" chart:style-name=\"{Style("", "", _text.Letters(Look(RunValues.Nothing), null))}\"/>" : "";
        return $"<chart:regression-curve chart:style-name=\"{Style($" chart:regression-type=\"{type}\"{more}", LineOf(t.Shape, AutoLine))}\">{equation}</chart:regression-curve>";
    }

    private string Errors(ChartErrorBars e)
    {
        string Range(ChartData? d) => d is null ? "" : Address(d.Formula, Values(d), null, out _);
        var kind = e.Kind switch
        {
            "percentage" => $"percentage\" chart:error-percentage=\"{S(e.Amount)}", "stdDev" => "standard-deviation", "stdErr" => "standard-error",
            "cust" => $"cell-range\" chart:error-upper-range=\"{XmlText.Attr(Range(e.Plus))}\" chart:error-lower-range=\"{XmlText.Attr(Range(e.Minus))}", _ => $"constant\" chart:error-upper-limit=\"{S(e.Amount)}\" chart:error-lower-limit=\"{S(e.Amount)}",
        };
        return $"<chart:error-indicator chart:dimension=\"{(e.Vertical ? "y" : "x")}\" chart:style-name=\"{Style($" chart:error-category=\"{kind}\" chart:error-upper-indicator=\"{(e.Sides != "minus" ? "true" : "false")}\" chart:error-lower-indicator=\"{(e.Sides != "plus" ? "true" : "false")}\"", LineOf(e.Shape, AutoLine))}\"/>";
    }
}
