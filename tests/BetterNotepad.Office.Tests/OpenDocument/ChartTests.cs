using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument;
using BetterNotepad.OpenDocument.Common;
using Xunit;

namespace BetterNotepad.Office.Tests.OpenDocument;

/// <summary>Charts of Office written as chart documents and read again.</summary>
public class ChartTests
{
    private static ChartSeriesData Row(string name, params double?[] values) => new() { Name = name, NameFormula = "Sheet1!$B$1", Categories = ["Zima", "Wiosna", "Lato"], CategoriesFormula = "Sheet1!$A$2:$A$4", Values = values, ValuesFormula = "Sheet1!$B$2:$B$4", ValuesFormat = "0.0" };

    /// <summary>Through a file and back.</summary>
    private static (ChartModel Model, OdfChart Chart, string Written) Around(string chart, bool flat = false)
    {
        var to = new OdfPackageWriter(OdfKind.Presentation, false);
        var href = OdfChartWriter.Write(to, XmlParser.Parse(chart), Theme.Default, 400, 300, "ppt/charts/chart1.xml");
        to.AddXml("content", $"<office:body><office:presentation><draw:page><draw:frame><draw:object xlink:href=\"{href}\" xlink:type=\"simple\"/></draw:frame></draw:page></office:presentation></office:body>");
        to.AddXml("styles", "<office:styles/>");
        var document = OdfPackage.Open(flat ? to.ToFlat() : to.ToBytes()).Document;
        var inside = document.OpenObject(document.Body!.Descendant("draw:object")!)!;
        var read = OdfChartReader.Read(inside, 400, 300)!;
        return (ChartReader.Read(XmlParser.Parse(read.Xml)), read, inside.Content.Raw(inside.ContentRoot));
    }

    [Theory]
    [InlineData(ChartKind.Column, ChartGrouping.Clustered)]
    [InlineData(ChartKind.Bar, ChartGrouping.Stacked)]
    [InlineData(ChartKind.Line, ChartGrouping.Clustered)]
    [InlineData(ChartKind.Area, ChartGrouping.PercentStacked)]
    [InlineData(ChartKind.Pie, ChartGrouping.Clustered)]
    [InlineData(ChartKind.Doughnut, ChartGrouping.Clustered)]
    [InlineData(ChartKind.Radar, ChartGrouping.Clustered)]
    public void Every_kind_comes_back_with_its_data(ChartKind kind, ChartGrouping grouping)
    {
        ChartSeriesData[] rows = kind is ChartKind.Pie or ChartKind.Doughnut ? [Row("Łódź", 1, 2.5, null)] : [Row("Łódź", 1, 2.5, null), Row("Gdańsk", 3, 4, 5)];
        foreach (var flat in new[] { false, true })
        {
            var (m, chart, _) = Around(ChartBuilder.Build(new ChartSpec { Kind = kind, Grouping = grouping, Title = "Sprzedaż & zysk", Labels = true, Series = rows, Markers = true, ValueTitle = "tys. zł" }), flat);
            var g = Assert.Single(m.Groups);
            Assert.Equal((kind, grouping), (g.Kind, g.Grouping));
            Assert.Equal(rows.Length, g.Series.Count);
            Assert.Equal("Łódź", g.Series[0].Name);
            Assert.Equal([1, 2.5, null], g.Series[0].Values.Numbers);
            Assert.Equal(["Zima", "Wiosna", "Lato"], g.Series[0].Categories!.Texts);
            Assert.Equal("Sprzedaż & zysk", m.Title!.Plain);
            Assert.Equal("b", m.Legend!.Position);
            Assert.True(g.Series[0].Labels!.Any);
            Assert.NotNull(chart.Workbook);
            if (kind is not (ChartKind.Pie or ChartKind.Doughnut)) Assert.Contains(m.Axes, a => a.Title?.Plain == "tys. zł");
        }
    }

    [Fact]
    public void Points_and_bubbles_keep_both_directions()
    {
        var row = new ChartSeriesData { Name = "a", Categories = [1.5, 2.5, 4.0], Values = [10, 20, 15], Sizes = [1, 2, 3] };
        var (m, _, _) = Around(ChartBuilder.Build(new ChartSpec { Kind = ChartKind.Scatter, Series = [row] }));
        Assert.Equal([1.5, 2.5, 4], m.Groups[0].Series[0].Categories!.Numbers);
        Assert.Equal([10, 20, 15], m.Groups[0].Series[0].Values.Numbers);
        (m, _, _) = Around(ChartBuilder.Build(new ChartSpec { Kind = ChartKind.Bubble, Series = [row] }));
        Assert.Equal([1.5, 2.5, 4], m.Groups[0].Series[0].Categories!.Numbers);
        Assert.Equal([10, 20, 15], m.Groups[0].Series[0].Values.Numbers);
        Assert.Equal([1, 2, 3], m.Groups[0].Series[0].BubbleSizes!.Numbers);
    }

    private const string Head = $"<c:chartSpace xmlns:c=\"{Namespaces.C}\" xmlns:a=\"{Namespaces.A}\"><c:chart><c:autoTitleDeleted val=\"1\"/><c:plotArea>", Tail = "</c:plotArea><c:plotVisOnly val=\"1\"/></c:chart></c:chartSpace>";

    private static string Axis(string element, int id, int other, string position, string scaling = "", string more = "", string crosses = "autoZero") =>
        $"<c:{element}><c:axId val=\"{id}\"/><c:scaling><c:orientation val=\"minMax\"/>{scaling}</c:scaling><c:delete val=\"0\"/><c:axPos val=\"{position}\"/>{more}<c:majorTickMark val=\"in\"/><c:minorTickMark val=\"none\"/><c:tickLblPos val=\"low\"/><c:crossAx val=\"{other}\"/><c:crosses val=\"{crosses}\"/></c:{element}>";

    private static string Values(params double[] v) => $"<c:val><c:numLit><c:ptCount val=\"{v.Length}\"/>{string.Concat(v.Select((x, i) => FormattableString.Invariant($"<c:pt idx=\"{i}\"><c:v>{x}</c:v></c:pt>")))}</c:numLit></c:val>";

    [Fact]
    public void Two_axes_trend_and_error_bars_stay()
    {
        var chart = Head + "<c:barChart><c:barDir val=\"col\"/><c:grouping val=\"clustered\"/><c:ser><c:idx val=\"0\"/><c:order val=\"0\"/><c:spPr><a:solidFill><a:srgbClr val=\"AA0011\"/></a:solidFill></c:spPr><c:dPt><c:idx val=\"1\"/><c:spPr><a:solidFill><a:srgbClr val=\"00BB00\"/></a:solidFill></c:spPr></c:dPt>"
            + "<c:trendline><c:trendlineType val=\"poly\"/><c:order val=\"3\"/><c:forward val=\"1\"/><c:dispRSqr val=\"1\"/><c:dispEq val=\"0\"/></c:trendline><c:errBars><c:errBarType val=\"plus\"/><c:errValType val=\"percentage\"/><c:val val=\"5\"/></c:errBars>" + Values(1, 2, 3)
            + "</c:ser><c:gapWidth val=\"80\"/><c:overlap val=\"-10\"/><c:axId val=\"1\"/><c:axId val=\"2\"/></c:barChart><c:lineChart><c:grouping val=\"standard\"/><c:ser><c:idx val=\"1\"/><c:order val=\"1\"/><c:marker><c:symbol val=\"diamond\"/><c:size val=\"9\"/></c:marker>" + Values(100, 200, 300)
            + "<c:smooth val=\"0\"/></c:ser><c:marker val=\"1\"/><c:axId val=\"3\"/><c:axId val=\"4\"/></c:lineChart>" + Axis("catAx", 1, 2, "b") + Axis("valAx", 2, 1, "l", "<c:max val=\"10\"/><c:min val=\"-5\"/>", "<c:majorGridlines/>") + Axis("catAx", 3, 4, "b").Replace("<c:delete val=\"0\"/>", "<c:delete val=\"1\"/>") + Axis("valAx", 4, 3, "r", crosses: "max") + Tail;
        var (m, _, written) = Around(chart);
        Assert.Contains("secondary-y", written);
        Assert.Equal([ChartKind.Column, ChartKind.Line], m.Groups.Select(g => g.Kind));
        Assert.Empty(m.Groups[0].AxisIds.Intersect(m.Groups[1].AxisIds));
        Assert.Equal((80, -10), (m.Groups[0].GapWidth, m.Groups[0].Overlap));
        var bars = m.Groups[0].Series[0];
        Assert.Contains("AA0011", bars.Shape!.Descendants().Select(d => d["val"]));
        Assert.Contains("00BB00", bars.Points[1].Shape!.Descendants().Select(d => d["val"]));
        Assert.Equal(("poly", 3, 1.0, true, false), (bars.Trendlines[0].Type, bars.Trendlines[0].Order, bars.Trendlines[0].Forward, bars.Trendlines[0].ShowRSquared, bars.Trendlines[0].ShowEquation));
        Assert.Equal(("plus", "percentage", 5.0), (bars.ErrorBars[0].Sides, bars.ErrorBars[0].Kind, bars.ErrorBars[0].Amount));
        Assert.Equal(("diamond", 9.0), (m.Groups[1].Series[0].Marker!.Symbol, m.Groups[1].Series[0].Marker!.Size));
        var value = m.Axes.First(a => a.Kind == ChartAxisKind.Value);
        Assert.Equal((-5.0, 10.0, "in", "low"), (value.Min, value.Max, value.MajorTicks, value.LabelPosition));
        Assert.NotNull(value.MajorGrid);
        Assert.Equal("max", m.Axes.Last(a => a.Kind == ChartAxisKind.Value).Crosses);
    }

    [Fact]
    public void Stock_prices_change_their_order_and_back()
    {
        string Ser(int i, double v) => $"<c:ser><c:idx val=\"{i}\"/><c:order val=\"{i}\"/>{Values(v, v + 1)}</c:ser>";
        var (m, _, _) = Around(Head + $"<c:stockChart>{Ser(0, 10)}{Ser(1, 15)}{Ser(2, 5)}{Ser(3, 12)}<c:hiLowLines/><c:upDownBars><c:gapWidth val=\"150\"/><c:upBars/><c:downBars/></c:upDownBars><c:axId val=\"1\"/><c:axId val=\"2\"/></c:stockChart>" + Axis("catAx", 1, 2, "b") + Axis("valAx", 2, 1, "l") + Tail);
        Assert.Equal(ChartKind.Stock, m.Groups[0].Kind);
        Assert.Equal([10, 15, 5, 12], m.Groups[0].Series.Select(s => s.Values.Numbers[0]!.Value));
    }

    [Theory]
    [InlineData("Sheet1.$B$2:.$B$7", "Sheet1!$B$2:$B$7")]
    [InlineData("$'My sheet'.A1", "'My sheet'!$A$1")]
    [InlineData("'It''s: a.b'.A1:'It''s: a.b'.C3", "'It''s: a.b'!$A$1:$C$3")]
    [InlineData("local-table.$A$2:.$A$7", "Data!$A$2:$A$7")]
    public void Ranges_are_read_in_both_forms(string odf, string office) => Assert.Equal(office, Assert.Single(OdfRange.Parse(odf)).Formula("Data"));

    [Fact]
    public void Ranges_without_sense_are_left_out() => Assert.Empty(OdfRange.Parse("#REF! .. Sheet1.1A ''"));
}
