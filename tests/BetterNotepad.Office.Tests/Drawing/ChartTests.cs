using System.Globalization;
using System.Windows;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Charts;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Tests.Drawing;

public class ChartTests
{
    // ───────────── scales ─────────────

    [Theory]
    // data → what Excel shows with room for ten steps
    [InlineData(45, 190, 0, 200, 20)]
    [InlineData(255, 460, 0, 500, 50)]
    [InlineData(1.8, 5, 0, 6, 1)]
    [InlineData(10, 100, 0, 120, 20)]
    [InlineData(0, 10, 0, 12, 2)]
    [InlineData(0.19, 0.27, 0, 0.3, 0.05)]
    [InlineData(-5, 24, -10, 30, 5)]
    [InlineData(85, 310, 0, 350, 50)]
    [InlineData(-30, -5, -35, 0, 5)]
    public void Automatic_scale(double low, double high, double min, double max, double major)
    {
        var s = AxisScale.Automatic(low, high, null, null, null, null, 10);
        Assert.Equal((min, max, major), (s.Min, s.Max, s.Major));
    }

    [Fact]
    public void Close_values_do_not_start_at_zero()
    {
        var s = AxisScale.Automatic(90, 96, null, null, null, null, 10);
        Assert.Equal(87, s.Min);
        Assert.Equal(97, s.Max);
        Assert.Equal(1, s.Major);
    }

    [Fact]
    public void Less_room_gives_longer_steps_and_fixed_parts_stay()
    {
        Assert.Equal(50, AxisScale.Automatic(45, 190, null, null, null, null, 9).Major);
        var s = AxisScale.Automatic(45, 190, 40, 250, 70, null, 10);
        Assert.Equal((40, 250, 70), (s.Min, s.Max, s.Major));
        Assert.Equal([40, 110, 180, 250], s.Steps());
        Assert.Equal([1, 10, 100, 1000], AxisScale.Automatic(3, 700, null, null, null, null, 10, 10).Steps());
        Assert.Equal(0.5, AxisScale.Automatic(3, 700, 1, 100, null, null, 10, 10).Position(10), 9);
        // nothing to show, one value, broken numbers: still a usable axis
        foreach (var (a, b) in new[] { (double.PositiveInfinity, double.NegativeInfinity), (5, 5), (0, 0), (-3, -3), (double.NaN, 1) })
        {
            var x = AxisScale.Automatic(a, b, null, null, null, null, 10);
            Assert.True(x.Max > x.Min && x.Major > 0 && x.Steps().Count() is > 1 and < 20);
        }
    }

    [Fact]
    public void Bubbles_need_more_room_and_radar_charts_none()
    {
        Assert.Equal(30, AxisScale.Automatic(9, 22, null, null, null, null, 9, null, 0.15).Max);
        Assert.Equal(25, AxisScale.Automatic(9, 22, null, null, null, null, 9).Max);
        Assert.Equal(150, AxisScale.Automatic(45, 150, null, null, null, null, 4, null, 0).Max);
    }

    // ───────────── colors ─────────────

    [Fact]
    public void Varied_colors_match_a_pie_printed_by_excel()
    {
        var theme = Theme.Parse(XmlParser.Parse($"""
            <a:theme xmlns:a="{Namespaces.A}"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
            <a:accent1><a:srgbClr val="156082"/></a:accent1><a:accent2><a:srgbClr val="E97132"/></a:accent2><a:accent3><a:srgbClr val="196B24"/></a:accent3><a:accent4><a:srgbClr val="0F9ED5"/></a:accent4><a:accent5><a:srgbClr val="A02B93"/></a:accent5><a:accent6><a:srgbClr val="4EA72E"/></a:accent6>
            </a:clrScheme></a:themeElements></a:theme>
            """));
        string[] excel = ["115472", "CE632B", "155E1F", "0C8BBC", "8D2582", "449328"];
        for (var i = 0; i < 6; i++) Near(Rgba.Parse(excel[i])!.Value, ChartColors.Series(theme, 2, i, 6));
        Assert.Equal("156082", ChartColors.Series(theme, 2, 0, 3).Hex);
        Assert.Equal("868686", ChartColors.Lines(theme).Hex);

        static void Near(Rgba a, Rgba b) => Assert.True(Math.Abs(a.R - b.R) <= 2 && Math.Abs(a.G - b.G) <= 2 && Math.Abs(a.B - b.B) <= 2, $"{a.Hex} {b.Hex}");
    }

    [Theory]
    // the shades Office's own color picker shows for its accent 1
    [InlineData("4472C4", "<a:lumMod val=\"75000\"/>", "2F5597")]
    [InlineData("4472C4", "<a:lumMod val=\"50000\"/>", "203864")]
    [InlineData("4472C4", "<a:lumMod val=\"40000\"/><a:lumOff val=\"60000\"/>", "B4C7E7")]
    [InlineData("000000", "<a:lumMod val=\"65000\"/><a:lumOff val=\"35000\"/>", "595959")]
    [InlineData("000000", "<a:lumMod val=\"15000\"/><a:lumOff val=\"85000\"/>", "D9D9D9")]
    [InlineData("4472C4", "<a:shade val=\"50000\"/>", "2F528F")]
    public void Color_transforms(string color, string changes, string result)
    {
        var e = XmlParser.Parse($"<a:srgbClr xmlns:a=\"{Namespaces.A}\" val=\"{color}\">{changes}</a:srgbClr>");
        var c = Theme.Default.DrawingColor(e)!.Value;
        var r = Rgba.Parse(result)!.Value;
        Assert.True(Math.Abs(c.R - r.R) <= 2 && Math.Abs(c.G - r.G) <= 2 && Math.Abs(c.B - r.B) <= 2, c.Hex);
    }

    // ───────────── numbers ─────────────

    [Theory]
    [InlineData(1234.5, "General", "1234,5")]
    [InlineData(1234.5, "#,##0.00", "1 234,50")]
    [InlineData(0.215, "0%", "22%")]
    [InlineData(0.215, "0.0%", "21,5%")]
    [InlineData(1500, "#,##0\\ \"zł\"", "1 500 zł")]
    [InlineData(-5, "0;(0)", "(5)")]
    [InlineData(1500000, "0.0,,\" mln\"", "1,5 mln")]
    [InlineData(45292, "yyyy\\-mm\\-dd", "2024-01-01")]
    [InlineData(45292, "mmm yy", "sty 24")]
    [InlineData(45292, "mmm\\-yy", "sty.24")]
    [InlineData(0.1, "[$zł-415] 0.00", "zł 0,10")]
    public void Simple_formats(double value, string code, string shown) =>
        Assert.Equal(shown, SimpleNumberFormat.Format(value, code, CultureInfo.GetCultureInfo("pl-PL")).Replace('\u00A0', ' ').Replace('\u202F', ' '));

    // ───────────── building and editing ─────────────

    internal static readonly object?[,] Table = { { null, "Sklep A", "Sklep B", "Internet" }, { "sty", 120.0, 90.0, 45.0 }, { "lut", 135.0, 80.0, 60.0 }, { "mar", 150.0, 110.0, 75.0 }, { "kwi", 110.0, null, 90.0 } };

    [Fact]
    public void A_table_becomes_series()
    {
        var s = ChartBuilder.FromTable("Dane 1", 2, 1, Table, ChartKind.Column);
        Assert.Equal(3, s.Count);
        Assert.Equal("'Dane 1'!$C$3", s[0].NameFormula);
        Assert.Equal("'Dane 1'!$B$4:$B$7", s[0].CategoriesFormula);
        Assert.Equal("'Dane 1'!$D$4:$D$7", s[1].ValuesFormula);
        Assert.Equal([90.0, 80.0, 110.0, null], s[1].Values);
        Assert.Equal(4, ChartBuilder.FromTable("A", 0, 0, Table, ChartKind.Column, byRows: true).Count);
        // x values for scatter charts, no names
        var xy = ChartBuilder.FromTable("S", 0, 0, new object?[,] { { 1.0, 5.0 }, { 2.0, 7.0 }, { 3.0, 9.0 } }, ChartKind.Scatter);
        Assert.Equal("S!$A$1:$A$3", Assert.Single(xy).CategoriesFormula);
        Assert.Equal("'R1C1'!$A$1", ChartBuilder.Ref("R1C1", 0, 0, 0, 0));
        Assert.Equal("Dane!$AA$1", ChartBuilder.Ref("Dane", 0, 26, 0, 26));
    }

    [Theory]
    [InlineData(ChartKind.Column)]
    [InlineData(ChartKind.Bar)]
    [InlineData(ChartKind.Line)]
    [InlineData(ChartKind.Area)]
    [InlineData(ChartKind.Pie)]
    [InlineData(ChartKind.Doughnut)]
    [InlineData(ChartKind.Scatter)]
    [InlineData(ChartKind.Bubble)]
    [InlineData(ChartKind.Radar)]
    public void Built_charts_read_back(ChartKind kind)
    {
        var data = ChartBuilder.FromTable("Dane", 0, 0, Table, ChartKind.Column);
        var m = new ChartEditor(ChartBuilder.Build(new ChartSpec { Kind = kind, Series = data, Title = "A & B", Labels = true, CategoryTitle = "miesiąc", ValueTitle = "tys. zł" })).Read();
        var g = Assert.Single(m.Groups);
        Assert.Equal(kind, g.Kind);
        Assert.Equal(3, g.Series.Count);
        Assert.Equal("A & B", m.Title!.Plain);
        Assert.Equal([90.0, 80.0, 110.0, null], g.Series[1].Values.Numbers);
        Assert.Equal("Dane!$C$2:$C$5", g.Series[1].Values.Formula);
        Assert.Equal(kind is ChartKind.Pie or ChartKind.Doughnut ? 0 : 2, m.Axes.Count);
        Assert.False(m.RoundedCorners);
        Assert.All(m.Axes, a => Assert.False(a.Deleted));
        Assert.True(g.Labels!.Any);
    }

    [Fact]
    public void Edits_keep_everything_else()
    {
        // written by another program: its own prefix-free names, an unknown element, odd spacing
        var xml = $"""
            <?xml version="1.0"?>
            <chartSpace xmlns="{Namespaces.C}" xmlns:d="{Namespaces.A}">  <chart><autoTitleDeleted val="1" /><plotArea><layout/><barChart><barDir val="col"/><grouping val="clustered"/><ser><idx val="0"/><order val="0"/><val><numRef><f>S!$A$1:$A$2</f><numCache><ptCount val="2"/><pt idx="0"><v>1</v></pt><pt idx="1"><v>2</v></pt></numCache></numRef></val></ser><axId val="1"/><axId val="2"/></barChart>
            <catAx><axId val="1"/><axPos val="b"/><crossAx val="2"/></catAx><valAx><axId val="2"/><axPos val="l"/><crossAx val="1"/></valAx></plotArea><legend/></chart><extLst><ext uri="keep me"><x:odd xmlns:x="urn:x" a='1'/></ext></extLst></chartSpace>
            """;
        var e = new ChartEditor(xml).SetTitle("Nowy <tytuł>").SetLegend("t").SetAxisTitle("2", "tys.").SetSeriesColor(0, new Rgba(0xFFC00000)).SetLabels(true).SetScale("2", 0, 10, 2.5).SetGridlines("2", true).SetPointColor(0, 1, new Rgba(0xFF00B050));
        Assert.Contains("<ext uri=\"keep me\"><x:odd xmlns:x=\"urn:x\" a='1'/></ext>", e.Xml);
        Assert.Contains("  <chart>", e.Xml);
        var m = e.Read();
        Assert.Equal("Nowy <tytuł>", m.Title!.Plain);
        Assert.False(m.AutoTitleDeleted);
        Assert.Equal("t", m.Legend!.Position);
        var y = m.Axes.Single(a => a.Id == "2");
        Assert.Equal("tys.", y.Title!.Plain);
        Assert.Equal((0, 10, 2.5), (y.Min, y.Max, y.Major));
        Assert.NotNull(y.MajorGrid);
        var s = m.Groups[0].Series[0];
        Assert.Equal("C00000", ((SolidFill)ShapeLook.FillOf(s.Shape, Theme.Default)!).Color.Hex);
        Assert.Equal("00B050", ((SolidFill)ShapeLook.FillOf(s.Points[1].Shape, Theme.Default)!).Color.Hex);
        Assert.True(m.Groups[0].Labels!.Value);

        // taking things away again
        m = e.SetTitle(null).SetLegend(null).SetAxisTitle("2", null).SetLabels(false).SetScale("2", null, null, null).Read();
        Assert.Null(m.Title);
        Assert.True(m.AutoTitleDeleted);
        Assert.Null(m.Legend);
        Assert.Null(m.Axes.Single(a => a.Id == "2").Title);
        Assert.Null(m.Axes.Single(a => a.Id == "2").Max);
    }

    [Fact]
    public void Type_and_data_change()
    {
        var data = ChartBuilder.FromTable("Dane", 0, 0, Table, ChartKind.Column);
        var e = new ChartEditor(ChartBuilder.Build(new ChartSpec { Series = data, Title = "Tytuł", ValueTitle = "tys. zł" })).SetSeriesColor(1, new Rgba(0xFF123456));
        var line = e.SetKind(ChartKind.Line, markers: true);
        var m = line.Read();
        Assert.Equal(ChartKind.Line, m.Groups[0].Kind);
        Assert.Equal("Tytuł", m.Title!.Plain);
        Assert.Equal("tys. zł", m.Axes.Single(a => a.Kind == ChartAxisKind.Value).Title!.Plain);
        Assert.Equal("123456", ((SolidFill)ShapeLook.ReadLine(m.Groups[0].Series[1].Shape!.Child("a:ln")!, Theme.Default, null, null).Fill).Color.Hex);
        Assert.Equal(data[2].Values, line.SetKind(ChartKind.Bar, ChartGrouping.Stacked).Read().Groups[0].Series[2].Values.Numbers);
        Assert.Single(line.SetKind(ChartKind.Pie).Read().Groups[0].Series);

        // two series, then four
        var fewer = e.SetData([.. data.Take(2)]).Read().Groups[0];
        Assert.Equal(["Sklep A", "Sklep B"], fewer.Series.Select(s => s.Name!));
        var more = e.SetData([.. data, data[0] with { Name = "Nowa", ValuesFormula = "Dane!$F$2:$F$5" }]).Read().Groups[0];
        Assert.Equal(4, more.Series.Count);
        Assert.Equal("Dane!$F$2:$F$5", more.Series[3].Values.Formula);
        Assert.Equal([0, 1, 2, 3], more.Series.Select(s => s.Index));
        Assert.Equal("123456", ((SolidFill)ShapeLook.FillOf(more.Series[1].Shape, Theme.Default)!).Color.Hex);

        // new cell values go into the saved ones
        var fresh = e.Refresh(f => f == "Dane!$B$2:$B$5" ? new ChartCells([1.0, 2.0, null, 4.5], "0.0") : f == "Dane!$B$1" ? new ChartCells(["Inna"], null) : null).Read().Groups[0].Series[0];
        Assert.Equal([1.0, 2.0, null, 4.5], fresh.Values.Numbers);
        Assert.Equal("0.0", fresh.Values.Format);
        Assert.Equal("Inna", fresh.Name);
    }

    [Fact]
    public void Missing_elements_mean_yes_except_in_office_2007()
    {
        var root = XmlParser.Parse($"<c:chartSpace xmlns:c=\"{Namespaces.C}\"><c:chart><c:plotArea><c:lineChart><c:ser><c:idx val=\"0\"/><c:order val=\"0\"/></c:ser><c:axId val=\"1\"/></c:lineChart><c:catAx><c:axId val=\"1\"/></c:catAx></c:plotArea></c:chart></c:chartSpace>");
        ChartModel other = ChartReader.Read(root), old = ChartReader.Read(root, office2007: true);
        Assert.True(other is { RoundedCorners: true, Date1904: true, AutoTitleDeleted: true, Unstyled: true } && other.Axes[0].Deleted && other.Groups[0].Series[0].Smooth && other.Groups[0] is { Markers: true, VaryColors: true });
        Assert.False(old.RoundedCorners || old.Date1904 || old.AutoTitleDeleted || old.Unstyled || old.Axes[0].Deleted || old.Groups[0].Series[0].Smooth || old.Groups[0].Markers || old.Groups[0].VaryColors);
        // charts made here say everything themselves
        Assert.False(new ChartEditor(ChartBuilder.Build(new ChartSpec())).Read().Unstyled);
    }

    [Fact]
    public void Charts_go_into_documents()
    {
        using var p = OfficePackage.CreateEmpty();
        p.SetText("xl/drawings/drawing1.xml", "<x/>", "application/vnd.openxmlformats-officedocument.drawing+xml");
        var id = ChartBuilder.AddTo(p, "xl/drawings/drawing1.xml", ChartBuilder.Build(new ChartSpec { Series = ChartBuilder.FromTable("S", 0, 0, Table, ChartKind.Column) }));
        Assert.Equal("xl/charts/chart1.xml", p.RelById("xl/drawings/drawing1.xml", id)!.Target);
        Assert.Equal(ChartBuilder.ContentType, p.ContentTypeOf("xl/charts/chart1.xml"));
        Assert.Equal(id, XmlParser.Parse(ChartBuilder.SheetFrame(id, 2, "Wykres 1")).Descendant("c:chart")!["r:id"]);
        Assert.Equal(id, XmlParser.Parse(ChartBuilder.WordInline(id, 2, "Wykres 1", 432, 252)).Descendant("c:chart")!["r:id"]);
    }

    // ───────────── drawing ─────────────

    /// <summary>New charts of every type as pictures, to be looked at.</summary>
    [Fact]
    public void New_charts_draw()
    {
        var data = ChartBuilder.FromTable("Dane", 0, 0, Table, ChartKind.Column);
        var many = new object?[41, 2];
        for (var i = 0; i < 40; i++) (many[i + 1, 0], many[i + 1, 1]) = ("Kategoria numer " + (i + 1), 50 + 30 * Math.Sin(i / 4.0));
        many[0, 1] = "Przebieg";
        var points = new object?[13, 3];
        (points[0, 0], points[0, 1], points[0, 2]) = ("x", "y", "rozmiar");
        for (var i = 1; i < 13; i++) (points[i, 0], points[i, 1], points[i, 2]) = (i * 1.7, 3 + i * 2.1 + i % 3 * 2, 1.0 + i % 4);
        var specs = new (string Name, ChartSpec Spec)[]
        {
            ("column", new ChartSpec { Series = data }),
            ("column-stacked", new ChartSpec { Series = data, Grouping = ChartGrouping.Stacked, Title = "Skumulowane", Labels = true }),
            ("bar", new ChartSpec { Kind = ChartKind.Bar, Series = data, Title = "Słupki", ValueTitle = "tys. zł", CategoryTitle = "miesiąc", Labels = true }),
            ("line", new ChartSpec { Kind = ChartKind.Line, Series = data, Title = "Liniowy" }),
            ("line-smooth", new ChartSpec { Kind = ChartKind.Line, Series = data, Markers = true, Smooth = true, Legend = "r", HasTitle = false }),
            ("area", new ChartSpec { Kind = ChartKind.Area, Series = data, Grouping = ChartGrouping.PercentStacked, Title = "Warstwowy 100%" }),
            ("pie", new ChartSpec { Kind = ChartKind.Pie, Series = [data[0]], Labels = true }),
            ("doughnut", new ChartSpec { Kind = ChartKind.Doughnut, Series = [data[0]], Title = "Pierścień", Legend = "r" }),
            ("scatter", new ChartSpec { Kind = ChartKind.Scatter, Markers = true, Series = [ChartBuilder.FromTable("P", 0, 0, points, ChartKind.Scatter)[0]] }),
            ("bubble", new ChartSpec { Kind = ChartKind.Bubble, Series = ChartBuilder.FromTable("P", 0, 0, points, ChartKind.Bubble), Title = "Bąbelki" }),
            ("radar", new ChartSpec { Kind = ChartKind.Radar, Markers = true, Series = data, Title = "Radarowy" }),
            ("many", new ChartSpec { Kind = ChartKind.Line, Series = ChartBuilder.FromTable("M", 0, 0, many, ChartKind.Line), Legend = null }),
        };
        foreach (var (name, spec) in specs)
        {
            var model = new ChartEditor(ChartBuilder.Build(spec)).Read();
            Samples.Save(new ChartPiece(model, new Size(360, 216), Theme.Default), Path.Combine(Samples.OutputDir, $"new-{name}.png"));
            foreach (var size in new[] { new Size(1, 1), new Size(20, 15), new Size(60, 200) }) Samples.Save(new ChartPiece(model, size, Theme.Default), Path.Combine(Samples.OutputDir, "small.png"), 1);
        }
    }
}
