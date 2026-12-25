using System.Globalization;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf;
using BetterNotepad.Slides.Wpf.Rendering;
using BetterNotepad.Slides.Wpf.Typesetting;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>The chart kinds of Office 2016: what is read from them, what is drawn, and what is shown instead.</summary>
public sealed class NewChartTests
{
    private const string Cx = "http://schemas.microsoft.com/office/drawing/2014/chartex";

    private static readonly WaterfallNames Names = new("Up", "Down", "Total");

    private static string Level(IEnumerable<string?> texts) => $"<cx:lvl ptCount=\"{texts.Count()}\">{string.Concat(texts.Select(static (t, i) => t is null ? "" : $"<cx:pt idx=\"{i}\">{t}</cx:pt>"))}</cx:lvl>";

    /// <param name="levels">Names of the points, the innermost level first.</param>
    private static string Space(string kind, double[] values, string layout = "", string title = "Title", string legend = "", string? labels = null, params string?[][] levels) =>
        $"<cx:chartSpace xmlns:cx=\"{Cx}\" xmlns:a=\"{Namespaces.A}\"><cx:chartData><cx:data id=\"0\">{(levels.Length == 0 ? "" : $"<cx:strDim type=\"cat\"><cx:f>A</cx:f>{string.Concat(levels.Select(Level))}</cx:strDim>")}"
        + $"<cx:numDim type=\"val\"><cx:f>B</cx:f>{Level(values.Select(static v => (string?)v.ToString(CultureInfo.InvariantCulture)))}</cx:numDim></cx:data></cx:chartData><cx:chart>{(title.Length == 0 ? "" : $"<cx:title pos=\"t\"><cx:tx><cx:txData><cx:v>{title}</cx:v></cx:txData></cx:tx></cx:title>")}"
        + $"<cx:plotArea><cx:plotAreaRegion><cx:series layoutId=\"{kind}\">{labels ?? "<cx:dataLabels pos=\"outEnd\"><cx:visibility value=\"1\"/></cx:dataLabels>"}<cx:dataId val=\"0\"/><cx:layoutPr>{layout}</cx:layoutPr></cx:series></cx:plotAreaRegion>"
        + "<cx:axis id=\"0\"><cx:catScaling gapWidth=\"0.5\"/><cx:tickLabels/></cx:axis><cx:axis id=\"1\"><cx:valScaling/><cx:majorGridlines/><cx:tickLabels/></cx:axis></cx:plotArea>" + legend + "</cx:chart></cx:chartSpace>";

    private static ChartModel? Read(string space, string culture = "en-US") => NewChartReader.Read(XmlParser.Parse(space), null, Names, CultureInfo.GetCultureInfo(culture));

    [Fact]
    public void AWaterfallRunsOnFromColumnToColumn()
    {
        var model = Read(Space("waterfall", [100, 60, -15, 145], "<cx:subtotals><cx:idx val=\"0\"/><cx:idx val=\"3\"/></cx:subtotals>", levels: [["Start", "Sales", "Costs", "End"]]))!;
        var group = Assert.Single(model.Groups);
        Assert.Equal(["Up", "Down", "Total"], group.Series.Select(static s => s.Name));
        Assert.Equal([0, 100, 160, 0], group.Series[0].Bases!);
        Assert.Equal([100, 160, 145, 145], group.Links!.Ends);
        Assert.Equal([null, 60, null, null], group.Series[0].Values.Numbers);
        Assert.Equal([null, null, -15, null], group.Series[1].Values.Numbers);
        Assert.Equal([100, null, null, 145], group.Series[2].Values.Numbers);
        // the lines can be off
        Assert.Null(Read(Space("waterfall", [1, 2], "<cx:visibility connectorLines=\"0\"/>"))!.Groups[0].Links);
    }

    [Fact]
    public void AFunnelStandsInTheMiddle()
    {
        var model = Read(Space("funnel", [1200, 640, 410], levels: [["A", "B", "C"]]))!;
        Assert.Equal([-600, -320, -205], model.Groups[0].Series[0].Bases!);
        var values = model.Axes.Single(static a => a.Kind == ChartAxisKind.Value);
        Assert.Equal((-600, 600, true), (values.Min, values.Max, values.Deleted));
        Assert.True(model.Axes.Single(static a => a.Kind == ChartAxisKind.Category).Reversed);
    }

    private static readonly double[] Ages = [12, 15, 17, 18, 19, 21, 22, 22, 23, 24, 25, 25, 26, 27, 28, 29, 31, 33, 36, 41];

    [Theory]
    // PowerPoint's own bins and counts for the same twenty numbers
    [InlineData("<cx:binning intervalClosed=\"r\"/>", "[12, 21.2] 6|(21.2, 30.4] 10|(30.4, 39.6] 3|(39.6, 48.8] 1")]
    [InlineData("<cx:binning intervalClosed=\"r\"><cx:binCount val=\"4\"/></cx:binning>", "[12, 19.25] 5|(19.25, 26.5] 8|(26.5, 33.75] 5|(33.75, 41] 2")]
    [InlineData("<cx:binning intervalClosed=\"l\"><cx:binSize val=\"5\"/></cx:binning>", "[12, 17) 2|[17, 22) 4|[22, 27) 7|[27, 32) 4|[32, 37) 2|[37, 42] 1")]
    [InlineData("<cx:binning intervalClosed=\"r\" underflow=\"18\" overflow=\"30\"><cx:binSize val=\"4\"/></cx:binning>", "≤ 18 4|(18, 22] 4|(22, 26] 5|(26, 30] 3|> 30 4")]
    [InlineData("<cx:binning intervalClosed=\"r\" underflow=\"18\" overflow=\"30\"><cx:binCount val=\"5\"/></cx:binning>", "≤ 18 4|(18, 22] 4|(22, 26] 5|(26, 30] 3|> 30 4")]
    public void AHistogramCountsAsPowerPointDoes(string binning, string bins)
    {
        var series = Read(Space("clusteredColumn", Ages, binning))!.Groups[0].Series[0];
        Assert.Equal(bins, string.Join('|', series.Categories!.Texts.Zip(series.Values.Numbers, static (t, n) => $"{t} {n}")));
        Assert.Equal(Ages.Length, series.Values.Numbers.Sum());
    }

    [Fact]
    public void BinsAreWrittenInTheLanguageOfTheComputer() => Assert.Equal("[12, 21,2]", Read(Space("clusteredColumn", Ages, "<cx:binning/>"), "pl-PL")!.Groups[0].Series[0].Categories!.Texts[0]);

    [Theory]
    [InlineData("treemap")]
    [InlineData("sunburst")]
    [InlineData("boxWhisker")]
    [InlineData("regionMap")]
    [InlineData("clusteredColumn")] // without bins
    [InlineData("nonsense")]
    public void OtherKindsAreOnlyDescribed(string kind)
    {
        var space = Space(kind, [40, 25, 10, 30, 22], title: "Sales", levels: [["Tools", "Paint", "Wood", "Tools", "Paint"], ["North", null, null, "South", null]]);
        Assert.Null(Read(space));
        Assert.Equal("Sales\nNorth 75 · South 52", NewChartReader.Describe(XmlParser.Parse(space), CultureInfo.InvariantCulture));
    }

    [Theory]
    [InlineData("<cx:binning><cx:binSize val=\"0.0000001\"/></cx:binning>")]
    [InlineData("<cx:binning><cx:binSize val=\"-3\"/></cx:binning>")]
    [InlineData("<cx:binning><cx:binCount val=\"900000000\"/></cx:binning>")]
    [InlineData("<cx:binning underflow=\"50\" overflow=\"10\"/>")]
    [InlineData("<cx:binning underflow=\"NaN\" overflow=\"auto\"><cx:binCount val=\"x\"/></cx:binning>")]
    public void OddBinsStayWithinReason(string binning) => Assert.InRange(Read(Space("clusteredColumn", Ages, binning))!.Groups[0].Series[0].Values.Numbers.Length, 1, 1002);

    [Fact]
    public void WithoutDataThereIsNothing()
    {
        Assert.Null(Read($"<cx:chartSpace xmlns:cx=\"{Cx}\"><cx:chart/></cx:chartSpace>"));
        Assert.Null(Read(Space("waterfall", [])));
        Assert.NotNull(Read(Space("clusteredColumn", [5, 5, 5], "<cx:binning/>")));
        Assert.Null(NewChartReader.Describe(XmlParser.Parse($"<cx:chartSpace xmlns:cx=\"{Cx}\"/>"), CultureInfo.InvariantCulture));
        // a number of points that is a lie
        var liar = Space("waterfall", [1, 2]).Replace("ptCount=\"2\"", "ptCount=\"2000000000\"");
        Assert.InRange(Read(liar)!.Groups[0].Series[0].Values.Count, 2, 100000);
    }

    // ───────────── on a slide ─────────────

    private static readonly Color Marked = Color.FromRgb(255, 0, 255);

    /// <param name="picture">With the picture PowerPoint leaves for older programs; here it is one bright color.</param>
    private static Func<double, double, Color> Drawn(string space, bool picture)
    {
        const string place = "<a:off x=\"1270000\" y=\"1270000\"/><a:ext cx=\"5080000\" cy=\"2540000\"/>";
        var chart = $"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"10\" name=\"Chart\"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm>{place}</p:xfrm><a:graphic><a:graphicData uri=\"{Cx}\"><cx:chart xmlns:cx=\"{Cx}\" r:id=\"rId77\"/></a:graphicData></a:graphic></p:graphicFrame>";
        var pic = $"<p:pic><p:nvPicPr><p:cNvPr id=\"10\" name=\"Chart\"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed=\"rId78\"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm>{place}</a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr></p:pic>";
        var shape = picture ? $"<mc:AlternateContent xmlns:mc=\"{Namespaces.Mc}\"><mc:Choice xmlns:cx1=\"http://schemas.microsoft.com/office/drawing/2015/9/8/chartex\" Requires=\"cx1\">{chart}</mc:Choice><mc:Fallback>{pic}</mc:Fallback></mc:AlternateContent>" : chart;
        var (package, p) = Deck.Make([shape], more: k =>
        {
            k.SetPart("ppt/charts/chartEx1.xml", System.Text.Encoding.UTF8.GetBytes(space), "application/vnd.ms-office.chartex+xml");
            k.AddRel("ppt/slides/slide1.xml", "http://schemas.microsoft.com/office/2014/relationships/chartEx", "ppt/charts/chartEx1.xml", id: "rId77");
            k.SetPart("ppt/media/image1.png", RenderTests.Png(4, 4, Marked), "image/png");
            k.AddRel("ppt/slides/slide1.xml", "image", "ppt/media/image1.png", id: "rId78");
        });
        var scene = new SlideRenderer(package, new TextLayouter()).Create(p, p.Slides[0], new SceneOptions(SceneUse.Show) { DecodeInPlace = true });
        Assert.Equal(100, Assert.Single(scene.Shapes).Bounds.X, 1.0);
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen())
        {
            dc.DrawRectangle(Brushes.White, null, new Rect(0, 0, 960, 540));
            scene.Draw(dc);
        }
        var bitmap = new RenderTargetBitmap(960, 540, 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(visual);
        var pixels = new byte[960 * 540 * 4];
        bitmap.CopyPixels(pixels, 960 * 4, 0);
        return (x, y) => ((int)y * 960 + (int)x) * 4 is var i ? Color.FromRgb(pixels[i + 2], pixels[i + 1], pixels[i]) : default;
    }

    [Fact]
    public void OnlyWhatIsNotDrawnShowsThePictureOfPowerPoint()
    {
        Assert.Equal(Marked, Drawn(Space("treemap", [4, 2], levels: [["A", "B"]]), true)(300, 200));
        Assert.NotEqual(Marked, Drawn(Space("waterfall", [4, 2], levels: [["A", "B"]]), true)(300, 200));
        // neither: a box with words
        var box = Drawn(Space("treemap", [4, 2], levels: [["A", "B"]]), false);
        Assert.NotEqual(Colors.White, box(110, 110));
        Assert.NotEqual(Marked, box(300, 200));
    }

    [Fact]
    public void ColumnsOfAWaterfallHangWhereTheyBelong()
    {
        // up to 100, on to 160, down to 40, and a total of 40
        var at = Drawn(Space("waterfall", [100, 60, -120, 40], "<cx:subtotals><cx:idx val=\"3\"/></cx:subtotals>", title: "", labels: "", levels: [["a", "b", "c", "d"]]), false);
        // the columns by the first and last row of what is solid and higher than letters
        (int Top, int Bottom)? Solid(int x)
        {
            for (int y = 101, from = 0; y < 300; y++)
                if (at(x, y).G < 190) from = from == 0 ? y : from;
                else if (from > 0 && y - from > 12) return (from, y - 1);
                else from = 0;
            return null;
        }

        var columns = new List<(int Top, int Bottom)>();
        for (var x = 101; x < 500; x++)
            if (Solid(x) is { } column && Solid(x - 1) is null && Solid(x + 3) is not null) columns.Add(Solid(x + 3)!.Value);
        Assert.Equal(4, columns.Count);
        var unit = (columns[0].Bottom - columns[0].Top + 1) / 100.0;
        Assert.Equal(columns[0].Top, columns[1].Bottom + 1, 2.0);
        Assert.Equal(60 * unit, columns[1].Bottom - columns[1].Top + 1, 2.0);
        Assert.Equal(columns[1].Top, columns[2].Top, 1.0);
        Assert.Equal(120 * unit, columns[2].Bottom - columns[2].Top + 1, 2.0);
        Assert.Equal((columns[2].Bottom, columns[0].Bottom), (columns[3].Top - 1, columns[3].Bottom));
    }
}
