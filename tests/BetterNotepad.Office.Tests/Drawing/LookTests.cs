using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Charts;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Tests.Drawing;

/// <summary>Rarer looks as pictures, for the eye; the tests only make sure that something is drawn.</summary>
public class LookTests
{
    private static string Values(string element, params double?[] v) => $"<c:{element}>{ChartBuilder.Numbers(null, v, "General")}</c:{element}>";

    private static string Dates(int first, int count, int step) => $"<c:cat>{ChartBuilder.Numbers(null, [.. Enumerable.Range(0, count).Select(i => (double?)(first + i * step))], "yyyy\\-mm\\-dd")}</c:cat>";

    private static string Ser(int i, string name, string rest) => $"<c:ser><c:idx val=\"{i}\"/><c:order val=\"{i}\"/><c:tx><c:v>{name}</c:v></c:tx>{rest}</c:ser>";

    private static string Axes(string category = "catAx", string more = "", string value = "", string valueMore = "") =>
        $"<c:{category}><c:axId val=\"1\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"b\"/><c:numFmt formatCode=\"General\" sourceLinked=\"1\"/><c:majorTickMark val=\"out\"/><c:tickLblPos val=\"nextTo\"/><c:crossAx val=\"2\"/>{more}</c:{category}>"
        + $"<c:valAx><c:axId val=\"2\"/><c:scaling>{value}<c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"l\"/><c:majorGridlines/><c:numFmt formatCode=\"General\" sourceLinked=\"1\"/><c:majorTickMark val=\"out\"/><c:tickLblPos val=\"nextTo\"/><c:crossAx val=\"1\"/>{(valueMore.Length == 0 ? "<c:crossBetween val=\"between\"/>" : valueMore)}</c:valAx>";

    private static string Chart(string title, string group, string axes, string legend = "<c:legend><c:legendPos val=\"r\"/></c:legend>") =>
        $"<c:chartSpace xmlns:c=\"{Namespaces.C}\" xmlns:a=\"{Namespaces.A}\"><c:roundedCorners val=\"0\"/><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>{title}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val=\"0\"/></c:title><c:plotArea>{group}{axes}</c:plotArea>{legend}</c:chart></c:chartSpace>";

    private const string Ids = "<c:axId val=\"1\"/><c:axId val=\"2\"/>";
    private const string NoLine = "<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>";
    private const string Months = "<c:cat><c:multiLvlStrRef><c:f>S!$A$1:$B$6</c:f><c:multiLvlStrCache><c:ptCount val=\"6\"/><c:lvl><c:pt idx=\"0\"><c:v>sty</c:v></c:pt><c:pt idx=\"1\"><c:v>lut</c:v></c:pt><c:pt idx=\"2\"><c:v>mar</c:v></c:pt><c:pt idx=\"3\"><c:v>kwi</c:v></c:pt><c:pt idx=\"4\"><c:v>maj</c:v></c:pt><c:pt idx=\"5\"><c:v>cze</c:v></c:pt></c:lvl><c:lvl><c:pt idx=\"0\"><c:v>I kwartał</c:v></c:pt><c:pt idx=\"3\"><c:v>II kwartał</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat>";

    /// <summary>Stock, dates, levels, log scale and other charts the sample documents lack.</summary>
    internal static readonly (string Name, string Xml)[] Rare = MakeRare();

    private static (string Name, string Xml)[] MakeRare()
    {
        double?[] open = [44, 46, 43, 48, 50, 47], high = [48, 49, 47, 52, 53, 51], low = [42, 43, 41, 45, 47, 44], close = [46, 43, 46, 51, 48, 50];
        string Line(int i, string name, double?[] v) => Ser(i, name, NoLine + "<c:marker><c:symbol val=\"none\"/></c:marker>" + Dates(45292, 6, 1) + Values("val", v) + "<c:smooth val=\"0\"/>");
        var labels = (string position, string shown) => $"<c:dLbls><c:dLblPos val=\"{position}\"/><c:showLegendKey val=\"0\"/><c:showVal val=\"{(shown.Contains('v') ? 1 : 0)}\"/><c:showCatName val=\"{(shown.Contains('c') ? 1 : 0)}\"/><c:showSerName val=\"0\"/><c:showPercent val=\"{(shown.Contains('p') ? 1 : 0)}\"/><c:showBubbleSize val=\"0\"/></c:dLbls>";
        return
        [
            ("stock", Chart("Giełdowy", "<c:stockChart>" + Line(0, "Otwarcie", open) + Line(1, "Max", high) + Line(2, "Min", low) + Line(3, "Zamknięcie", close) + "<c:hiLowLines/><c:upDownBars><c:gapWidth val=\"150\"/><c:upBars/><c:downBars/></c:upDownBars>" + Ids + "</c:stockChart>", Axes("dateAx"), "")),
            ("dates", Chart("Oś dat z przerwami", "<c:barChart><c:barDir val=\"col\"/><c:grouping val=\"clustered\"/><c:varyColors val=\"0\"/>" + Ser(0, "Ruch", $"<c:cat>{ChartBuilder.Numbers(null, [45292, 45293, 45297, 45300, 45301], "d mmm")}</c:cat>" + Values("val", 3, 5, 2, 6, 4)) + "<c:gapWidth val=\"50\"/>" + Ids + "</c:barChart>", Axes("dateAx"), "")),
            ("months", Chart("Miesiące", "<c:lineChart><c:grouping val=\"standard\"/><c:varyColors val=\"0\"/>" + Ser(0, "Ruch", $"<c:cat>{ChartBuilder.Numbers(null, [.. Enumerable.Range(0, 30).Select(i => (double?)new DateTime(2022, 1, 1).AddMonths(i).ToOADate())], "mmm\\-yy")}</c:cat>" + Values("val", [.. Enumerable.Range(0, 30).Select(i => (double?)(20 + i % 7 * 3))]) + "<c:smooth val=\"0\"/>") + Ids + "</c:lineChart>", Axes("dateAx"), "")),
            ("levels", Chart("Dwa poziomy", "<c:barChart><c:barDir val=\"col\"/><c:grouping val=\"clustered\"/><c:varyColors val=\"0\"/>" + Ser(0, "Zysk", "<c:invertIfNegative val=\"1\"/>" + labels("outEnd", "v") + Months + Values("val", 12, -5, 8, -3, 14, 6)) + Ids + "</c:barChart>", Axes(more: ""))),
            ("pie", Chart("Rozsunięty", "<c:pieChart><c:varyColors val=\"1\"/>" + Ser(0, "Udział", "<c:explosion val=\"12\"/>" + labels("outEnd", "cp") + $"<c:cat>{ChartBuilder.Texts(null, ["Pierwszy", "Drugi", "Trzeci", "Czwarty"])}</c:cat>" + Values("val", 40, 30, 20, 10)) + "<c:firstSliceAng val=\"90\"/></c:pieChart>", "", "")),
            ("log", Chart("Logarytmiczny, trend, błędy", "<c:scatterChart><c:scatterStyle val=\"lineMarker\"/><c:varyColors val=\"0\"/>" + Ser(0, "Pomiar", NoLine + "<c:trendline><c:trendlineType val=\"exp\"/><c:dispRSqr val=\"1\"/><c:dispEq val=\"1\"/></c:trendline><c:errBars><c:errDir val=\"y\"/><c:errBarType val=\"both\"/><c:errValType val=\"percentage\"/><c:noEndCap val=\"0\"/><c:val val=\"30\"/></c:errBars>" + Values("xVal", 1, 2, 3, 4, 5, 6) + Values("yVal", 3, 11, 28, 90, 260, 800) + "<c:smooth val=\"0\"/>") + Ids + "</c:scatterChart>", Axes("valAx", value: "<c:logBase val=\"10\"/>", valueMore: "<c:crossBetween val=\"midCat\"/>"))),
            ("stacked-negative", Chart("Skumulowane ±", "<c:barChart><c:barDir val=\"bar\"/><c:grouping val=\"stacked\"/><c:varyColors val=\"0\"/>" + Ser(0, "A", Months + Values("val", 5, -3, 4, -6, 2, 3)) + Ser(1, "B", Months + Values("val", -2, -4, 3, 2, 6, -1)) + "<c:overlap val=\"100\"/>" + Ids + "</c:barChart>", Axes(more: "").Replace("<c:axPos val=\"b\"/>", "<c:axPos val=\"x\"/>").Replace("<c:axPos val=\"l\"/>", "<c:axPos val=\"b\"/>").Replace("<c:axPos val=\"x\"/>", "<c:axPos val=\"l\"/>"))),
            ("trends", Chart("Trendy", "<c:lineChart><c:grouping val=\"standard\"/><c:varyColors val=\"0\"/>" + Ser(0, "Pomiar", "<c:marker><c:symbol val=\"none\"/></c:marker>" + string.Concat(new[] { "linear", "poly", "movingAvg" }.Select((t, i) => $"<c:trendline><c:spPr><a:ln w=\"12700\"><a:solidFill><a:srgbClr val=\"{new[] { "C00000", "00B050", "7030A0" }[i]}\"/></a:solidFill><a:prstDash val=\"sysDash\"/></a:ln></c:spPr><c:trendlineType val=\"{t}\"/>{(t == "poly" ? "<c:order val=\"3\"/>" : t == "movingAvg" ? "<c:period val=\"3\"/>" : "")}<c:dispRSqr val=\"0\"/><c:dispEq val=\"0\"/></c:trendline>")) + Values("val", 5, 9, 7, 14, 12, 19, 16, 13, 11, 15) + "<c:smooth val=\"0\"/>") + Ids + "</c:lineChart>", Axes())),
        ];
    }

    /// <summary>Crowded category axes, and elements left out: what Word makes of them can only be seen.</summary>
    internal static readonly (string Name, string Xml)[] Crowded = MakeCrowded();

    private static (string Name, string Xml)[] MakeCrowded()
    {
        const string settled = "<c:noMultiLvlLbl val=\"0\"/>";
        string[] months = ["styczeń", "luty", "marzec", "kwiecień", "maj", "czerwiec", "lipiec", "sierpień", "wrzesień", "październik", "listopad", "grudzień"];
        string One(string title, string categories, int n) => Chart(title, "<c:barChart><c:barDir val=\"col\"/><c:grouping val=\"clustered\"/><c:varyColors val=\"0\"/>" + Ser(0, "A", categories + Values("val", [.. Enumerable.Range(0, n).Select(i => (double?)(3 + i % 5))])) + Ids + "</c:barChart>", Axes(more: settled), "")
            .Replace("<c:roundedCorners val=\"0\"/>", "<c:date1904 val=\"0\"/><c:roundedCorners val=\"0\"/>", StringComparison.Ordinal);
        string Names(int n, Func<int, string> name) => $"<c:cat>{ChartBuilder.Texts(null, [.. Enumerable.Range(0, n).Select(name)])}</c:cat>";
        string Days(int n, int step, string format) => $"<c:cat>{ChartBuilder.Numbers(null, [.. Enumerable.Range(0, n).Select(i => (double?)(45292 + i * step))], format)}</c:cat>";
        return
        [
            ("months12", One("12 nazw", Names(12, i => months[i]), 12)),
            ("months24", One("24 nazwy", Names(24, i => months[i % 12]), 24)),
            ("words6", One("6 długich nazw", Names(6, i => "Dział sprzedaży " + months[i]), 6)),
            ("words12", One("12 długich nazw", Names(12, i => "Dział sprzedaży " + months[i]), 12)),
            ("long12", One("12 długich słów", Names(12, i => "Konstantynopolitańczyk" + i), 12)),
            ("names40", One("40 nazw", Names(40, i => "Kategoria " + (i + 1)), 40)),
            ("numbers40", One("40 liczb", Names(40, i => (i + 1).ToString(System.Globalization.CultureInfo.InvariantCulture)), 40)),
            ("numbers100", One("100 liczb", Names(100, i => (i + 1).ToString(System.Globalization.CultureInfo.InvariantCulture)), 100)),
            ("dates20", One("20 dat w osi nazw", Days(20, 1, "yyyy\\-mm\\-dd"), 20)),
            ("dates60", One("60 dni", Days(60, 1, "d mmm"), 60).Replace("c:catAx", "c:dateAx", StringComparison.Ordinal).Replace(settled, "", StringComparison.Ordinal)),
            // one series without a title, smoothing not mentioned, corners not mentioned
            ("silent", Chart("", "<c:lineChart><c:grouping val=\"standard\"/>" + Ser(0, "Jedyna seria", Values("val", 5, 3, 4, 6, 2, 3)) + Ids + "</c:lineChart>", Axes(), "").Replace("<c:roundedCorners val=\"0\"/>", "", StringComparison.Ordinal) is var s ? s[..s.IndexOf("<c:title>", StringComparison.Ordinal)] + s[(s.IndexOf("</c:title>", StringComparison.Ordinal) + 10)..] : ""),
            ("silent-bars", Chart("Bez c:delete i c:varyColors", "<c:barChart><c:barDir val=\"col\"/>" + Ser(0, "Jedyna seria", Values("val", 5, 3, 4)) + Ids + "</c:barChart>", Axes().Replace("<c:delete val=\"0\"/>", "", StringComparison.Ordinal), "")),
        ];
    }

    [Fact]
    public void Rare_charts()
    {
        (string Name, string Xml)[] charts =
        [
            .. Rare, .. Crowded,
            ("bare", Chart("Bez żadnych ustawień", "<c:lineChart>" + Ser(0, "A", Values("val", 5, 3, 4, 6, 2, 3)) + Ids + "</c:lineChart>", "<c:catAx><c:axId val=\"1\"/><c:axPos val=\"b\"/><c:crossAx val=\"2\"/></c:catAx><c:valAx><c:axId val=\"2\"/><c:axPos val=\"l\"/><c:crossAx val=\"1\"/></c:valAx>")),
        ];
        foreach (var (name, xml) in charts) Samples.Save(new ChartPiece(ChartReader.Read(XmlParser.Parse(xml)), new Size(360, 216), Theme.Default), Path.Combine(Samples.OutputDir, $"rare-{name}.png"));
    }

    [Fact]
    public void Fills_and_lines()
    {
        const int width = 1200, height = 420;
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen())
        {
            dc.DrawRectangle(Brushes.White, null, new Rect(0, 0, width, height));
            Rgba red = new(0xFFC00000), blue = new(0xFF4472C4), yellow = new(0xFFFFC000);
            (double, Rgba)[] stops = [(0, red), (0.5, yellow), (1, blue)];
            var x = 10.0;
            foreach (var g in new[] { new GradientFill(stops, GradientKind.Linear, 0, false, default), new(stops, GradientKind.Linear, 45, false, default), new(stops, GradientKind.Linear, 45, true, default), new(stops, GradientKind.Linear, 90, false, default), new(stops, GradientKind.Circle, 0, false, new BoxD(0.5, 0.5, 0.5, 0.5)), new(stops, GradientKind.Rectangle, 0, false, new BoxD(0.5, 0.5, 0.5, 0.5)), new(stops, GradientKind.Rectangle, 0, false, new BoxD(0, 0, 0, 0)) })
            {
                var box = new Rect(x, 10, 150, 80);
                dc.DrawRectangle(Paint.Brush(g, box), null, box);
                x += 165;
            }
            (x, var y) = (10.0, 105.0);
            foreach (var name in "pct5 pct10 pct20 pct25 pct50 pct75 pct90 horz vert ltHorz ltVert dkHorz dkVert narHorz narVert cross dnDiag upDiag ltDnDiag ltUpDiag dkDnDiag dkUpDiag wdDnDiag wdUpDiag diagCross smCheck lgCheck smGrid lgGrid dotGrid horzBrick diagBrick weave plaid sphere zigZag wave trellis shingle divot solidDmnd openDmnd dotDmnd smConfetti".Split(' '))
            {
                dc.DrawRectangle(Paint.Brush(new PatternFill(name, blue, Rgba.White), default), null, new Rect(x, y, 48, 36));
                if ((x += 53) > width - 50) (x, y) = (10, y + 42);
            }
            y += 55;
            foreach (var dash in new[] { "solid", "dot", "dash", "lgDash", "dashDot", "lgDashDotDot", "sysDash", "sysDot" })
            {
                var line = new LineLook(new SolidFill(blue), 3) { Dash = ShapeLook.PresetDash(dash), Head = new ArrowHead(ArrowKind.Oval, 1, 1), Tail = new ArrowHead(dash switch { "solid" => ArrowKind.Triangle, "dot" => ArrowKind.Stealth, "dash" => ArrowKind.Open, _ => ArrowKind.Diamond }, 1, 2) };
                Paint.DrawWithHeads(dc, [new PathStep('M', 20, y), new PathStep('L', 420, y)], line, Paint.Pen(line, default)!);
                y += 15;
            }
            var shape = PresetShapes.Get("roundRect")!.Compute(120, 70).Paths[0].ToGeometry();
            x = 470;
            foreach (var shadow in new[] { new ShadowLook(Rgba.From(100, 0, 0, 0), 4, 3, 45), new(Rgba.From(160, 0, 0, 0), 10, 4, 90), new(Rgba.From(128, 0, 0, 0), 0, 5, 0) })
            {
                dc.PushTransform(new TranslateTransform(x, 270));
                Paint.DrawShadow(dc, shape, shadow, new Rect(0, 0, 120, 70), 0);
                dc.DrawGeometry(Paint.Solid(yellow), null, shape);
                dc.Pop();
                x += 170;
            }
        }
        Samples.Save(visual, Path.Combine(Samples.OutputDir, "fills.png"), width, height);
    }
}
