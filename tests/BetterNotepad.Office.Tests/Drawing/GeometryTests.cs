using System.Globalization;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Wpf.Fonts;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Tests.Drawing;

public class GeometryTests
{
    /// <summary>Every name of ST_ShapeType.</summary>
    public static readonly string[] AllPresets =
        """
        line lineInv triangle rtTriangle rect diamond parallelogram trapezoid nonIsoscelesTrapezoid pentagon hexagon heptagon octagon decagon dodecagon star4 star5 star6 star7 star8 star10 star12 star16 star24 star32
        roundRect round1Rect round2SameRect round2DiagRect snipRoundRect snip1Rect snip2SameRect snip2DiagRect plaque ellipse teardrop homePlate chevron pieWedge pie blockArc donut noSmoking rightArrow leftArrow upArrow downArrow
        stripedRightArrow notchedRightArrow bentUpArrow leftRightArrow upDownArrow leftUpArrow leftRightUpArrow quadArrow leftArrowCallout rightArrowCallout upArrowCallout downArrowCallout leftRightArrowCallout upDownArrowCallout
        quadArrowCallout bentArrow uturnArrow circularArrow leftCircularArrow leftRightCircularArrow curvedRightArrow curvedLeftArrow curvedUpArrow curvedDownArrow swooshArrow cube can lightningBolt heart sun moon smileyFace
        irregularSeal1 irregularSeal2 foldedCorner bevel frame halfFrame corner diagStripe chord arc leftBracket rightBracket leftBrace rightBrace bracketPair bracePair straightConnector1 bentConnector2 bentConnector3 bentConnector4
        bentConnector5 curvedConnector2 curvedConnector3 curvedConnector4 curvedConnector5 callout1 callout2 callout3 accentCallout1 accentCallout2 accentCallout3 borderCallout1 borderCallout2 borderCallout3 accentBorderCallout1
        accentBorderCallout2 accentBorderCallout3 wedgeRectCallout wedgeRoundRectCallout wedgeEllipseCallout cloudCallout cloud ribbon ribbon2 ellipseRibbon ellipseRibbon2 leftRightRibbon verticalScroll horizontalScroll wave doubleWave
        plus flowChartProcess flowChartDecision flowChartInputOutput flowChartPredefinedProcess flowChartInternalStorage flowChartDocument flowChartMultidocument flowChartTerminator flowChartPreparation flowChartManualInput
        flowChartManualOperation flowChartConnector flowChartPunchedCard flowChartPunchedTape flowChartSummingJunction flowChartOr flowChartCollate flowChartSort flowChartExtract flowChartMerge flowChartOfflineStorage
        flowChartOnlineStorage flowChartMagneticTape flowChartMagneticDisk flowChartMagneticDrum flowChartDisplay flowChartDelay flowChartAlternateProcess flowChartOffpageConnector actionButtonBlank actionButtonHome actionButtonHelp
        actionButtonInformation actionButtonForwardNext actionButtonBackPrevious actionButtonEnd actionButtonBeginning actionButtonReturn actionButtonDocument actionButtonSound actionButtonMovie gear6 gear9 funnel mathPlus mathMinus
        mathMultiply mathDivide mathEqual mathNotEqual cornerTabs squareTabs plaqueTabs chartX chartStar chartPlus
        """.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);

    [Fact]
    public void Every_preset_has_an_outline_near_its_box()
    {
        foreach (var name in AllPresets)
        {
            var g = PresetShapes.Get(name);
            Assert.True(g is not null, name);
            foreach (var (w, h) in new[] { (100.0, 60.0), (40, 120), (0, 50), (1, 1) })
            {
                var o = g.Compute(w, h);
                Assert.True(o.Paths.Count > 0 && o.Paths.Any(p => p.Steps.Count > 1), name);
                foreach (var s in o.Paths.SelectMany(p => p.Steps))
                    foreach (var v in new[] { s.X1, s.Y1, s.X2, s.Y2, s.X3, s.Y3 }) Assert.True(double.IsFinite(v), name);
                if (w < 40 || name == "mathNotEqual") continue;
                // callouts point outside, curves have control points outside; ends stay within a margin
                if ((name.Contains("Callout", StringComparison.Ordinal) || name.Contains("callout", StringComparison.Ordinal)) && !name.Contains("Arrow", StringComparison.Ordinal)) continue;
                foreach (var s in o.Paths.SelectMany(p => p.Steps).Where(s => s.Kind != 'Z'))
                {
                    Assert.True(s.End.X >= -0.12 * w && s.End.X <= 1.12 * w, $"{name} {w}x{h}: {s}");
                    Assert.True(s.End.Y >= -0.12 * h && s.End.Y <= 1.12 * h, $"{name} {w}x{h}: {s}");
                }
            }
        }
    }

    [Fact]
    public void Formulas_follow_the_standard()
    {
        Assert.Equal(6, GuideValues.Apply("*/", 4, 3, 2));
        Assert.Equal(5, GuideValues.Apply("+-", 4, 3, 2));
        Assert.Equal(3.5, GuideValues.Apply("+/", 4, 3, 2));
        Assert.Equal(3, GuideValues.Apply("?:", 1, 3, 2));
        Assert.Equal(2, GuideValues.Apply("?:", 0, 3, 2));
        Assert.Equal(3, GuideValues.Apply("pin", 3, 1, 9));
        Assert.Equal(9, GuideValues.Apply("pin", 3, 12, 9));
        Assert.Equal(5, GuideValues.Apply("mod", 3, 4, 0));
        Assert.Equal(50, GuideValues.Apply("sin", 100, 1800000, 0), 9);
        Assert.Equal(50, GuideValues.Apply("cos", 100, 3600000, 0), 9);
        Assert.Equal(2700000, GuideValues.Apply("at2", 7, 7, 0), 6);
        Assert.Equal(60, GuideValues.Apply("cat2", 100, 3, 4), 9);
        Assert.Equal(80, GuideValues.Apply("sat2", 100, 3, 4), 9);
        Assert.Equal(0, GuideValues.Apply("*/", 4, 3, 0));
    }

    [Fact]
    public void Built_in_values_come_from_the_size()
    {
        var g = new GuideValues(200, 100);
        Assert.Equal(200, g["r"]);
        Assert.Equal(100, g["ss"]);
        Assert.Equal(200, g["ls"]);
        Assert.Equal(25, g["wd8"]);
        Assert.Equal(100.0 / 12, g["hd12"], 9);
        Assert.Equal(100.0 / 32, g["ssd32"], 9);
        Assert.Equal(16200000, g["3cd4"]);
        Assert.Equal(-7.5, g["-7.5"]);
    }

    [Fact]
    public void Arcs_use_the_angle_seen_from_the_middle()
    {
        // a quarter turn from the left end of a flat ellipse ends exactly at its top
        var pen = new PathPen(1, 1);
        pen.Move(0, 30);
        pen.Arc(100, 30, 10800000, 5400000);
        Assert.Equal(100, pen.At.X, 6);
        Assert.Equal(0, pen.At.Y, 6);
        // 45 degrees on a flat ellipse: the point where the diagonal cuts it, not the middle of the arc
        pen = new PathPen(1, 1);
        pen.Move(200, 30);
        pen.Arc(100, 30, 0, 2700000);
        Assert.Equal(pen.At.X - 100, pen.At.Y - 30, 6);
        // a whole turn comes back
        pen = new PathPen(1, 1);
        pen.Move(10, 10);
        pen.Arc(5, 7, 2700000, 21600000);
        Assert.Equal(10, pen.At.X, 6);
        Assert.Equal(10, pen.At.Y, 6);
    }

    [Fact]
    public void Adjust_values_change_the_shape()
    {
        var g = PresetShapes.Get("roundRect")!;
        var o = g.Compute(100, 50, new Dictionary<string, double> { ["adj"] = 50000 });
        Assert.Equal(25, o.Paths[0].Steps[0].Y1, 6);
        Assert.Equal(50 * 0.16667, g.Compute(100, 50).Paths[0].Steps[0].Y1, 1e-6);
        Assert.Equal(25 * 0.29289, o.Text.Left, 3);
    }

    [Fact]
    public void Custom_geometry_scales_its_own_coordinates()
    {
        var e = XmlParser.Parse($"""
            <a:custGeom xmlns:a="{Namespaces.A}"><a:avLst/><a:gdLst><a:gd name="mid" fmla="*/ w 1 2"/></a:gdLst><a:rect l="0" t="0" r="r" b="mid"/>
            <a:pathLst><a:path w="10" h="20" fill="darken"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="10" y="20"/></a:lnTo><a:quadBezTo><a:pt x="5" y="20"/><a:pt x="0" y="10"/></a:quadBezTo><a:close/></a:path></a:pathLst></a:custGeom>
            """);
        var o = ShapeGeometry.FromCustom(e).Compute(100, 100);
        Assert.Equal(PathShade.Darken, o.Paths[0].Shade);
        Assert.Equal((100.0, 100.0), o.Paths[0].Steps[1].End);
        Assert.Equal((0.0, 50.0), o.Paths[0].Steps[2].End);
        Assert.Equal(50, o.Text.Bottom, 6);
    }

    [Fact]
    public void Vml_paths_read_their_short_forms()
    {
        var o = Vml.Outline("m,l,21600r21600,l21600,xe", [], [], (21600, 21600), (0, 0), 100, 50);
        Assert.Equal("M0,0 L0,50 L100,50 L100,0 Z", Text(o.Paths[0]));
        // the picture frame of Word: formulas with the line width
        o = Vml.Outline("m@4@5l@4@11@9@11@9@5xe", ["if lineDrawn pixelLineWidth 0", "sum @0 1 0", "sum 0 0 @1", "prod @2 1 2", "val 0", "val 0", "val 0", "val 0", "val 0", "val 21600", "val 0", "val 21600"], [], (21600, 21600), (0, 0), 100, 50);
        Assert.Equal("M0,0 L0,50 L100,50 L100,0 Z", Text(o.Paths[0]));
        // quarter ellipses
        o = Vml.Outline("m10800,qx,10800,10800,21600,21600,10800,10800,xe", [], [], (21600, 21600), (0, 0), 216, 216);
        Assert.Equal(6, o.Paths[0].Steps.Count);
        Assert.Equal((0.0, 108.0), o.Paths[0].Steps[1].End);

        static string Text(OutlinePath p) => string.Join(' ', p.Steps.Select(s => s.Kind == 'Z' ? "Z" : string.Create(CultureInfo.InvariantCulture, $"{s.Kind}{s.End.X:0.##},{s.End.Y:0.##}")));
    }

    [Fact]
    public void Vml_values()
    {
        Assert.Equal(72, Vml.Length("1in"));
        Assert.Equal(1, Vml.Length("12700"));
        Assert.Equal(0.5, Vml.Fraction("32768f"));
        Assert.Equal("4472C4", Vml.Color("#4472c4 [3204]")!.Value.Hex);
        Assert.Equal("AABBCC", Vml.Color("#abc")!.Value.Hex);
        Assert.Equal("2F4F87", Vml.Color("fill darken(176)", new Rgba(0xFF4472C4))!.Value.Hex);
        Assert.Equal(45, Vml.Angle("2949120fd"));
    }

    /// <summary>All presets on one picture, to be looked at.</summary>
    [Fact]
    public void Gallery()
    {
        const int columns = 17;
        var visual = new DrawingVisual();
        Brush text = Paint.Solid(Rgba.Black);
        double cw = 104, ch = 84;
        int width = (int)(columns * cw), height = (int)(Math.Ceiling(AllPresets.Length / (double)columns) * ch);
        using (var dc = visual.RenderOpen())
        {
            dc.DrawRectangle(Brushes.White, null, new Rect(0, 0, width, height));
            var fill = new SolidFill(new Rgba(0xFF4472C4));
            var line = new LineLook(new SolidFill(new Rgba(0xFF1F3763)), 1);
            for (var i = 0; i < AllPresets.Length; i++)
            {
                double x = i % columns * cw + 14, y = i / columns * ch + 16, w = 72, h = 48;
                dc.PushTransform(new TranslateTransform(x, y));
                var o = PresetShapes.Get(AllPresets[i])!.Compute(w, h);
                foreach (var p in o.Paths) dc.DrawGeometry(p.Shade == PathShade.None ? null : Paint.Brush(fill, new Rect(0, 0, w, h), p.Shade), p.Stroke ? Paint.Pen(line, default) : null, p.ToGeometry());
                dc.DrawRectangle(null, new Pen(Brushes.Orange, 0.5), new Rect(o.Text.Left, o.Text.Top, Math.Max(o.Text.Width, 0), Math.Max(o.Text.Height, 0)));
                TextLine.Of(AllPresets[i], FontLibrary.Get("Segoe UI"), 8, text).Fitted(cw - 4).Draw(dc, -10, h + 16);
                dc.Pop();
            }
        }
        Samples.Save(visual, Path.Combine(Samples.OutputDir, "gallery.png"), width, height);
    }
}
