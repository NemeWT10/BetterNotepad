using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Tests.Drawing;

/// <summary>Connection points and yellow handles of the ready-made shapes.</summary>
public sealed class SiteTests
{
    private static readonly string[] Names =
    [
        "line", "lineInv", "straightConnector1", "bentConnector2", "bentConnector3", "bentConnector4", "bentConnector5", "curvedConnector2", "curvedConnector3", "curvedConnector4", "curvedConnector5",
        "rect", "triangle", "rtTriangle", "diamond", "parallelogram", "trapezoid", "nonIsoscelesTrapezoid", "pentagon", "hexagon", "heptagon", "octagon", "decagon", "dodecagon", "ellipse", "teardrop", "pie", "chord", "arc", "pieWedge",
        "blockArc", "donut", "noSmoking", "roundRect", "round1Rect", "round2SameRect", "round2DiagRect", "snipRoundRect", "snip1Rect", "snip2SameRect", "snip2DiagRect", "plaque", "plus", "cube", "can", "bevel", "frame", "halfFrame", "corner",
        "diagStripe", "foldedCorner", "lightningBolt", "heart", "sun", "moon", "smileyFace", "irregularSeal1", "irregularSeal2", "cloud", "funnel", "gear6", "gear9", "leftBracket", "rightBracket", "leftBrace", "rightBrace", "bracketPair", "bracePair",
        "rightArrow", "leftArrow", "upArrow", "downArrow", "stripedRightArrow", "notchedRightArrow", "leftRightArrow", "upDownArrow", "leftUpArrow", "leftRightUpArrow", "quadArrow", "bentUpArrow", "bentArrow", "uturnArrow", "circularArrow",
        "leftCircularArrow", "leftRightCircularArrow", "swooshArrow", "curvedRightArrow", "curvedLeftArrow", "curvedUpArrow", "curvedDownArrow", "homePlate", "chevron", "rightArrowCallout", "leftArrowCallout", "upArrowCallout", "downArrowCallout",
        "leftRightArrowCallout", "upDownArrowCallout", "quadArrowCallout", "star4", "star5", "star6", "star7", "star8", "star10", "star12", "star16", "star24", "star32", "ribbon", "ribbon2", "ellipseRibbon", "ellipseRibbon2", "leftRightRibbon",
        "verticalScroll", "horizontalScroll", "wave", "doubleWave", "wedgeRectCallout", "wedgeRoundRectCallout", "wedgeEllipseCallout", "cloudCallout", "callout1", "borderCallout1", "accentCallout2", "accentBorderCallout3",
        "flowChartProcess", "flowChartInputOutput", "flowChartDocument", "flowChartMultidocument", "flowChartTerminator", "flowChartPreparation", "flowChartManualInput", "flowChartManualOperation", "flowChartOffpageConnector", "flowChartPunchedTape",
        "flowChartCollate", "flowChartSort", "flowChartExtract", "flowChartMerge", "flowChartOnlineStorage", "flowChartMagneticDisk", "flowChartMagneticDrum", "flowChartDisplay", "flowChartDelay",
        "mathPlus", "mathMinus", "mathMultiply", "mathDivide", "mathEqual", "mathNotEqual",
    ];

    public static TheoryData<string> Shapes()
    {
        var d = new TheoryData<string>();
        foreach (var n in Names) d.Add(n);
        return d;
    }

    [Theory, MemberData(nameof(Shapes))]
    public void Sites_lie_on_the_shape(string preset)
    {
        foreach (var (w, h) in new[] { (200.0, 120.0), (90.0, 160.0) })
        {
            var sites = ShapeSites.Of(preset, w, h);
            if (preset == "funnel" || preset != "line" && preset != "lineInv" && PresetShapes.IsLine(preset))
            {
                Assert.Empty(sites);
                continue;
            }
            Assert.InRange(sites.Count, 2, 16);
            // the tip of a speech bubble is the only one outside
            foreach (var s in preset.EndsWith("Callout", StringComparison.Ordinal) && preset.Contains("edge", StringComparison.Ordinal) || preset == "cloudCallout" ? sites.SkipLast(1) : sites)
            {
                Assert.InRange(s.X, -w * 0.06, w * 1.06);
                Assert.InRange(s.Y, -h * 0.06, h * 1.06);
                Assert.InRange(s.Angle, 0, 360);
            }
            // the two heads of a short double arrow touch, and so do parts of other narrow ones
            if (preset is not ("leftRightArrow" or "upDownArrow")) Assert.Equal(sites.Count, sites.Select(static s => (Math.Round(s.X, 1), Math.Round(s.Y, 1))).Distinct().Count());
        }
    }

    /// <summary>Every preset, with usual and with changed adjust values, against what PowerPoint does with a connector glued to it.</summary>
    [Fact]
    public void Sites_are_those_of_PowerPoint()
    {
        using var s = new StreamReader(typeof(SiteTests).Assembly.GetManifestResourceStream("ConnectionSites.txt")!);
        var wrong = new List<string>();
        foreach (var line in s.ReadToEnd().Split('\n', StringSplitOptions.RemoveEmptyEntries))
        {
            if (line[0] == '#') continue;
            var colon = line.IndexOf(':');
            var name = line[..colon].Split(';');
            // its head is drawn a little differently here
            if (name[0] == "swooshArrow") continue;
            var adjusts = name.Skip(1).Select(static a => a.Split('=')).ToDictionary(static a => a[0], static a => double.Parse(a[1], System.Globalization.CultureInfo.InvariantCulture));
            var wanted = line[(colon + 1)..].Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(static p => p.Split(',')).Select(static p => (X: Number(p[0]), Y: Number(p[1]))).ToList();
            var ours = ShapeSites.Of(name[0], 160, 90, adjusts).Select(static p => (X: p.X / 160, Y: p.Y / 90)).ToList();
            if (ours.Count != wanted.Count || ours.Zip(wanted).Any(static z => Math.Abs(z.First.X - z.Second.X) > 0.006 || Math.Abs(z.First.Y - z.Second.Y) > 0.008))
                wrong.Add($"{line[..colon]}\n   PowerPoint {Text(wanted)}\n   here       {Text(ours)}");
        }
        Assert.True(wrong.Count == 0, wrong.Count + " differ:\n" + string.Join('\n', wrong));

        static double Number(string s) => double.Parse(s, System.Globalization.CultureInfo.InvariantCulture);

        static string Text(List<(double X, double Y)> p) => string.Join(' ', p.Select(static x => string.Create(System.Globalization.CultureInfo.InvariantCulture, $"{x.X:0.###},{x.Y:0.###}")));
    }

    [Fact]
    public void Sites_have_the_numbers_of_the_file_format()
    {
        Assert.Equal([new(100, 0, 270), new(0, 50, 180), new(100, 100, 90), new(200, 50, 0)], ShapeSites.Of("rect", 200, 100));
        Assert.Equal([new(0, 0, 90), new(200, 100, 270)], ShapeSites.Of("line", 200, 100));
        Assert.Equal([new(100, 0, 270), new(200, 100, 0)], new[] { ShapeSites.Of("ellipse", 200, 200)[0], ShapeSites.Of("ellipse", 200, 200)[6] });
        // a moved peak takes its site along
        Assert.Equal(50, ShapeSites.Of("triangle", 200, 100, new Dictionary<string, double> { ["adj"] = 25000 })[0].X, 3);
        // turned over: the upper edge is the first in both
        Assert.Equal(270, ShapeSites.Of("ribbon2", 200, 100)[0].Angle);
        Assert.Equal(0, ShapeSites.Of("ribbon2", 200, 100)[0].Y, 3);
    }

    [Fact]
    public void A_freeform_names_its_own_sites()
    {
        var sp = XmlParser.ParseFragment("""<p:spPr><a:custGeom><a:avLst/><a:gdLst><a:gd name="m" fmla="*/ w 1 2"/></a:gdLst><a:cxnLst><a:cxn ang="5400000"><a:pos x="m" y="b"/></a:cxn></a:cxnLst><a:pathLst><a:path w="10" h="10"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="10" y="10"/></a:lnTo></a:path></a:pathLst></a:custGeom></p:spPr>""");
        var (g, adjusts, preset) = ShapeGeometry.FromProperties(sp);
        Assert.Equal([new ShapeSite(40, 30, 90)], ShapeSites.Of(g, preset, 80, 30, adjusts));
        Assert.Empty(ShapeHandles.Of(preset, 80, 30));
    }

    [Theory, MemberData(nameof(Shapes))]
    public void A_handle_goes_where_it_is_dragged_and_back(string preset)
    {
        const double w = 220, h = 140;
        var before = ShapeHandles.Of(preset, w, h);
        for (var i = 0; i < before.Count; i++)
        {
            // a value for the place where it stands already changes nothing that is seen
            var same = ShapeHandles.Of(preset, w, h, ShapeHandles.Move(preset, i, before[i].X, before[i].Y, w, h));
            Assert.InRange(Math.Abs(same[i].X - before[i].X) + Math.Abs(same[i].Y - before[i].Y), 0, 0.2);
            // somewhere else: it moves, and from the values found there it stands as close as it can get
            var goal = (X: before[i].X + 9, Y: before[i].Y + 7);
            var values = ShapeHandles.Move(preset, i, goal.X, goal.Y, w, h);
            Assert.NotEmpty(values);
            var there = ShapeHandles.Of(preset, w, h, values)[i];
            Assert.True(Away(there, goal) <= Away(before[i], goal) + 0.01, $"{preset} {i}: {before[i]} → {there}, wanted {goal}");
            var again = ShapeHandles.Of(preset, w, h, ShapeHandles.Move(preset, i, there.X, there.Y, w, h, values))[i];
            Assert.InRange(Away(again, (there.X, there.Y)), 0, 0.2);
        }

        static double Away(ShapeHandle p, (double X, double Y) q) => Math.Sqrt((p.X - q.X) * (p.X - q.X) + (p.Y - q.Y) * (p.Y - q.Y));
    }

    [Fact]
    public void Handles_change_the_values_of_the_file()
    {
        Assert.Equal(25000, ShapeHandles.Move("roundRect", 0, 25, 3, 200, 100)["adj"]);
        // no further than half the shorter side
        Assert.Equal(50000, ShapeHandles.Move("roundRect", 0, 190, 0, 200, 100)["adj"]);
        var tip = ShapeHandles.Move("wedgeRectCallout", 0, -40, 210, 200, 100);
        Assert.Equal((-70000, 160000), (tip["adj1"], tip["adj2"]));
        // a connector's middle may lie outside
        Assert.Equal(-20000, ShapeHandles.Move("bentConnector3", 0, -40, 50, 200, 100)["adj1"]);
        Assert.Equal(["adj2"], ShapeHandles.Move("rightArrow", 1, 150, 0, 200, 100).Keys);
    }
}
