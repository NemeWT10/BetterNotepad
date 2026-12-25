using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument;
using BetterNotepad.OpenDocument.Common;
using Xunit;

namespace BetterNotepad.Office.Tests.OpenDocument;

/// <summary>Shapes of Office written as OpenDocument and read again.</summary>
public class ShapeWritingTests
{
    private static OdfDrawing Drawing(string geometry, OdfBox box, string text = "")
    {
        var (g, adjusts, preset) = ShapeGeometry.FromProperties(XmlParser.ParseFragment($"<a:spPr xmlns:a=\"{Namespaces.A}\">{geometry}</a:spPr>"));
        return new OdfDrawing { Box = box, Geometry = g, Adjusts = adjusts, Preset = preset, Text = text };
    }

    private static OdfShape Around(string element, string styles = "", string automatic = "")
    {
        var package = ShapeReadingTests.Flat(element, styles, automatic);
        var shapes = new OdfShapes(package.Document, new OdfStyles(package.Document), new OdfPictures(OfficePackage.CreateEmpty(), "ppt/media/"), new OdfLosses());
        return Assert.Single(shapes.ReadAll(package.Document.Body!.Child("draw:page")!, OdfScope.Content, "ppt/slides/slide1.xml"));
    }

    private static string Prst(string name, params (string, int)[] adjusts) => $"<a:prstGeom prst=\"{name}\"><a:avLst>{string.Concat(adjusts.Select(a => $"<a:gd name=\"{a.Item1}\" fmla=\"val {a.Item2}\"/>"))}</a:avLst></a:prstGeom>";

    private static readonly string[] Names = ["rect", "ellipse", "roundRect", "chevron", "rightArrow", "cube", "can", "star5", "cloud", "wedgeRectCallout", "smileyFace", "flowChartDocument", "gear6", "mathPlus", "bracePair", "curvedLeftArrow", "horizontalScroll", "actionButtonBackPrevious", "arc", "blockArc"];

    public static TheoryData<string> Presets() => [.. Names];

    [Theory]
    [MemberData(nameof(Presets))]
    public void Every_preset_comes_back_under_its_name(string name)
    {
        var box = new OdfBox(1000000, 2000000, 3000000, 1500000);
        var s = Around(OdfShapeWriter.Write(Drawing(Prst(name), box)));
        Assert.Contains($"prst=\"{name}\"", s.Geometry);
        Assert.InRange(s.Box.X - box.X, -400, 400);
        Assert.InRange(s.Box.Width - box.Width, -400, 400);
    }

    [Fact]
    public void The_path_of_a_preset_shows_the_same_to_programs_that_do_not_know_its_name()
    {
        foreach (var name in Names)
        {
            var d = Drawing(Prst(name), new OdfBox(0, 0, 3000000, 1500000));
            var xml = System.Text.RegularExpressions.Regex.Replace(OdfShapeWriter.Geometry(d), " draw:type=\"[^\"]*\"", "");
            var g = OdfXml.Parse($"<a{OdfXml.AllNamespaces}>{xml}</a>").Root.Children[0];
            var outline = OdfGeometry.Compute(g, d.Box.WidthPt, d.Box.HeightPt);
            Assert.True(OdfPaths.Same(outline.Paths, d.Geometry.Compute(d.Box.WidthPt, d.Box.HeightPt).Paths, 0.5), name);
        }
    }

    [Theory]
    [InlineData(30, false, false)]
    [InlineData(200, true, false)]
    [InlineData(0, true, true)]
    [InlineData(315, false, true)]
    public void Turned_and_mirrored_shapes_stay_where_they_are(double turn, bool flipH, bool flipV)
    {
        var box = new OdfBox(1000000, 2000000, 3000000, 1500000, turn, flipH, flipV);
        var d = Drawing(Prst("rightArrow", ("adj1", 40000), ("adj2", 60000)), box);
        var written = OdfShapeWriter.Write(d);
        // which of the two comes first is no question when only one of them is said
        if (turn != 0) Assert.DoesNotContain("draw:mirror", written);
        var s = Around(written);
        Assert.Equal(turn, s.Box.Rotation, 2);
        Assert.InRange(s.Box.X - box.X, -500, 500);
        Assert.InRange(s.Box.Y - box.Y, -500, 500);
        if (turn == 0 || !(flipH || flipV)) Assert.Contains("name=\"adj2\" fmla=\"val 60000\"", s.Geometry);
        // every corner of the arrow is where it was on the slide
        var geometry = ShapeGeometry.FromProperties(XmlParser.ParseFragment($"<p:spPr>{s.Geometry}</p:spPr>"));
        var now = Corners(geometry.Geometry.Compute(s.Box.WidthPt, s.Box.HeightPt, geometry.Adjusts), s.Box);
        Assert.All(Corners(d.Geometry.Compute(box.WidthPt, box.HeightPt, d.Adjusts), box), c => Assert.Contains(now, n => Math.Abs(n.X - c.X) + Math.Abs(n.Y - c.Y) < 0.3));

        static List<(double X, double Y)> Corners(ShapeOutline outline, OdfBox b)
        {
            double w = b.WidthPt, h = b.HeightPt, a = b.Rotation * Math.PI / 180;
            return [.. outline.Paths.SelectMany(static p => p.Steps).Where(static x => x.Kind != 'Z').Select(x =>
            {
                double px = (b.FlipH ? w - x.End.X : x.End.X) - w / 2, py = (b.FlipV ? h - x.End.Y : x.End.Y) - h / 2;
                return (px * Math.Cos(a) - py * Math.Sin(a), px * Math.Sin(a) + py * Math.Cos(a));
            })];
        }
    }

    [Theory]
    [InlineData("straightConnector1", 0, false, false)]
    [InlineData("bentConnector3", 0, false, true)]
    [InlineData("bentConnector3", 90, false, false)]
    [InlineData("bentConnector3", 270, true, false)]
    [InlineData("bentConnector2", 0, true, false)]
    public void Connectors_go_the_same_way(string preset, double turn, bool flipH, bool flipV)
    {
        var box = new OdfBox(3000000, 2000000, 2400000, 1200000, turn, flipH, flipV);
        var d = Drawing(preset == "bentConnector3" ? Prst(preset, ("adj1", 30000)) : Prst(preset), box) with { Id = "" };
        var s = Around(OdfShapeWriter.Write(d, " draw:start-shape=\"none\""));
        var (g, adjusts, name) = ShapeGeometry.FromProperties(XmlParser.ParseFragment($"<a:spPr>{s.Geometry}</a:spPr>"));
        Assert.Equal(preset, name);
        // the same points on the page, whatever way they are turned
        var was = Ends(d);
        var now = Ends(d with { Box = s.Box, Geometry = g, Adjusts = adjusts });
        Assert.Equal(was.Count, now.Count);
        foreach (var (a, b) in was.Zip(now))
        {
            Assert.Equal(a.X, b.X, 0.2);
            Assert.Equal(a.Y, b.Y, 0.2);
        }

        static List<(double X, double Y)> Ends(OdfDrawing d)
        {
            double w = d.Box.WidthPt, h = d.Box.HeightPt, a = d.Box.Rotation * Math.PI / 180;
            return [.. d.Geometry.Compute(w, h, d.Adjusts).Paths[0].Steps.Select(s =>
            {
                double x = (d.Box.FlipH ? w - s.X1 : s.X1) - w / 2, y = (d.Box.FlipV ? h - s.Y1 : s.Y1) - h / 2;
                return (d.Box.X / 12700.0 + w / 2 + x * Math.Cos(a) - y * Math.Sin(a), d.Box.Y / 12700.0 + h / 2 + x * Math.Sin(a) + y * Math.Cos(a));
            })];
        }
    }

    [Theory]
    [InlineData("<a:solidFill><a:srgbClr val=\"123456\"><a:alpha val=\"40000\"/></a:srgbClr></a:solidFill>")]
    [InlineData("<a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FF0000\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"0000FF\"/></a:gs></a:gsLst><a:lin ang=\"2700000\" scaled=\"0\"/></a:gradFill>")]
    [InlineData("<a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FF0000\"><a:alpha val=\"20000\"/></a:srgbClr></a:gs><a:gs pos=\"30000\"><a:srgbClr val=\"00FF00\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"0000FF\"/></a:gs></a:gsLst><a:path path=\"circle\"><a:fillToRect l=\"20000\" t=\"30000\" r=\"80000\" b=\"70000\"/></a:path></a:gradFill>")]
    [InlineData("<a:pattFill prst=\"wdUpDiag\"><a:fgClr><a:srgbClr val=\"FF0000\"/></a:fgClr><a:bgClr><a:srgbClr val=\"FFFF00\"/></a:bgClr></a:pattFill>")]
    [InlineData("<a:noFill/>")]
    public void Fills_come_back_as_they_were(string fill)
    {
        static Fill Read(string xml) => ShapeLook.ReadFill(XmlParser.ParseFragment(xml), Theme.Default)!;
        var ink = new OdfInk(new OdfPackageWriter(OdfKind.Presentation, false), static (_, _) => null);
        var look = ink.Fill(Read(fill), null, "", 100, 100);
        var s = Around("<draw:rect draw:style-name=\"g\" svg:width=\"4cm\" svg:height=\"4cm\"/>", ink.Named, $"<style:style style:name=\"g\" style:family=\"graphic\">{look.Xml()}</style:style>");
        var (a, b) = (Read(fill), Read(s.Fill));
        if (a is GradientFill x && b is GradientFill y)
        {
            Assert.Equal((x.Kind, x.Angle), (y.Kind, y.Angle));
            Assert.Equal(x.Focus.Left, y.Focus.Left, 0.001);
            Assert.Equal(x.Stops.Select(p => (Math.Round(p.Position, 3), p.Color)), y.Stops.Select(p => (Math.Round(p.Position, 3), p.Color)));
        }
        else Assert.Equal(a, b);
    }

    [Fact]
    public void Lines_with_dashes_and_heads_come_back()
    {
        const string line = "<a:ln w=\"38100\" cap=\"rnd\"><a:solidFill><a:srgbClr val=\"0F0F0F\"/></a:solidFill><a:prstDash val=\"lgDashDot\"/><a:miter lim=\"800000\"/><a:headEnd type=\"stealth\" w=\"lg\" len=\"lg\"/><a:tailEnd type=\"oval\" w=\"sm\" len=\"sm\"/></a:ln>";
        static LineLook Read(string xml) => ShapeLook.ReadLine(XmlParser.ParseFragment(xml), Theme.Default, null, null);
        var ink = new OdfInk(new OdfPackageWriter(OdfKind.Presentation, false), static (_, _) => null);
        var look = ink.Line(Read(line), null, true);
        var s = Around("<draw:line draw:style-name=\"g\" svg:x1=\"0cm\" svg:y1=\"0cm\" svg:x2=\"4cm\" svg:y2=\"4cm\"/>", ink.Named, $"<style:style style:name=\"g\" style:family=\"graphic\">{look.Xml()}</style:style>");
        var (a, b) = (Read(line), Read(s.Line));
        Assert.Equal((a.Width, a.Cap, a.Join, a.Head, a.Tail), (b.Width, b.Cap, b.Join, b.Head, b.Tail));
        Assert.Equal(a.Dash, b.Dash);
    }

    [Fact]
    public void Children_of_a_turned_group_stand_where_the_group_puts_them()
    {
        // twice as large, turned by a quarter around (3, 2)
        var map = new OdfGroupMap(new OdfBox(1000, 1000, 4000, 2000, 90), new OdfBox(0, 0, 2000, 1000));
        var b = map.Map(new OdfBox(0, 0, 500, 500));
        Assert.Equal((90, 1000L, 1000L), (b.Rotation, b.Width, b.Height));
        // the corner on the left above goes to the right above
        Assert.Equal((3000L, 0L), (b.X, b.Y));
    }
}
