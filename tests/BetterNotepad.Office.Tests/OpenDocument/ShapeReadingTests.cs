using BetterNotepad.Office;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument;
using BetterNotepad.OpenDocument.Common;
using Xunit;

namespace BetterNotepad.Office.Tests.OpenDocument;

/// <summary>Drawing objects of OpenDocument files as DrawingML.</summary>
public class ShapeReadingTests
{
    /// <summary>A flat presentation with one page.</summary>
    internal static OdfPackage Flat(string page, string styles = "", string automatic = "", string masters = "") => OdfPackage.Open(System.Text.Encoding.UTF8.GetBytes(
        $"<office:document{OdfXml.AllNamespaces} office:version=\"1.3\" office:mimetype=\"application/vnd.oasis.opendocument.presentation\"><office:styles>{styles}</office:styles><office:automatic-styles>{automatic}</office:automatic-styles>"
        + $"<office:master-styles>{masters}</office:master-styles><office:body><office:presentation><draw:page draw:name=\"page1\" draw:master-page-name=\"Default\">{page}</draw:page></office:presentation></office:body></office:document>"));

    private static (List<OdfShape> Shapes, OdfLosses Losses) Read(string page, string styles = "", string automatic = "")
    {
        var package = Flat(page, styles, automatic);
        var losses = new OdfLosses();
        var to = OfficePackage.CreateEmpty();
        var shapes = new OdfShapes(package.Document, new OdfStyles(package.Document), new OdfPictures(to, "ppt/media/"), losses);
        return (shapes.ReadAll(package.Document.Body!.Child("draw:page")!, OdfScope.Content, "ppt/slides/slide1.xml"), losses);
    }

    private static OdfShape One(string page, string styles = "", string automatic = "") => Assert.Single(Read(page, styles, automatic).Shapes);

    private const long Cm = 360000;

    [Fact]
    public void A_turned_shape_keeps_its_box_and_gets_an_angle()
    {
        // a quarter against the clock around the corner, then moved: the box stands upright
        var s = One("<draw:rect svg:width=\"4cm\" svg:height=\"2cm\" draw:transform=\"rotate (1.5707963267949) translate (5cm 10cm)\"/>");
        Assert.Equal(270, s.Box.Rotation);
        Assert.Equal((4 * Cm, 2 * Cm), (s.Box.Width, s.Box.Height));
        // corner at (5, 10), going up by 4 and right by 2: the middle is at (6, 8)
        Assert.Equal((6 * Cm, 8 * Cm), (s.Box.X + s.Box.Width / 2, s.Box.Y + s.Box.Height / 2));
        Assert.Contains("rot=\"16200000\"", s.Box.Xml());
    }

    [Theory]
    [InlineData("<draw:enhanced-geometry draw:type=\"ooxml-chevron\" draw:modifiers=\"30000\" draw:enhanced-path=\"M 0 0 L 1 1 N\"/>", "prst=\"chevron\"", "val 30000")]
    [InlineData("<draw:enhanced-geometry svg:viewBox=\"0 0 21600 21600\" draw:type=\"rectangle\" draw:enhanced-path=\"M 0 0 L 21600 0 21600 21600 0 21600 0 0 Z N\"/>", "prst=\"rect\"", "<a:avLst/>")]
    [InlineData("<draw:enhanced-geometry svg:viewBox=\"0 0 21600 21600\" draw:type=\"ellipse\" draw:enhanced-path=\"U 10800 10800 10800 10800 0 360 Z N\"/>", "prst=\"ellipse\"", "<a:avLst/>")]
    [InlineData("<draw:enhanced-geometry svg:viewBox=\"0 0 21600 21600\" draw:type=\"right-arrow\" draw:modifiers=\"16200 5400\" draw:enhanced-path=\"M 0 $1 L $0 $1 $0 0 21600 10800 $0 21600 $0 ?f2 0 ?f2 Z N\"><draw:equation draw:name=\"f2\" draw:formula=\"21600-$1\"/></draw:enhanced-geometry>", "prst=\"rightArrow\"", "")]
    [InlineData("<draw:enhanced-geometry draw:path-stretchpoint-x=\"10800\" draw:path-stretchpoint-y=\"10800\" draw:type=\"non-primitive\" svg:viewBox=\"0 0 21600 21600\" draw:enhanced-path=\"M ?f7 0 X 0 ?f8 L 0 ?f9 Y ?f7 21600 L ?f10 21600 X 21600 ?f9 L 21600 ?f8 Y ?f10 0 Z N\" draw:modifiers=\"3600\"><draw:equation draw:name=\"f7\" draw:formula=\"left+$0 \"/><draw:equation draw:name=\"f8\" draw:formula=\"top+$0 \"/><draw:equation draw:name=\"f9\" draw:formula=\"bottom-$0 \"/><draw:equation draw:name=\"f10\" draw:formula=\"right-$0 \"/></draw:enhanced-geometry>", "prst=\"roundRect\"", "")]
    public void Known_shapes_become_presets(string geometry, string preset, string adjust)
    {
        var s = One($"<draw:custom-shape svg:x=\"1cm\" svg:y=\"1cm\" svg:width=\"6cm\" svg:height=\"3cm\">{geometry}</draw:custom-shape>");
        Assert.Contains(preset, s.Geometry);
        Assert.Contains(adjust, s.Geometry);
    }

    [Fact]
    public void An_unknown_shape_keeps_its_own_path()
    {
        var s = One("<draw:custom-shape svg:width=\"4cm\" svg:height=\"4cm\"><draw:enhanced-geometry svg:viewBox=\"0 0 100 100\" draw:type=\"non-primitive\" draw:text-areas=\"25 25 75 75\" draw:enhanced-path=\"M 0 0 L ?a 0 100 100 30 60 Z N\"><draw:equation draw:name=\"a\" draw:formula=\"if(1, max(10, min(80, 90)), 3)\"/></draw:enhanced-geometry></draw:custom-shape>");
        Assert.StartsWith("<a:custGeom>", s.Geometry);
        Assert.Contains($"<a:pt x=\"{(long)(4 * Cm * 0.8)}\" y=\"0\"/>", s.Geometry);
        Assert.Contains("*/ w 360000 1440000", s.Geometry);
    }

    [Fact]
    public void A_formula_that_names_itself_ends()
    {
        var s = One("<draw:custom-shape svg:width=\"4cm\" svg:height=\"4cm\"><draw:enhanced-geometry svg:viewBox=\"0 0 100 100\" draw:enhanced-path=\"M ?a ?b L 50 70 90 10 Z N\"><draw:equation draw:name=\"a\" draw:formula=\"?b +1\"/><draw:equation draw:name=\"b\" draw:formula=\"?a +1\"/></draw:enhanced-geometry></draw:custom-shape>");
        Assert.StartsWith("<a:custGeom>", s.Geometry);
    }

    [Theory]
    [InlineData("linear", "0", "<a:lin ang=\"5400000\" scaled=\"0\"/>")]
    [InlineData("linear", "90deg", "<a:lin ang=\"0\" scaled=\"0\"/>")]
    [InlineData("linear", "300", "<a:lin ang=\"3600000\" scaled=\"0\"/>")]
    public void Gradients_turn_the_other_way_round(string style, string angle, string expected)
    {
        var s = One("<draw:rect draw:style-name=\"g\" svg:width=\"4cm\" svg:height=\"4cm\"/>", $"<draw:gradient draw:name=\"G\" draw:style=\"{style}\" draw:start-color=\"#ff0000\" draw:end-color=\"#0000ff\" draw:angle=\"{angle}\" draw:border=\"0%\"/>",
            "<style:style style:name=\"g\" style:family=\"graphic\"><style:graphic-properties draw:fill=\"gradient\" draw:fill-gradient-name=\"G\"/></style:style>");
        Assert.Contains(expected, s.Fill);
        Assert.Contains("<a:gs pos=\"0\"><a:srgbClr val=\"FF0000\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"0000FF\"/></a:gs>", s.Fill);
    }

    [Fact]
    public void Gradients_of_many_colors_and_of_transparency_are_put_together()
    {
        var s = One("<draw:rect draw:style-name=\"g\" svg:width=\"4cm\" svg:height=\"4cm\"/>",
            "<draw:gradient draw:name=\"G\" draw:style=\"radial\" draw:cx=\"30%\" draw:cy=\"40%\" draw:start-color=\"#ff0000\" draw:end-color=\"#0000ff\"><loext:gradient-stop svg:offset=\"0\" loext:color-type=\"rgb\" loext:color-value=\"#ff0000\"/><loext:gradient-stop svg:offset=\"0.5\" loext:color-type=\"rgb\" loext:color-value=\"#00ff00\"/><loext:gradient-stop svg:offset=\"1\" loext:color-type=\"rgb\" loext:color-value=\"#0000ff\"/></draw:gradient>"
            + "<draw:opacity draw:name=\"O\" draw:style=\"radial\" draw:start=\"100%\" draw:end=\"0%\"/>",
            "<style:style style:name=\"g\" style:family=\"graphic\"><style:graphic-properties draw:fill=\"gradient\" draw:fill-gradient-name=\"G\" draw:opacity-name=\"O\"/></style:style>");
        // Office begins in the middle, where OpenDocument ends
        Assert.Contains("<a:gs pos=\"0\"><a:srgbClr val=\"0000FF\"><a:alpha val=\"0\"/></a:srgbClr></a:gs><a:gs pos=\"50000\"><a:srgbClr val=\"00FF00\"><a:alpha val=\"50000\"/></a:srgbClr></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"FF0000\"/></a:gs>", s.Fill);
        Assert.Contains("<a:path path=\"circle\"><a:fillToRect l=\"30000\" t=\"40000\" r=\"70000\" b=\"60000\"/></a:path>", s.Fill);
    }

    [Fact]
    public void A_line_has_its_dashes_and_arrows()
    {
        var s = One("<draw:line draw:style-name=\"l\" svg:x1=\"5cm\" svg:y1=\"1cm\" svg:x2=\"1cm\" svg:y2=\"3cm\"/>",
            "<draw:stroke-dash draw:name=\"D\" draw:style=\"rect\" draw:dots1=\"1\" draw:dots1-length=\"400%\" draw:distance=\"300%\"/><draw:marker draw:name=\"Arrow\" svg:viewBox=\"0 0 20 30\" svg:d=\"M10 0l-10 30h20z\"/>",
            "<style:style style:name=\"l\" style:family=\"graphic\"><style:graphic-properties draw:stroke=\"dash\" draw:stroke-dash=\"D\" svg:stroke-width=\"3pt\" svg:stroke-color=\"#123456\" draw:marker-end=\"Arrow\" draw:marker-end-width=\"9pt\"/></style:style>");
        Assert.Equal(OdfShapeKind.Line, s.Kind);
        Assert.True(s.Box.FlipH);
        Assert.Contains("w=\"38100\"", s.Line);
        Assert.Contains("<a:prstDash val=\"dash\"/>", s.Line);
        Assert.Contains("<a:tailEnd type=\"triangle\" w=\"med\"", s.Line);
        Assert.DoesNotContain("headEnd", s.Line);
    }

    [Fact]
    public void A_connector_with_corners_becomes_the_preset_with_as_many()
    {
        var sideways = One("<draw:connector svg:x1=\"2cm\" svg:y1=\"2cm\" svg:x2=\"6cm\" svg:y2=\"5cm\" svg:d=\"M2000 2000h1000v3000h3000\" svg:viewBox=\"0 0 4001 3001\"/>");
        Assert.Contains("prst=\"bentConnector3\"", sideways.Geometry);
        Assert.Contains("val 25000", sideways.Geometry);
        Assert.Equal((0, 4 * Cm, 3 * Cm), (sideways.Box.Rotation, sideways.Box.Width, sideways.Box.Height));
        // leaving downwards: turned by a quarter, so its box lies across
        var down = One("<draw:connector svg:x1=\"2cm\" svg:y1=\"2cm\" svg:x2=\"6cm\" svg:y2=\"5cm\" svg:d=\"M2000 2000v1500h4000v1500\" svg:viewBox=\"0 0 4001 3001\"/>");
        Assert.Contains("prst=\"bentConnector3\"", down.Geometry);
        Assert.Contains("val 50000", down.Geometry);
        Assert.Equal((90, 3 * Cm, 4 * Cm, true), (down.Box.Rotation, down.Box.Width, down.Box.Height, down.Box.FlipV));
    }

    [Fact]
    public void Connectors_hang_on_the_sides_office_counts()
    {
        var (shapes, _) = Read("<draw:rect xml:id=\"a\" svg:x=\"0cm\" svg:y=\"0cm\" svg:width=\"2cm\" svg:height=\"2cm\"/><draw:rect xml:id=\"b\" svg:x=\"5cm\" svg:y=\"0cm\" svg:width=\"2cm\" svg:height=\"2cm\"/>"
            + "<draw:connector draw:type=\"line\" svg:x1=\"2cm\" svg:y1=\"1cm\" svg:x2=\"5cm\" svg:y2=\"1cm\" draw:start-shape=\"a\" draw:start-glue-point=\"1\" draw:end-shape=\"b\" draw:end-glue-point=\"3\"/>");
        var xml = new OdfShapeXml(OdfDialect.Slide, "ppt/slides/slide1.xml", new OdfPictures(OfficePackage.CreateEmpty(), "ppt/media/"));
        Assert.Equal(5, xml.Number(shapes, 2));
        // top, left, bottom, right
        Assert.Contains("<a:stCxn id=\"2\" idx=\"3\"/><a:endCxn id=\"3\" idx=\"1\"/>", xml.Write(shapes));
    }

    [Fact]
    public void What_cannot_be_shown_is_named()
    {
        var (shapes, losses) = Read("<dr3d:scene svg:width=\"3cm\" svg:height=\"3cm\"/><draw:control svg:width=\"3cm\" svg:height=\"1cm\"/>");
        Assert.True(losses.Has(Office.Formats.LossKind.Shapes) && losses.Has(Office.Formats.LossKind.FormControls));
        Assert.Equal(OdfShapeKind.Control, Assert.Single(shapes).Kind);
    }

    [Fact]
    public void A_shape_hands_over_only_its_text()
    {
        var s = One("<draw:custom-shape svg:width=\"4cm\" svg:height=\"4cm\"><svg:title>Tytuł</svg:title><svg:desc>Opis</svg:desc><text:p>a</text:p><text:list><text:list-item><text:p>b</text:p></text:list-item></text:list><draw:enhanced-geometry draw:type=\"rectangle\" svg:viewBox=\"0 0 21600 21600\" draw:enhanced-path=\"M 0 0 L 21600 0 21600 21600 0 21600 Z N\"/></draw:custom-shape>");
        Assert.Equal(["text:p", "text:list"], s.Text!.Children.Select(c => c.Name));
        Assert.Equal(("Tytuł", "Opis"), (s.Title, s.Description));
        Assert.Null(One("<draw:rect svg:width=\"1cm\" svg:height=\"1cm\"><svg:title>x</svg:title></draw:rect>").Text);
    }

    [Theory]
    [InlineData("M10 10h20v-5l-5 5z", 5)]
    [InlineData("m10 0-10 30h20z", 4)]
    [InlineData("M0 0A10 10 0 0 1 10 10", 2)]
    [InlineData("M0 0 C1 1 2 2 3 3 S 5 5 6 6 Q 7 7 8 8 T 10 10", 5)]
    [InlineData("M1e2 .5.5-3", 2)]
    [InlineData("xyz", 0)]
    public void Paths_are_read_in_all_their_forms(string d, int steps) => Assert.Equal(steps, OdfPaths.Parse(d).Count);

    [Fact]
    public void Text_of_a_shape_keeps_lists_letters_and_blanks()
    {
        var package = Flat("<draw:frame svg:width=\"5cm\" svg:height=\"3cm\"><draw:text-box><text:list text:style-name=\"L\"><text:list-item><text:p>Zażółć  <text:span text:style-name=\"T\">gęślą<text:s text:c=\"2\"/></text:span></text:p></text:list-item>"
            + "<text:list-item><text:list><text:list-item><text:p>b</text:p></text:list-item></text:list></text:list-item></text:list><text:p text:style-name=\"P\"/></draw:text-box></draw:frame>", "",
            "<text:list-style style:name=\"L\"><text:list-level-style-number text:level=\"1\" style:num-format=\"1\" style:num-suffix=\".\"><style:list-level-properties text:min-label-width=\"1cm\"/></text:list-level-style-number>"
            + "<text:list-level-style-bullet text:level=\"2\" text:bullet-char=\"–\"><style:list-level-properties text:space-before=\"1cm\" text:min-label-width=\"0.5cm\"/><style:text-properties fo:font-family=\"Arial\" fo:color=\"#ff0000\" fo:font-size=\"75%\"/></text:list-level-style-bullet></text:list-style>"
            + "<style:style style:name=\"T\" style:family=\"text\"><style:text-properties fo:font-weight=\"bold\" fo:font-size=\"150%\" fo:color=\"#00ff00\"/></style:style><style:style style:name=\"P\" style:family=\"paragraph\"><style:paragraph-properties fo:text-align=\"end\"/><style:text-properties fo:font-size=\"20pt\"/></style:style>");
        var styles = new OdfStyles(package.Document);
        var text = new OdfShapeText(package.Document, styles, new OdfPaint(styles));
        var xml = text.Write(package.Document.Body!.Descendant("draw:text-box")!, new OdfShapeText.Setting());
        Assert.Contains("<a:pPr marL=\"360000\" indent=\"-360000\"><a:buAutoNum type=\"arabicPeriod\"/></a:pPr><a:r><a:t>Zażółć </a:t></a:r><a:r><a:rPr sz=\"2700\" b=\"1\"><a:solidFill><a:srgbClr val=\"00FF00\"/></a:solidFill></a:rPr><a:t>gęślą  </a:t></a:r>", xml);
        Assert.Contains("<a:pPr marL=\"540000\" indent=\"-180000\" lvl=\"1\"><a:buClr><a:srgbClr val=\"FF0000\"/></a:buClr><a:buSzPct val=\"75000\"/><a:buFont typeface=\"Arial\"/><a:buChar char=\"–\"/></a:pPr>", xml);
        Assert.EndsWith("<a:p><a:pPr algn=\"r\"/><a:endParaRPr sz=\"2000\"/></a:p>", xml);
        XmlParser.ParseFragment($"<a:txBody xmlns:a=\"{Namespaces.A}\">{xml}</a:txBody>");
    }
}
