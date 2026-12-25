using System.Text;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>Small presentations put together from the XML of their shapes: a 960 × 540 point slide, a layout and a master with a title and a body.</summary>
internal static class Deck
{
    private static readonly string Names = $"xmlns:a=\"{Namespaces.A}\" xmlns:r=\"{Namespaces.R}\" xmlns:p=\"{Namespaces.P}\"";
    private const string Head = "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>";

    public static (OfficePackage Package, Presentation Presentation) Of(params string[] slides) => Make(slides);

    /// <param name="slides">The shapes of every slide.</param>
    /// <param name="master">Shapes of the master besides its placeholders.</param>
    /// <param name="slideAttributes">On p:sld: "showMasterSp=\"0\"".</param>
    public static (OfficePackage Package, Presentation Presentation) Make(string[] slides, string master = "", string layout = "", string slideAttributes = "", string background = "", Action<OfficePackage>? more = null)
    {
        var p = OfficePackage.CreateEmpty();
        p.AddRel("", "officeDocument", "ppt/presentation.xml");
        var ids = new StringBuilder();
        for (var i = 0; i < slides.Length; i++)
        {
            var part = $"ppt/slides/slide{i + 1}.xml";
            Set(part, $"<p:sld {Names} {slideAttributes}><p:cSld>{background}<p:spTree>{Head}{slides[i]}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>", "slide");
            p.AddRel(part, "slideLayout", "ppt/slideLayouts/slideLayout1.xml");
            ids.Append($"<p:sldId id=\"{256 + i}\" r:id=\"{p.AddRel("ppt/presentation.xml", "slide", part)}\"/>");
        }
        var masterRel = p.AddRel("ppt/presentation.xml", "slideMaster", "ppt/slideMasters/slideMaster1.xml");
        Set("ppt/presentation.xml", $"<p:presentation {Names}><p:sldMasterIdLst><p:sldMasterId id=\"2147483648\" r:id=\"{masterRel}\"/></p:sldMasterIdLst><p:sldIdLst>{ids}</p:sldIdLst><p:sldSz cx=\"12192000\" cy=\"6858000\"/><p:notesSz cx=\"6858000\" cy=\"9144000\"/></p:presentation>", "presentation.main");
        p.AddRel("ppt/slideMasters/slideMaster1.xml", "theme", "ppt/theme/theme1.xml");
        var layoutRel = p.AddRel("ppt/slideMasters/slideMaster1.xml", "slideLayout", "ppt/slideLayouts/slideLayout1.xml");
        p.AddRel("ppt/slideLayouts/slideLayout1.xml", "slideMaster", "ppt/slideMasters/slideMaster1.xml");
        Set("ppt/slideMasters/slideMaster1.xml", $"""
            <p:sldMaster {Names}><p:cSld><p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree>{Head}{Placeholder(2, "title", 60, 30, 840, 90, "Master title")}{Placeholder(3, "body", 60, 140, 840, 340, "Master text", 1)}{master}</p:spTree></p:cSld>
            <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
            <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="{layoutRel}"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="4000"/></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr><a:defRPr sz="2400"/></a:lvl1pPr></p:bodyStyle><p:otherStyle/></p:txStyles></p:sldMaster>
            """, "slideMaster");
        Set("ppt/slideLayouts/slideLayout1.xml", $"<p:sldLayout {Names}><p:cSld name=\"One\"><p:spTree>{Head}{Placeholder(2, "title", 60, 30, 840, 90, "Layout title")}{Placeholder(3, "body", 60, 140, 840, 340, "Layout text", 1)}{layout}</p:spTree></p:cSld></p:sldLayout>", "slideLayout");
        Set("ppt/theme/theme1.xml", $"""
            <a:theme {Names} name="Test"><a:themeElements><a:clrScheme name="Test"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1>
            <a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink>
            <a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="Test"><a:majorFont><a:latin typeface="Arial"/></a:majorFont><a:minorFont><a:latin typeface="Arial"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>
            """, null);
        more?.Invoke(p);
        return (p, PresentationReader.Read(p));

        void Set(string part, string xml, string? kind) => p.SetText(part, "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n" + xml.Trim(),
            kind is null ? "application/vnd.openxmlformats-officedocument.theme+xml" : $"application/vnd.openxmlformats-officedocument.presentationml.{kind}+xml");
    }

    private static string Emu(double points) => ((long)Math.Round(points * 12700)).ToString();

    public static string Transform(double x, double y, double w, double h, string attributes = "") => $"<a:xfrm {attributes}><a:off x=\"{Emu(x)}\" y=\"{Emu(y)}\"/><a:ext cx=\"{Emu(w)}\" cy=\"{Emu(h)}\"/></a:xfrm>";

    public const string Red = "<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>", Blue = "<a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill>";

    /// <param name="turn">Attributes of a:xfrm: rot, flipH, flipV.</param>
    /// <param name="look">What follows the geometry in p:spPr.</param>
    public static string Shape(int id, double x, double y, double w, double h, string look = Red, string preset = "rect", string turn = "", string? text = null, string body = "", string attributes = "") =>
        $"<p:sp {attributes}><p:nvSpPr><p:cNvPr id=\"{id}\" name=\"Shape {id}\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>{Transform(x, y, w, h, turn)}<a:prstGeom prst=\"{preset}\"><a:avLst/></a:prstGeom>{look}</p:spPr>{(text is null ? "" : Text(text, body))}</p:sp>";

    public static string Placeholder(int id, string type, double x, double y, double w, double h, string text, int index = 0) =>
        $"<p:sp><p:nvSpPr><p:cNvPr id=\"{id}\" name=\"{type}\"/><p:cNvSpPr/><p:nvPr><p:ph type=\"{type}\" idx=\"{index}\"/></p:nvPr></p:nvSpPr><p:spPr>{(w > 0 ? Transform(x, y, w, h) : "")}</p:spPr>{Text(text)}</p:sp>";

    public static string Group(int id, string transform, string children, string look = "") => $"<p:grpSp><p:nvGrpSpPr><p:cNvPr id=\"{id}\" name=\"Group\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>{transform}{look}</p:grpSpPr>{children}</p:grpSp>";

    public static string Picture(int id, double x, double y, double w, double h, string relation, string inBlip = "", string look = "", string source = "") =>
        $"<p:pic><p:nvPicPr><p:cNvPr id=\"{id}\" name=\"Picture\"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed=\"{relation}\">{inBlip}</a:blip>{source}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>{Transform(x, y, w, h)}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>{look}</p:spPr></p:pic>";

    public static string Table(int id, double x, double y, double[] columns, string rows, string properties = "") =>
        $"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"{id}\" name=\"Table\"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>{Transform(x, y, columns.Sum(), 40).Replace("a:xfrm", "p:xfrm")}<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/table\"><a:tbl><a:tblPr {properties}/><a:tblGrid>{string.Concat(columns.Select(static c => $"<a:gridCol w=\"{Emu(c)}\"/>"))}</a:tblGrid>{rows}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>";

    public static string Row(double height, params string[] cells) => $"<a:tr h=\"{Emu(height)}\">{string.Concat(cells)}</a:tr>";

    public static string Cell(string text, string attributes = "", string properties = "") => $"<a:tc {attributes}>{Text(text).Replace("p:txBody", "a:txBody")}<a:tcPr>{properties}</a:tcPr></a:tc>";

    private static string Text(string text, string body = "") => $"<p:txBody><a:bodyPr {body}/><a:lstStyle/>{string.Concat(text.Split('\n').Select(static l => l.Length == 0 ? "<a:p/>" : l.StartsWith('<') ? $"<a:p>{l}</a:p>" : $"<a:p><a:r><a:t>{l}</a:t></a:r></a:p>"))}</p:txBody>";
}
