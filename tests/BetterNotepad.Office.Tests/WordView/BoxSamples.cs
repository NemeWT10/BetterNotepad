using System.Globalization;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Tests.WordViews;

/// <summary>Raw paragraphs with text boxes and shapes of every kind Word writes, for tests.</summary>
internal static class BoxSamples
{
    public const string Filler = "Zwykły tekst akapitu, który otacza pole tekstowe i zajmuje kilka wierszy, żeby było widać opływanie. Zwykły tekst akapitu, który otacza pole tekstowe i zajmuje kilka wierszy, żeby było widać opływanie.";

    public static string P(string text, string properties = "") => $"<w:p>{(properties.Length > 0 ? "<w:pPr>" + properties + "</w:pPr>" : "")}<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>";

    private static string Emu(double points) => ((long)(points * 12700)).ToString(CultureInfo.InvariantCulture);

    /// <summary>A wps:wsp. <paramref name="content"/>: the paragraphs in it; null = a shape without text.</summary>
    public static string Shape(double width, double height, string? content, string fit = "<a:noAutofit/>", string body = "", double rotation = 0, string preset = "rect", string? text = null, double x = 0, double y = 0, bool box = true) =>
        $"<wps:wsp><wps:cNvPr id=\"7\" name=\"\"/><wps:cNvSpPr{(box ? " txBox=\"1\"" : "")}/><wps:spPr><a:xfrm{(rotation != 0 ? $" rot=\"{rotation * 60000:0}\"" : "")}><a:off x=\"{Emu(x)}\" y=\"{Emu(y)}\"/><a:ext cx=\"{Emu(width)}\" cy=\"{Emu(height)}\"/></a:xfrm><a:prstGeom prst=\"{preset}\"><a:avLst/></a:prstGeom>"
        + "<a:solidFill><a:srgbClr val=\"FFFFDD\"/></a:solidFill><a:ln w=\"6350\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></a:ln></wps:spPr>"
        + (text ?? (content is null ? "" : $"<wps:txbx><w:txbxContent>{content}</w:txbxContent></wps:txbx>")) + $"<wps:bodyPr rot=\"0\" {(body.Contains("vert=", StringComparison.Ordinal) ? "" : "vert=\"horz\" ")}wrap=\"square\" lIns=\"91440\" tIns=\"45720\" rIns=\"91440\" bIns=\"45720\" {body}>{fit}</wps:bodyPr></wps:wsp>";

    public static string Group(double width, double height, params string[] shapes) =>
        $"<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{Emu(width)}\" cy=\"{Emu(height)}\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"{Emu(width)}\" cy=\"{Emu(height)}\"/></a:xfrm></wpg:grpSpPr>{string.Concat(shapes)}</wpg:wgp>";

    /// <summary>A run with the shape beside the text. <paramref name="fallback"/>: what Word 2007 gets.</summary>
    public static string Float(string shape, double width, double height, double x = 20, double y = 30, string wrap = "<wp:wrapSquare wrapText=\"bothSides\"/>", string? fallback = null)
    {
        var uri = shape.StartsWith("<wpg:", StringComparison.Ordinal) ? Namespaces.UriOf("wpg") : Namespaces.UriOf("wps");
        var drawing = "<w:drawing><wp:anchor distT=\"45720\" distB=\"45720\" distL=\"114300\" distR=\"114300\" simplePos=\"0\" relativeHeight=\"251659264\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\"><wp:simplePos x=\"0\" y=\"0\"/>"
            + $"<wp:positionH relativeFrom=\"column\"><wp:posOffset>{Emu(x)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>{Emu(y)}</wp:posOffset></wp:positionV><wp:extent cx=\"{Emu(width)}\" cy=\"{Emu(height)}\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>{wrap}"
            + $"<wp:docPr id=\"5\" name=\"Pole\"/><wp:cNvGraphicFramePr/><a:graphic xmlns:a=\"{Namespaces.A}\"><a:graphicData uri=\"{uri}\">{shape}</a:graphicData></a:graphic></wp:anchor></w:drawing>";
        return Run($"<mc:AlternateContent><mc:Choice Requires=\"{(uri == Namespaces.UriOf("wpg") ? "wpg" : "wps")}\">{drawing}</mc:Choice>{(fallback is null ? "" : "<mc:Fallback>" + fallback + "</mc:Fallback>")}</mc:AlternateContent>");
    }

    public static string Inline(string shape, double width, double height) =>
        Run($"<w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"{Emu(width)}\" cy=\"{Emu(height)}\"/><wp:docPr id=\"6\" name=\"Pole\"/><wp:cNvGraphicFramePr/><a:graphic xmlns:a=\"{Namespaces.A}\"><a:graphicData uri=\"{Namespaces.UriOf("wps")}\">{shape}</a:graphicData></a:graphic></wp:inline></w:drawing>");

    /// <summary>The kind Word 2007 and older files have.</summary>
    public static string Vml(double width, double height, string content, string own = "") =>
        $"<w:pict><v:shape id=\"_x0000_s1030\" type=\"#_x0000_t202\" style=\"position:absolute;margin-left:20pt;margin-top:30pt;width:{width}pt;height:{height}pt;z-index:251700000\" fillcolor=\"#ffd\"><v:textbox{own}><w:txbxContent>{content}</w:txbxContent></v:textbox><w10:wrap type=\"square\"/></v:shape></w:pict>";

    public static string Run(string inside) => "<w:r>" + inside + "</w:r>";

    /// <summary>A paragraph with the run in front of its text.</summary>
    public static string Host(string run, string text = Filler) => $"<w:p>{run}<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>";

    private const string Around = Filler + " " + Filler + " " + Filler + " " + Filler;

    /// <summary>One document with everything; no box lies on another.</summary>
    public static string[] All =>
    [
        P("Początek dokumentu."),
        Host(Float(Shape(160, 60, P("Pole pierwsze"), "<a:spAutoFit/>"), 160, 60, fallback: Vml(160, 60, P("Pole pierwsze"))), Around),
        Host(Float(Shape(150, 40, P("Obrócone pole"), rotation: 30), 150, 40), Around),
        Host(Float(Shape(60, 120, P("Pionowy tekst"), body: "vert=\"vert270\""), 60, 120), Around),
        Host(Float(Group(300, 70, Shape(130, 60, P("Lewe w grupie")), Shape(130, 60, P("Prawe w grupie"), x: 160)), 300, 70), Around),
        Host(Run(Vml(150, 60, P("Stare pole"))), Around),
        "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"4500\"/><w:gridCol w:w=\"4500\"/></w:tblGrid><w:tr><w:tc><w:tcPr/>" + Host(Inline(Shape(120, 40, P("Pole w komórce")), 120, 40), "obok") + "</w:tc><w:tc><w:tcPr/><w:p/></w:tc></w:tr></w:tbl>",
        Host(Float(Shape(120, 60, null, preset: "ellipse", box: false), 120, 60), Around),
        P("Koniec dokumentu."),
    ];
}
