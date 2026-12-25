using System.Globalization;
using System.Text;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Drawing;

/// <summary>The shapes a user can insert.</summary>
public enum NewShape : byte { Rectangle, RoundedRectangle, Ellipse, Line, Arrow, TextBox }

/// <summary>Writes DrawingML for new shapes with the look Office gives them (theme colors through a style), for Word and for sheets.</summary>
public static class ShapeBuilder
{
    private const string Wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";

    /// <summary>
    /// A w:drawing with the shape in the line of the text. <paramref name="paragraphs"/>: the w:p elements of a text box (an empty one
    /// without them). Goes into a run; Word 2010 and later show it.
    /// </summary>
    public static string WordInline(NewShape shape, double width, double height, int id, string name, string? paragraphs = null)
    {
        long cx = Units.PtToEmu(width), cy = Units.PtToEmu(height);
        var sb = new StringBuilder();
        sb.Append(CultureInfo.InvariantCulture, $"<w:drawing xmlns:w=\"{Namespaces.W}\"><wp:inline xmlns:wp=\"{Namespaces.Wp}\" distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"{cx}\" cy=\"{cy}\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>")
            .Append(CultureInfo.InvariantCulture, $"<wp:docPr id=\"{id}\" name=\"{XmlText.Attr(name)}\"/><wp:cNvGraphicFramePr/>").Append(WordGraphic(shape, cx, cy, paragraphs)).Append("</wp:inline></w:drawing>");
        return sb.ToString();
    }

    /// <summary>The a:graphic of a Word shape, for a caller that writes the anchor (floating shapes) itself.</summary>
    public static string WordGraphic(NewShape shape, long cx, long cy, string? paragraphs = null)
    {
        var connector = shape is NewShape.Line or NewShape.Arrow;
        var sb = new StringBuilder($"<a:graphic xmlns:a=\"{Namespaces.A}\"><a:graphicData uri=\"{Wps}\"><wps:wsp xmlns:wps=\"{Wps}\">");
        sb.Append(connector ? "<wps:cNvCnPr/>" : shape == NewShape.TextBox ? "<wps:cNvSpPr txBox=\"1\"/>" : "<wps:cNvSpPr/>").Append(Properties("wps", shape, 0, 0, cx, cy)).Append(Style("wps", shape));
        if (shape == NewShape.TextBox || paragraphs is not null) sb.Append($"<wps:txbx><w:txbxContent xmlns:w=\"{Namespaces.W}\">{paragraphs ?? "<w:p/>"}</w:txbxContent></wps:txbx>");
        sb.Append(connector ? "<wps:bodyPr/>" : $"<wps:bodyPr rot=\"0\" vert=\"horz\" wrap=\"square\" lIns=\"91440\" tIns=\"45720\" rIns=\"91440\" bIns=\"45720\" anchor=\"{(shape == NewShape.TextBox ? "t" : "ctr")}\" anchorCtr=\"0\"><a:noAutofit/></wps:bodyPr>");
        return sb.Append("</wps:wsp></a:graphicData></a:graphic>").ToString();
    }

    /// <summary>
    /// An xdr:sp or xdr:cxnSp for an anchor of a sheet's drawing. Position and size in EMU from the sheet's corner; Excel takes the
    /// place from the anchor and keeps these up to date itself.
    /// </summary>
    public static string SheetShape(NewShape shape, long x, long y, long cx, long cy, int id, string name, string? text = null, string language = "en-US")
    {
        var connector = shape is NewShape.Line or NewShape.Arrow;
        var element = connector ? "xdr:cxnSp" : "xdr:sp";
        var sb = new StringBuilder($"<{element} xmlns:xdr=\"{Namespaces.Xdr}\" xmlns:a=\"{Namespaces.A}\" macro=\"\"{(connector ? "" : " textlink=\"\"")}>");
        sb.Append(connector ? "<xdr:nvCxnSpPr>" : "<xdr:nvSpPr>").Append(CultureInfo.InvariantCulture, $"<xdr:cNvPr id=\"{id}\" name=\"{XmlText.Attr(name)}\"/>")
            .Append(connector ? "<xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>" : shape == NewShape.TextBox ? "<xdr:cNvSpPr txBox=\"1\"/></xdr:nvSpPr>" : "<xdr:cNvSpPr/></xdr:nvSpPr>")
            .Append(Properties("xdr", shape, x, y, cx, cy)).Append(Style("xdr", shape));
        if (!connector) sb.Append(TextBody("xdr:txBody", text, shape == NewShape.TextBox, language));
        return sb.Append($"</{element}>").ToString();
    }

    /// <summary>The text of a shape in a sheet; lines become paragraphs.</summary>
    public static string TextBody(string element, string? text, bool box, string language = "en-US")
    {
        var paragraphs = string.Concat((text ?? "").Replace("\r\n", "\n", StringComparison.Ordinal).Split('\n').Select(l =>
            $"<a:p>{(box ? "" : "<a:pPr algn=\"ctr\"/>")}{(l.Length == 0 ? $"<a:endParaRPr lang=\"{language}\" sz=\"1100\"/>" : $"<a:r><a:rPr lang=\"{language}\" sz=\"1100\"/><a:t>{XmlText.Content(l)}</a:t></a:r>")}</a:p>"));
        return $"<{element}><a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\" wrap=\"square\" rtlCol=\"0\" anchor=\"{(box ? "t" : "ctr")}\"/><a:lstStyle/>{paragraphs}</{element}>";
    }

    private static string Properties(string prefix, NewShape shape, long x, long y, long cx, long cy)
    {
        var geometry = shape switch { NewShape.RoundedRectangle => "roundRect", NewShape.Ellipse => "ellipse", NewShape.Line => "line", NewShape.Arrow => "straightConnector1", _ => "rect" };
        var look = shape switch
        {
            NewShape.TextBox => $"<a:solidFill><a:schemeClr val=\"lt1\"/></a:solidFill><a:ln w=\"{(prefix == "wps" ? 6350 : 9525)}\"><a:solidFill>{(prefix == "wps" ? "<a:prstClr val=\"black\"/>" : "<a:schemeClr val=\"lt1\"><a:shade val=\"50000\"/></a:schemeClr>")}</a:solidFill></a:ln>",
            NewShape.Arrow => "<a:ln><a:tailEnd type=\"triangle\"/></a:ln>",
            _ => "",
        };
        return string.Create(CultureInfo.InvariantCulture, $"<{prefix}:spPr><a:xfrm><a:off x=\"{x}\" y=\"{y}\"/><a:ext cx=\"{cx}\" cy=\"{cy}\"/></a:xfrm><a:prstGeom prst=\"{geometry}\"><a:avLst/></a:prstGeom>{look}</{prefix}:spPr>");
    }

    private static string Style(string prefix, NewShape shape)
    {
        string Ref(string name, int index, string color) => $"<a:{name} idx=\"{index}\">{color}</a:{name}>";
        const string accent = "<a:schemeClr val=\"accent1\"/>", none = "<a:scrgbClr r=\"0\" g=\"0\" b=\"0\"/>";
        var inner = shape switch
        {
            NewShape.TextBox => Ref("lnRef", 0, none) + Ref("fillRef", 0, none) + Ref("effectRef", 0, none) + "<a:fontRef idx=\"minor\"><a:schemeClr val=\"dk1\"/></a:fontRef>",
            NewShape.Line or NewShape.Arrow => Ref("lnRef", 1, accent) + Ref("fillRef", 0, accent) + Ref("effectRef", 0, accent) + "<a:fontRef idx=\"minor\"><a:schemeClr val=\"tx1\"/></a:fontRef>",
            _ => Ref("lnRef", 2, "<a:schemeClr val=\"accent1\"><a:shade val=\"15000\"/></a:schemeClr>") + Ref("fillRef", 1, accent) + Ref("effectRef", 0, accent) + "<a:fontRef idx=\"minor\"><a:schemeClr val=\"lt1\"/></a:fontRef>",
        };
        return $"<{prefix}:style>{inner}</{prefix}:style>";
    }
}
