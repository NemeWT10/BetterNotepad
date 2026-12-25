using System.Globalization;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Writing;

/// <summary>Writes notes pages and the master they need, which a presentation has only once there are notes.</summary>
internal static class NotesXml
{
    private const string Rect = "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>";

    private static string Image(int id, string name, uint index, string properties) =>
        $"<p:sp><p:nvSpPr>{PageXml.Names(id, name)}<p:cNvSpPr><a:spLocks noGrp=\"1\" noRot=\"1\" noChangeAspect=\"1\"/></p:cNvSpPr><p:nvPr>{PageXml.Ph("sldImg", index)}</p:nvPr></p:nvSpPr>{(properties.Length == 0 ? "<p:spPr/>" : $"<p:spPr>{properties}</p:spPr>")}</p:sp>";

    /// <summary>The master for a page of this size (EMU) with a slide of this one on it.</summary>
    public static string Master(string language, (long Width, long Height) page, (long Width, long Height) slide)
    {
        var t = FileTexts.For(language);
        string At(double x, double y, double w, double h) => PageXml.Transform(new ShapeBox((long)(page.Width * x), (long)(page.Height * y), (long)(page.Width * w), (long)(page.Height * h))) + Rect;
        // the slide's picture in the upper half, as large as fits
        double boxW = page.Width * 0.8, boxH = page.Height * 0.3375, scale = Math.Min(boxW / slide.Width, boxH / slide.Height);
        var image = PageXml.Transform(new ShapeBox((long)((page.Width - slide.Width * scale) / 2), (long)(page.Height * 0.125), (long)(slide.Width * scale), (long)(slide.Height * scale)));
        string Small(int id, string name, string type, uint index, string place, string anchor, string align, string content, string? size) => PageXml.Placeholder(id, $"{name} {id - 1}", PageXml.Ph(type, index, size), place,
            $"<a:bodyPr vert=\"horz\" lIns=\"91440\" tIns=\"45720\" rIns=\"91440\" bIns=\"45720\" rtlCol=\"0\"{(anchor.Length == 0 ? "" : $" anchor=\"{anchor}\"")}/>", $"<a:lvl1pPr algn=\"{align}\"><a:defRPr sz=\"1200\"/></a:lvl1pPr>", content);
        var end = $"<a:endParaRPr lang=\"{XmlText.Attr(language)}\"/></a:p>";
        var shapes = Small(2, t.Header, "hdr", 0, At(0, 0, 0.4333, 0.0502), "", "l", "<a:p>" + end, "quarter")
            + Small(3, t.Date, "dt", 1, At(0.5663, 0, 0.4333, 0.0502), "", "r", "<a:p>" + PageXml.Field("datetimeFigureOut", language, DateTime.Now.ToString("d", CultureInfo.InvariantCulture)) + end, null)
            + Image(4, $"{t.SlideImage} 3", 2, image + Rect + "<a:noFill/><a:ln w=\"12700\"><a:solidFill><a:prstClr val=\"black\"/></a:solidFill></a:ln>")
            + PageXml.Placeholder(5, $"{t.Notes} 4", PageXml.Ph("body", 3, "quarter"), At(0.1, 0.4813, 0.8, 0.3938), "<a:bodyPr vert=\"horz\" lIns=\"91440\" tIns=\"45720\" rIns=\"91440\" bIns=\"45720\" rtlCol=\"0\"/>", "",
                string.Concat(t.EditText.Select((s, i) => $"<a:p>{(i == 0 ? "" : $"<a:pPr lvl=\"{i}\"/>")}<a:r><a:rPr lang=\"{XmlText.Attr(language)}\"/><a:t>{XmlText.Content(s)}</a:t></a:r></a:p>")))
            + Small(6, t.Footer, "ftr", 4, At(0, 0.9498, 0.4333, 0.0502), "b", "l", "<a:p>" + end, "quarter") + Small(7, t.Number, "sldNum", 5, At(0.5663, 0.9498, 0.4333, 0.0502), "b", "r", "<a:p>" + PageXml.Field("slidenum", language, "‹#›") + end, "quarter");
        var styles = string.Concat(Enumerable.Range(0, 9).Select(static i =>
            $"<a:lvl{i + 1}pPr marL=\"{(i * 457200).ToString(CultureInfo.InvariantCulture)}\" algn=\"l\" defTabSz=\"914400\" rtl=\"0\" eaLnBrk=\"1\" latinLnBrk=\"0\" hangingPunct=\"1\"><a:defRPr sz=\"1200\" kern=\"1200\"><a:solidFill><a:schemeClr val=\"tx1\"/></a:solidFill><a:latin typeface=\"+mn-lt\"/><a:ea typeface=\"+mn-ea\"/><a:cs typeface=\"+mn-cs\"/></a:defRPr></a:lvl{i + 1}pPr>"));
        return PageXml.Page("p:notesMaster", "", "", "<p:bg><p:bgRef idx=\"1001\"><a:schemeClr val=\"bg1\"/></p:bgRef></p:bg>", shapes,
            "<p:clrMap bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/><p:notesStyle>" + styles + "</p:notesStyle>");
    }

    /// <summary>An empty notes page.</summary>
    public static string Page(string language)
    {
        var t = FileTexts.For(language);
        return PageXml.Page("p:notes", "", "", "", Image(2, $"{t.SlideImage} 1", 0, "") + PageXml.Placeholder(3, $"{t.Notes} 2", PageXml.Ph("body", 1), "", "<a:bodyPr/>", "", $"<a:p><a:endParaRPr lang=\"{XmlText.Attr(language)}\"/></a:p>"), PageXml.MasterColors);
    }

    public static string Theme => ThemeXml.Current();
}
