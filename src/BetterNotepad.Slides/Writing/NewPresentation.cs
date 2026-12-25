using System.Globalization;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Writing;

/// <summary>An empty presentation: 16:9, one title slide, a master with the usual eleven layouts. Read it with <see cref="Reading.PresentationReader"/> like any file.</summary>
public static class NewPresentation
{
    private const string Fit = "<a:normAutofit/>";

    /// <param name="language">The spelling language: "pl-PL", "en-US"…; names of layouts and prompts are Polish for Polish, else English.</param>
    /// <param name="author">Written as the author; empty = nobody.</param>
    public static OfficePackage Create(string language = "en-US", string author = "")
    {
        var texts = FileTexts.For(language);
        var p = OfficePackage.CreateEmpty();
        const string main = "ppt/presentation.xml", master = "ppt/slideMasters/slideMaster1.xml", slide = "ppt/slides/slide1.xml";
        p.AddRel("", "officeDocument", main);
        p.AddRel("", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml");
        p.AddRel("", "extended-properties", "docProps/app.xml");

        p.SetText("ppt/theme/theme1.xml", ThemeXml.Current(texts.ThemeName), ContentTypes.Theme);
        var layouts = Layouts(texts, language);
        for (var i = 0; i < layouts.Count; i++)
        {
            var part = string.Create(CultureInfo.InvariantCulture, $"ppt/slideLayouts/slideLayout{i + 1}.xml");
            p.SetText(part, layouts[i], ContentTypes.Layout);
            p.AddRel(part, "slideMaster", master);
            p.AddRel(master, "slideLayout", part);
        }
        p.AddRel(master, "theme", "ppt/theme/theme1.xml");
        p.SetText(master, Master(texts, language, layouts.Count), ContentTypes.Master);

        p.SetText(slide, PageXml.Page("p:sld", "", "", "",
            PageXml.Placeholder(2, texts.Title + " 1", PageXml.Ph("ctrTitle", 0), "", "<a:bodyPr/>", "", $"<a:p><a:endParaRPr lang=\"{XmlText.Attr(language)}\"/></a:p>")
            + PageXml.Placeholder(3, texts.Subtitle + " 2", PageXml.Ph("subTitle", 1), "", "<a:bodyPr/>", "", $"<a:p><a:endParaRPr lang=\"{XmlText.Attr(language)}\"/></a:p>"), PageXml.MasterColors), ContentTypes.Slide);
        p.AddRel(slide, "slideLayout", "ppt/slideLayouts/slideLayout1.xml");

        var root = $" xmlns:a=\"{Namespaces.A}\" xmlns:r=\"{Namespaces.R}\" xmlns:p=\"{Namespaces.P}\"";
        string masterId = p.AddRel(main, "slideMaster", master), slideId = p.AddRel(main, "slide", slide);
        p.SetText(main, PresentationWriter.Declaration + $"<p:presentation{root} saveSubsetFonts=\"1\"><p:sldMasterIdLst><p:sldMasterId id=\"2147483648\" r:id=\"{masterId}\"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id=\"256\" r:id=\"{slideId}\"/></p:sldIdLst>"
            + $"<p:sldSz cx=\"12192000\" cy=\"6858000\"/><p:notesSz cx=\"6858000\" cy=\"9144000\"/><p:defaultTextStyle>{PlainStyles(language)}</p:defaultTextStyle></p:presentation>", ContentTypes.Of(SlideFormat.Presentation));
        p.SetText("ppt/presProps.xml", PresentationWriter.Declaration + $"<p:presentationPr{root}/>", ContentTypes.Properties);
        p.SetText("ppt/viewProps.xml", PresentationWriter.Declaration + $"<p:viewPr{root}><p:normalViewPr><p:restoredLeft sz=\"15620\"/><p:restoredTop sz=\"94660\"/></p:normalViewPr><p:gridSpacing cx=\"72008\" cy=\"72008\"/></p:viewPr>", ContentTypes.ViewProperties);
        p.SetText("ppt/tableStyles.xml", PresentationWriter.Declaration + $"<a:tblStyleLst xmlns:a=\"{Namespaces.A}\" def=\"{Resolve.TableStyles.MediumStyle2Accent1}\"/>", ContentTypes.TableStyles);
        foreach (var kind in new[] { "presProps", "viewProps", "tableStyles" }) p.AddRel(main, kind, $"ppt/{kind}.xml");
        p.AddRel(main, "theme", "ppt/theme/theme1.xml");

        var now = DateTime.UtcNow.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);
        var by = XmlText.Content(author);
        p.SetText("docProps/core.xml", PresentationWriter.Declaration
            + "<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:dcmitype=\"http://purl.org/dc/dcmitype/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">"
            + $"<dc:creator>{by}</dc:creator><cp:lastModifiedBy>{by}</cp:lastModifiedBy><cp:revision>1</cp:revision><dcterms:created xsi:type=\"dcterms:W3CDTF\">{now}</dcterms:created><dcterms:modified xsi:type=\"dcterms:W3CDTF\">{now}</dcterms:modified></cp:coreProperties>",
            "application/vnd.openxmlformats-package.core-properties+xml");
        p.SetText("docProps/app.xml", PresentationWriter.Declaration
            + "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"><Application>BetterNotepad</Application><Slides>1</Slides><Notes>0</Notes><HiddenSlides>0</HiddenSlides><AppVersion>16.0000</AppVersion></Properties>",
            "application/vnd.openxmlformats-officedocument.extended-properties+xml");
        // opened again from its bytes, the package tells what is added from now on from what it began with
        using (p) return OfficePackage.Open(p.ToBytes());
    }

    private static string Emu(long v) => v.ToString(CultureInfo.InvariantCulture);

    private static string At(long x, long y, long w, long h) => PageXml.Transform(new ShapeBox(x, y, w, h));

    private static string Paragraph(string text, string language, int level = 0) =>
        $"<a:p>{(level == 0 ? "" : $"<a:pPr lvl=\"{level}\"/>")}<a:r><a:rPr lang=\"{XmlText.Attr(language)}\"/><a:t>{XmlText.Content(text)}</a:t></a:r></a:p>";

    /// <summary>Nine levels of ordinary text: what shapes get that are no placeholders.</summary>
    internal static string PlainStyles(string language) => $"<a:defPPr><a:defRPr lang=\"{XmlText.Attr(language)}\"/></a:defPPr>" + string.Concat(Enumerable.Range(0, 9).Select(static i =>
        $"<a:lvl{i + 1}pPr marL=\"{Emu(i * 457200L)}\" algn=\"l\" defTabSz=\"914400\" rtl=\"0\" eaLnBrk=\"1\" latinLnBrk=\"0\" hangingPunct=\"1\"><a:defRPr sz=\"1800\" kern=\"1200\"><a:solidFill><a:schemeClr val=\"tx1\"/></a:solidFill><a:latin typeface=\"+mn-lt\"/><a:ea typeface=\"+mn-ea\"/><a:cs typeface=\"+mn-cs\"/></a:defRPr></a:lvl{i + 1}pPr>"));

    private static string Footers(FileTexts t, string language, int firstId, bool places)
    {
        const string gray = "<a:solidFill><a:schemeClr val=\"tx1\"><a:tint val=\"75000\"/></a:schemeClr></a:solidFill>";
        string One(int id, string name, string ph, long x, long w, string align, string content) => PageXml.Placeholder(id, name + " " + (id - 1), ph, places ? At(x, 6356350, w, 365125) + "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>" : "",
            places ? "<a:bodyPr vert=\"horz\" lIns=\"91440\" tIns=\"45720\" rIns=\"91440\" bIns=\"45720\" rtlCol=\"0\" anchor=\"ctr\"/>" : "<a:bodyPr/>", places ? $"<a:lvl1pPr algn=\"{align}\"><a:defRPr sz=\"1200\">{gray}</a:defRPr></a:lvl1pPr>" : "", content);
        var end = $"<a:endParaRPr lang=\"{XmlText.Attr(language)}\"/></a:p>";
        // the master counts them 2, 3, 4; layouts 10, 11, 12
        uint d = places ? 2u : 10, f = places ? 3u : 11, n = places ? 4u : 12;
        return One(firstId, t.Date, PageXml.Ph("dt", d, "half"), 838200, 2743200, "l", "<a:p>" + PageXml.Field("datetimeFigureOut", language, DateTime.Now.ToString("d", CultureInfo.InvariantCulture)) + end)
            + One(firstId + 1, t.Footer, PageXml.Ph("ftr", f, "quarter"), 4038600, 4114800, "ctr", "<a:p>" + end)
            + One(firstId + 2, t.Number, PageXml.Ph("sldNum", n, "quarter"), 8610600, 2743200, "r", "<a:p>" + PageXml.Field("slidenum", language, "‹#›") + end);
    }

    private static string Master(FileTexts t, string language, int layouts)
    {
        const string body = "<a:bodyPr vert=\"horz\" lIns=\"91440\" tIns=\"45720\" rIns=\"91440\" bIns=\"45720\" rtlCol=\"0\"";
        const string rect = "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>";
        var shapes = PageXml.Placeholder(2, t.Title + " 1", PageXml.Ph("title", 0), At(838200, 365125, 10515600, 1325563) + rect, body + " anchor=\"ctr\">" + Fit + "</a:bodyPr>", "", Paragraph(t.EditTitle, language))
            + PageXml.Placeholder(3, t.Text + " 2", PageXml.Ph("body", 1), At(838200, 1825625, 10515600, 4351338) + rect, body + ">" + Fit + "</a:bodyPr>", "", string.Concat(t.EditText.Select((s, i) => Paragraph(s, language, i))))
            + Footers(t, language, 4, true);
        const string fonts = "<a:solidFill><a:schemeClr val=\"tx1\"/></a:solidFill><a:latin typeface=\"+mn-lt\"/><a:ea typeface=\"+mn-ea\"/><a:cs typeface=\"+mn-cs\"/>";
        const string usual = "algn=\"l\" defTabSz=\"914400\" rtl=\"0\" eaLnBrk=\"1\" latinLnBrk=\"0\" hangingPunct=\"1\"";
        int[] sizes = [2800, 2400, 2000, 1800, 1800, 1800, 1800, 1800, 1800];
        var styles = $"<p:txStyles><p:titleStyle><a:lvl1pPr {usual}><a:lnSpc><a:spcPct val=\"90000\"/></a:lnSpc><a:spcBef><a:spcPct val=\"0\"/></a:spcBef><a:buNone/><a:defRPr sz=\"4400\" kern=\"1200\">{fonts.Replace("+mn", "+mj", StringComparison.Ordinal)}</a:defRPr></a:lvl1pPr></p:titleStyle><p:bodyStyle>"
            + string.Concat(sizes.Select((size, i) => $"<a:lvl{i + 1}pPr marL=\"{Emu(228600 + i * 457200L)}\" indent=\"-228600\" {usual}><a:lnSpc><a:spcPct val=\"90000\"/></a:lnSpc><a:spcBef><a:spcPts val=\"{(i == 0 ? 1000 : 500)}\"/></a:spcBef><a:buFont typeface=\"Arial\" panose=\"020B0604020202020204\" pitchFamily=\"34\" charset=\"0\"/><a:buChar char=\"•\"/><a:defRPr sz=\"{size}\" kern=\"1200\">{fonts}</a:defRPr></a:lvl{i + 1}pPr>"))
            + $"</p:bodyStyle><p:otherStyle>{PlainStyles(language)}</p:otherStyle></p:txStyles>";
        var list = string.Concat(Enumerable.Range(0, layouts).Select(static i => string.Create(CultureInfo.InvariantCulture, $"<p:sldLayoutId id=\"{2147483649 + i}\" r:id=\"rId{i + 1}\"/>")));
        return PageXml.Page("p:sldMaster", "", "", "<p:bg><p:bgRef idx=\"1001\"><a:schemeClr val=\"bg1\"/></p:bgRef></p:bg>", shapes,
            "<p:clrMap bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/>"
            + $"<p:sldLayoutIdLst>{list}</p:sldLayoutIdLst>" + styles);
    }

    private static List<string> Layouts(FileTexts t, string language)
    {
        const string gray = "<a:solidFill><a:schemeClr val=\"tx1\"><a:tint val=\"75000\"/></a:schemeClr></a:solidFill>";
        var all = string.Concat(t.EditText.Select((s, i) => Paragraph(s, language, i)));
        var first = Paragraph(t.EditText[0], language);
        // text without bullets, smaller from level to level
        static string Plain(string attributes, string inside, params int[] sizes) => string.Concat(Enumerable.Range(0, 9).Select(i =>
            $"<a:lvl{i + 1}pPr marL=\"{Emu(i * 457200L)}\" indent=\"0\"{attributes}><a:buNone/><a:defRPr sz=\"{sizes[Math.Min(i, sizes.Length - 1)]}\"{(inside == "b" ? " b=\"1\"/>" : inside.Length == 0 ? "/>" : ">" + inside + "</a:defRPr>")}</a:lvl{i + 1}pPr>"));
        static string Sizes(params int[] sizes) => string.Concat(Enumerable.Range(0, 9).Select(i => $"<a:lvl{i + 1}pPr><a:defRPr sz=\"{sizes[Math.Min(i, sizes.Length - 1)]}\"/></a:lvl{i + 1}pPr>"));
        string Title(string place = "", string body = "<a:bodyPr/>", string styles = "", string type = "title") => PageXml.Placeholder(2, t.Title + " 1", PageXml.Ph(type, 0), place, body, styles, Paragraph(t.EditTitle, language));
        const string bottom = "<a:bodyPr anchor=\"b\"/>";
        string size32 = "<a:lvl1pPr><a:defRPr sz=\"3200\"/></a:lvl1pPr>", caption = Plain("", "", 1600, 1400, 1200, 1000);

        return
        [
            Layout(0, "title", Title(At(1524000, 1122363, 9144000, 2387600), bottom, "<a:lvl1pPr algn=\"ctr\"><a:defRPr sz=\"6000\"/></a:lvl1pPr>", "ctrTitle")
                + PageXml.Placeholder(3, t.Subtitle + " 2", PageXml.Ph("subTitle", 1), At(1524000, 3602038, 9144000, 1655762), "<a:bodyPr/>", Plain(" algn=\"ctr\"", "", 2400, 2000, 1800, 1600), Paragraph(t.EditSubtitle, language)), 4),
            Layout(1, "obj", Title() + PageXml.Placeholder(3, t.Content + " 2", PageXml.Ph("obj", 1), "", "<a:bodyPr/>", "", all), 4),
            Layout(2, "secHead", Title(At(831850, 1709738, 10515600, 2852737), bottom, "<a:lvl1pPr><a:defRPr sz=\"6000\"/></a:lvl1pPr>")
                + PageXml.Placeholder(3, t.Text + " 2", PageXml.Ph("body", 1), At(831850, 4589463, 10515600, 1500187), "<a:bodyPr/>", Plain("", gray, 2400, 2000, 1800, 1600), first), 4),
            Layout(3, "twoObj", Title() + PageXml.Placeholder(3, t.Content + " 2", PageXml.Ph("obj", 1, "half"), At(838200, 1825625, 5181600, 4351338), "<a:bodyPr/>", "", all)
                + PageXml.Placeholder(4, t.Content + " 3", PageXml.Ph("obj", 2, "half"), At(6172200, 1825625, 5181600, 4351338), "<a:bodyPr/>", "", all), 5),
            Layout(4, "twoTxTwoObj", Title(At(839788, 365125, 10515600, 1325563)) + PageXml.Placeholder(3, t.Text + " 2", PageXml.Ph("body", 1), At(839788, 1681163, 5157787, 823912), bottom, Plain("", "b", 2400, 2000, 1800, 1600), first)
                + PageXml.Placeholder(4, t.Content + " 3", PageXml.Ph("obj", 2, "half"), At(839788, 2505075, 5157787, 3684588), "<a:bodyPr/>", "", all)
                + PageXml.Placeholder(5, t.Text + " 4", PageXml.Ph("body", 3, "quarter"), At(6172200, 1681163, 5183188, 823912), bottom, Plain("", "b", 2400, 2000, 1800, 1600), first)
                + PageXml.Placeholder(6, t.Content + " 5", PageXml.Ph("obj", 4, "quarter"), At(6172200, 2505075, 5183188, 3684588), "<a:bodyPr/>", "", all), 7),
            Layout(5, "titleOnly", Title(), 3),
            Layout(6, "blank", "", 2),
            Layout(7, "objTx", Title(At(839788, 457200, 3932237, 1600200), bottom, size32) + PageXml.Placeholder(3, t.Content + " 2", PageXml.Ph("obj", 1), At(5183188, 987425, 6172200, 4873625), "<a:bodyPr/>", Sizes(3200, 2800, 2400, 2000), all)
                + PageXml.Placeholder(4, t.Text + " 3", PageXml.Ph("body", 2, "half"), At(839788, 2057400, 3932237, 3811588), "<a:bodyPr/>", caption, first), 5),
            Layout(8, "picTx", Title(At(839788, 457200, 3932237, 1600200), bottom, size32)
                + PageXml.Placeholder(3, t.Picture + " 2", PageXml.Ph("pic", 1), At(5183188, 987425, 6172200, 4873625), "<a:bodyPr/>", Plain("", "", 3200, 2800, 2400, 2000), Paragraph(t.EditPicture, language))
                + PageXml.Placeholder(4, t.Text + " 3", PageXml.Ph("body", 2, "half"), At(839788, 2057400, 3932237, 3811588), "<a:bodyPr/>", caption, first), 5),
            Layout(9, "vertTx", Title() + PageXml.Placeholder(3, t.VerticalText + " 2", PageXml.Ph("body", 1, vertical: true), "", "<a:bodyPr vert=\"eaVert\"/>", "", all), 4),
            Layout(10, "vertTitleAndTx", PageXml.Placeholder(2, t.VerticalTitle + " 1", PageXml.Ph("title", 0, vertical: true), At(8724900, 365125, 2628900, 5811838), "<a:bodyPr vert=\"eaVert\"/>", "", Paragraph(t.EditTitle, language))
                + PageXml.Placeholder(3, t.VerticalText + " 2", PageXml.Ph("body", 1, vertical: true), At(838200, 365125, 7734300, 5811838), "<a:bodyPr vert=\"eaVert\"/>", "", all), 4),
        ];

        string Layout(int index, string type, string shapes, int next) => PageXml.Page("p:sldLayout", $" type=\"{type}\" preserve=\"1\"", t.Layouts[index], "", shapes + Footers(t, language, next, false), PageXml.MasterColors);
    }
}
