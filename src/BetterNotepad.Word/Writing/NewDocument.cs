using System.Globalization;
using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Word.Writing;

/// <summary>
/// An empty document as Word 2013–2021 makes it: A4, Calibri 11, line spacing 1.08, 8 pt after paragraphs, the usual styles under
/// their built-in names. Read it with <see cref="Reading.WordReader"/> like any file.
/// </summary>
public static class NewDocument
{
    private const string Main = "application/vnd.openxmlformats-officedocument.wordprocessingml.";

    /// <param name="language">The proofing language: "pl-PL", "en-US"… (decides the default margins and tab distance too).</param>
    /// <param name="author">Written as the author; empty = nobody.</param>
    public static OfficePackage Create(string language = "en-US", string author = "")
    {
        var polish = language.StartsWith("pl", StringComparison.OrdinalIgnoreCase);
        int margin = polish ? 1417 : 1440, header = polish ? 708 : 720;
        var p = OfficePackage.CreateEmpty();
        var section = string.Create(CultureInfo.InvariantCulture,
            $"<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"{margin}\" w:right=\"{margin}\" w:bottom=\"{margin}\" w:left=\"{margin}\" w:header=\"{header}\" w:footer=\"{header}\" w:gutter=\"0\"/><w:cols w:space=\"{header}\"/><w:docGrid w:linePitch=\"360\"/></w:sectPr>");
        p.SetText("word/document.xml", With("w:document", "<w:body><w:p/>" + section + "</w:body>"), Main + "document.main+xml");
        p.SetText("word/styles.xml", With("w:styles",
            "<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme=\"minorHAnsi\" w:eastAsiaTheme=\"minorHAnsi\" w:hAnsiTheme=\"minorHAnsi\" w:cstheme=\"minorBidi\"/><w:sz w:val=\"22\"/><w:szCs w:val=\"22\"/><w:lang w:val=\""
            + XmlText.Attr(language) + "\" w:eastAsia=\"en-US\" w:bidi=\"ar-SA\"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after=\"160\" w:line=\"259\" w:lineRule=\"auto\"/></w:pPr></w:pPrDefault></w:docDefaults>"
            + Latent() + BuiltInStyles.CommonXml()), Main + "styles+xml");
        p.SetText("word/settings.xml", With("w:settings",
            $"<w:zoom w:percent=\"100\"/><w:defaultTabStop w:val=\"{header.ToString(CultureInfo.InvariantCulture)}\"/>" + (polish ? "<w:hyphenationZone w:val=\"425\"/>" : "")
                + "<w:characterSpacingControl w:val=\"doNotCompress\"/><w:compat>"
            + string.Concat(new[]
            {
                ("compatibilityMode", 15), ("overrideTableStyleFontSizeAndJustification", 1), ("enableOpenTypeFeatures", 1), ("doNotFlipMirrorIndents", 1), ("differentiateMultirowTableHeaders", 1),
                ("useWord2013TrackBottomHyphenation", 0),
            }.Select(c => $"<w:compatSetting w:name=\"{c.Item1}\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"{c.Item2}\"/>"))
            + $"</w:compat><w:themeFontLang w:val=\"{XmlText.Attr(language)}\"/><w:clrSchemeMapping w:bg1=\"light1\" w:t1=\"dark1\" w:bg2=\"light2\" w:t2=\"dark2\" w:accent1=\"accent1\" w:accent2=\"accent2\" w:accent3=\"accent3\" w:accent4=\"accent4\" w:accent5=\"accent5\" w:accent6=\"accent6\" w:hyperlink=\"hyperlink\" w:followedHyperlink=\"followedHyperlink\"/>"
            + (polish ? "<w:decimalSymbol w:val=\",\"/><w:listSeparator w:val=\";\"/>" : "<w:decimalSymbol w:val=\".\"/><w:listSeparator w:val=\",\"/>")), Main + "settings+xml");
        p.SetText("word/fontTable.xml", With("w:fonts",
            Font("Calibri", "020F0502020204030204", "swiss") + Font("Times New Roman", "02020603050405020304", "roman") + Font("Calibri Light", "020F0302020204030204", "swiss")), Main
                + "fontTable+xml");
        p.SetText("word/theme/theme1.xml", ThemeXml.Office, "application/vnd.openxmlformats-officedocument.theme+xml");
        var now = DateTime.UtcNow.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);
        var by = XmlText.Content(author);
        p.SetText("docProps/core.xml", Templates.Declaration
            + "<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:dcmitype=\"http://purl.org/dc/dcmitype/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">"
            + $"<dc:creator>{by}</dc:creator><cp:lastModifiedBy>{by}</cp:lastModifiedBy><cp:revision>1</cp:revision><dcterms:created xsi:type=\"dcterms:W3CDTF\">{now}</dcterms:created><dcterms:modified xsi:type=\"dcterms:W3CDTF\">{now}</dcterms:modified></cp:coreProperties>",
            "application/vnd.openxmlformats-package.core-properties+xml");
        p.SetText("docProps/app.xml", Templates.Declaration
            + "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\"><Application>BetterNotepad</Application><DocSecurity>0</DocSecurity><AppVersion>16.0000</AppVersion></Properties>",
            "application/vnd.openxmlformats-officedocument.extended-properties+xml");
        p.AddRel("", "officeDocument", "word/document.xml");
        p.AddRel("", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml");
        p.AddRel("", "extended-properties", "docProps/app.xml");
        p.AddRel("word/document.xml", "styles", "word/styles.xml");
        p.AddRel("word/document.xml", "settings", "word/settings.xml");
        p.AddRel("word/document.xml", "fontTable", "word/fontTable.xml");
        p.AddRel("word/document.xml", "theme", "word/theme/theme1.xml");
        // opened again from its bytes, the package tells what is added from now on from what it began with
        using (p) return OfficePackage.Open(p.ToBytes());
    }

    private static string With(string root, string content)
    {
        var xml = Templates.Root(root, false);
        return xml.Insert(xml.LastIndexOf("</", StringComparison.Ordinal), content);
    }

    private static string Font(string name, string panose, string family) =>
        $"<w:font w:name=\"{name}\"><w:panose1 w:val=\"{panose}\"/><w:charset w:val=\"EE\"/><w:family w:val=\"{family}\"/><w:pitch w:val=\"variable\"/></w:font>";

    /// <summary>How Word lists the built-in styles that are not in the file yet.</summary>
    private static string Latent()
    {
        var sb = new StringBuilder("<w:latentStyles w:defLockedState=\"0\" w:defUIPriority=\"99\" w:defSemiHidden=\"0\" w:defUnhideWhenUsed=\"0\" w:defQFormat=\"0\" w:count=\"376\">");
        One("Normal", 0, false, true);
        for (var i = 1; i <= 9; i++) One($"heading {i}", 9, i > 1, true);
        for (var i = 1; i <= 9; i++) One($"toc {i}", 39, true, false);
        foreach (var n in new[] { "footnote text", "annotation text", "header", "footer", "table of figures", "footnote reference", "annotation reference", "page number", "endnote reference",
            "endnote text", "Hyperlink", "FollowedHyperlink" })
            One(n, 99, true, false);
        One("caption", 35, true, true);
        One("Title", 10, false, true);
        One("Default Paragraph Font", 1, true, false);
        One("Subtitle", 11, false, true);
        One("Strong", 22, false, true);
        One("Emphasis", 20, false, true);
        One("Table Grid", 39, false, false);
        One("Placeholder Text", 99, true, false);
        One("No Spacing", 1, false, true);
        One("List Paragraph", 34, false, true);
        One("Quote", 29, false, true);
        One("Intense Quote", 30, false, true);
        One("Subtle Emphasis", 19, false, true);
        One("Intense Emphasis", 21, false, true);
        One("Book Title", 33, false, true);
        One("TOC Heading", 39, true, true);
        return sb.Append("</w:latentStyles>").ToString();

        void One(string name, int priority, bool hidden, bool quick)
        {
            sb.Append(CultureInfo.InvariantCulture, $"<w:lsdException w:name=\"{name}\"");
            if (hidden) sb.Append(" w:semiHidden=\"1\"");
            if (priority != 99) sb.Append(CultureInfo.InvariantCulture, $" w:uiPriority=\"{priority}\"");
            if (hidden) sb.Append(" w:unhideWhenUsed=\"1\"");
            if (quick) sb.Append(" w:qFormat=\"1\"");
            sb.Append("/>");
        }
    }
}
