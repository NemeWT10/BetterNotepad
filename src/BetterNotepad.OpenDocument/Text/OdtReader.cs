using System.Globalization;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;

namespace BetterNotepad.OpenDocument.Text;

/// <summary>
/// Turns an OpenDocument text into a docx package: styles, lists, pages, the text with everything in it. The XML of Word is written directly;
/// what belongs together is in files of its own (styles, lists, pages, paragraphs, tables, fields, frames).
/// </summary>
internal sealed partial class OdtReader
{
    private const string Main = "word/document.xml", Type = "application/vnd.openxmlformats-officedocument.wordprocessingml.", Head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";

    private const string Names = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
        + "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
        + "xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\" xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\" "
        + "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\" "
        + "xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" "
        + "xmlns:w15=\"http://schemas.microsoft.com/office/word/2012/wordml\" xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" "
        + "xmlns:asvg=\"http://schemas.microsoft.com/office/drawing/2016/SVG/main\" mc:Ignorable=\"w14 w15\"";

    private readonly OdfDocument _document;
    private readonly OdfStyles _styles;
    private readonly OdtProps _props;
    private readonly OfficePackage _package = OfficePackage.CreateEmpty();
    private readonly OdfPictures _pictures;
    private readonly OdfLosses _losses;
    private readonly ForeignOptions _options;
    private readonly bool _tabsFromIndent, _fromWord;

    /// <summary>Numbers of bookmarks, revisions and drawings: one row for all of them.</summary>
    private int _ids;

    private OdtReader(OdfDocument document, ForeignOptions options, OdfLosses losses)
    {
        (_document, _options, _losses) = (document, options, losses);
        _styles = new OdfStyles(document);
        _props = new OdtProps(_styles);
        _pictures = new OdfPictures(_package, "word/media/");
        _fromWord = document.MetaRoot.Child("office:meta")?.Child("meta:generator")?.Text.StartsWith("MicrosoftOffice", StringComparison.Ordinal) == true;
        _tabsFromIndent = Setting("TabsRelativeToIndent") != "false";
    }

    public static byte[] Read(OdfPackage file, ForeignOptions options, OdfLosses losses)
    {
        var reader = new OdtReader(file.Document, options, losses);
        reader.Run();
        OdfMeta.Read(file.Document, reader._package);
        OdfKept.Read(file, reader._package);
        return reader._package.ToBytes();
    }

    /// <summary>A setting of the program that wrote the file, wherever it stands.</summary>
    private string? Setting(string name) =>
        _document.SettingsRoot.Child("office:settings")?.Descendants().FirstOrDefault(i => i.Name == "config:config-item" && i["config:name"] == name)?.Text;

    private void Run()
    {
        if (_document.Body is not { Name: "office:text" } body) throw new InvalidDataException("The document has no text.");
        _package.AddRel("", "officeDocument", Main);
        ReadTrackedChanges(body);
        ReadStyleIds();
        ReadPages();
        CollectReferences(body);
        var story = new Story(this, Main, OdfScope.Content, StoryPlace.Body);
        story.Blocks(body);
        var last = story.Finish();
        _package.SetText(Main, $"{Head}<w:document {Names}>{Background()}<w:body>{story.Xml}{last}</w:body></w:document>", Type + "document.main+xml");
        WriteNotes();
        WriteComments();
        Part("word/styles.xml", "styles", "styles", StylesXml()); // may still add lists
        if (NumberingXml() is { } numbering) Part("word/numbering.xml", "numbering", "numbering", numbering);
        Part("word/fontTable.xml", "fontTable", "fontTable", FontsXml());
        Part("word/settings.xml", "settings", "settings", SettingsXml());
    }

    private void Part(string name, string kind, string type, string xml)
    {
        _package.SetText(name, Head + xml, Type + type + "+xml");
        _package.AddRel(Main, kind, name);
    }

    private string FontsXml()
    {
        var sb = new StringBuilder($"<w:fonts {Names}>");
        foreach (var f in _styles.Fonts.DistinctBy(f => f.Family, StringComparer.OrdinalIgnoreCase))
        {
            var family = f.Generic switch { "roman" => "roman", "swiss" => "swiss", "modern" => "modern", "script" => "script", "decorative" => "decorative", _ => "auto" };
            sb.Append($"<w:font w:name=\"{XmlText.Attr(f.Family)}\">").Append(f.Charset == "x-symbol" ? "<w:charset w:val=\"02\"/>" : "").Append($"<w:family w:val=\"{family}\"/><w:pitch w:val=\"{(f.Pitch == "fixed" ? "fixed" : "variable")}\"/></w:font>");
        }
        return sb.Append("</w:fonts>").ToString();
    }

    private string SettingsXml()
    {
        var sb = new StringBuilder($"<w:settings {Names}>");
        if (_background is not null) sb.Append("<w:displayBackgroundShape/>");
        if (_mirrored) sb.Append("<w:mirrorMargins/>");
        if (_document.Body!.Child("text:tracked-changes")?.Bool("text:track-changes") == true) sb.Append("<w:trackRevisions/>");
        var tab = OdfUnits.Twips(_styles.Default("paragraph")?.Element.Child("style:paragraph-properties")?["style:tab-stop-distance"]) is > 0 and var t ? t : 709;
        sb.Append(CultureInfo.InvariantCulture, $"<w:defaultTabStop w:val=\"{tab}\"/>");
        if (_hyphenates) sb.Append("<w:autoHyphenation/><w:hyphenationZone w:val=\"425\"/>");
        if (_evenPages) sb.Append("<w:evenAndOddHeaders/>");
        sb.Append(NotesSettings("footnote", _footnotes.Count > 0)).Append(NotesSettings("endnote", _endnotes.Count > 0));
        sb.Append("<w:compat>");
        foreach (var (name, value) in new[] { ("compatibilityMode", 15), ("overrideTableStyleFontSizeAndJustification", 1), ("enableOpenTypeFeatures", 1), ("doNotFlipMirrorIndents", 1), ("differentiateMultirowTableHeaders", 1), ("useWord2013TrackBottomHyphenation", 0) })
            sb.Append($"<w:compatSetting w:name=\"{name}\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"{value}\"/>");
        sb.Append("</w:compat>");
        var language = _styles.Get(_styles.Default("paragraph"), "style:text-properties", "fo:language");
        if (language is { Length: > 0 } and not ("none" or "zxx"))
        {
            // tab stops for numbers name the sign they stand at
            var sign = _document.StylesRoot.Descendants().Concat(_document.ContentRoot.Child("office:automatic-styles")?.Descendants() ?? []).FirstOrDefault(e => e.Name == "style:tab-stop" && e["style:type"] == "char")?["style:char"];
            var comma = sign is "," or "." ? sign == "," : language is "pl" or "de" or "fr" or "es" or "it" or "cs" or "sk" or "ru" or "uk" or "nl" or "sv" or "nb" or "da" or "fi" or "pt" or "hu";
            sb.Append(comma ? "<w:decimalSymbol w:val=\",\"/><w:listSeparator w:val=\";\"/>" : "<w:decimalSymbol w:val=\".\"/><w:listSeparator w:val=\",\"/>");
        }
        return sb.Append("</w:settings>").ToString();
    }

    private static string N(double v) => v.ToString(CultureInfo.InvariantCulture);

    private static string A(string s) => XmlText.Attr(s);
}

/// <summary>Where a text stands: some things only the body can have, others not a header.</summary>
internal enum StoryPlace : byte { Body, Header, Note, Comment, TextBox }
