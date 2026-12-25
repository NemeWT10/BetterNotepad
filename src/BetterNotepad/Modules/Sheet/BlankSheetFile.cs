using System.Globalization;
using BetterNotepad.Modules.Office;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet;

namespace BetterNotepad.Modules.Sheet;

/// <summary>A new, empty workbook with one sheet in the chosen font. The author is what the user set, nothing else is known about them.</summary>
internal static class BlankSheetFile
{
    private const string UsualFont = "<sz val=\"11\"/><color theme=\"1\"/><name val=\"Calibri\"/><family val=\"2\"/><scheme val=\"minor\"/>";

    public static byte[] Create(OfficeNewOptions o)
    {
        using var book = Workbook.New(SheetCulture.From(CultureInfo.CurrentCulture, o.Polish));
        var p = book.Package;
        if (o.Author.Length > 0)
        {
            const string core = "docProps/core.xml";
            p.SetText(core, "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" "
                + $"xmlns:dc=\"http://purl.org/dc/elements/1.1/\"><dc:creator>{XmlText.Content(o.Author)}</dc:creator></cp:coreProperties>", "application/vnd.openxmlformats-package.core-properties+xml");
            p.AddRel("", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", core);
        }
        if (o is { FontName: "Calibri", FontSize: 11 }) return p.ToBytes();
        var size = o.FontSize.ToString(CultureInfo.InvariantCulture);
        p.SetText("xl/styles.xml", p.ReadText("xl/styles.xml").Replace(UsualFont, $"<sz val=\"{size}\"/><color theme=\"1\"/><name val=\"{XmlText.Attr(o.FontName)}\"/><family val=\"2\"/>", StringComparison.Ordinal));
        var row = (Math.Ceiling(o.FontSize * 1.36 * 4 / 3) * 3 / 4).ToString(CultureInfo.InvariantCulture); // whole pixels: 15 pt for 11 pt text
        const string sheet = "xl/worksheets/sheet1.xml";
        p.SetText(sheet, p.ReadText(sheet).Replace("defaultRowHeight=\"15\"", $"defaultRowHeight=\"{row}\"", StringComparison.Ordinal));
        return p.ToBytes();
    }
}
