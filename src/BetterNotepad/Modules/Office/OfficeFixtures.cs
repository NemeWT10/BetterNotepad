using System.IO;
using System.IO.Compression;
using System.Text;

namespace BetterNotepad.Modules.Office;

/// <summary>
/// Word and Excel files made in code for the self test and the snapshots: nothing comes from outside the project. Written as
/// plain zips, without the Office assemblies (the self test checks when those are loaded).
/// </summary>
internal static class OfficeFixtures
{
    private const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    private const string Word = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
    private const string Sheet = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
    private const string WordNs = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    /// <summary>A real Excel 97 workbook: "Nazwa", "Zażółć gęślą jaźń", 1234.5…</summary>
    private const string OldXls = "H4sIAAAAAAACCu1Wy0ocQRQ9t/qho87oSBB0oe2IOxGzC4IyyrhxEYIbRVcKIj5QEEEUwWzcC/MFQT9AN250MeDGRSD5BLOIPxBDCOi0p6qrGV8L36DOaU5V9+16zZxTt/rnj/Txt92mX7iGXjgohgn4l2JiaVAHKPtcDMMwDodlvCqck0VL12pZxvvBEBZ4LSHAAOZZL2IF90EDPInHkjv2cXThRvfDnH0Rs5gw65jFfVEPJZd/z137HTp4Mjxk/qfEY+bXmimriZbEI3XOryAryQRZRVaTNWSSTJG15VzxJpCo5EHue9hPfteSG+376Ygdt4d7yyCL4JP1yoj6iCYcac+tb9rt7kkfd/A0xjGHl3h7oG6+bXZbsE1vShs60MarC51kF9NaBqvolwyO8cF0+xsGwGls/0JQjj9PXPjflxDHU7fGPYp3PZ5XTEdfEW7wS/OfkdyVHMWexyTO0G2SljIJSz4zvIpllmnIKKs1+UPNKyTAFBplTOZolgAzupnkRKezyPZ1V2wPlSodT6Y8N6kvSnbxk/BJ+9NRKVOnowUP5rNRRPSXscb/31kfrWaNtbbNVja6qUaOXQumcHzaVZlhNb7kT2yjJNr1aChIISMuelU99vxoP5ZQ9djD4wJq4iqtAAwAAA==";

    public static readonly string[] Letter =
    [
        "Quarterly report", "The notebook team shipped three releases this quarter. Every one of them went out on the day it was planned for.",
        "Zażółć gęślą jaźń — Polish letters, “quotes” and an em dash.", "Next steps: pages, pictures, tables. Then the final measurements.",
    ];

    public static void WriteDocx(string path, IEnumerable<string>? lines = null, string main = "document.main+xml") => Zip(path,
        Types((".png", "image/png"), ("/word/document.xml", main.Contains('/') ? main : Word + main), ("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml"), ("/customXml/item1.xml", "application/xml")),
        ("_rels/.rels", Rels(("rId1", Rel + "officeDocument", "word/document.xml"), ("rId2", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml"))),
        ("word/document.xml", $"<w:document {WordNs}><w:body>{string.Concat((lines ?? Letter).Select(l => $"<w:p><w:r><w:t xml:space=\"preserve\">{Escape(l)}</w:t></w:r></w:p>"))}<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/></w:sectPr></w:body></w:document>"),
        ("word/_rels/document.xml.rels", Rels(("rId7", Rel + "customXml", "../customXml/item1.xml"))),
        ("customXml/item1.xml", "<keep xmlns=\"urn:test\">this part means nothing to the app</keep>"),
        ("docProps/core.xml", "<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\"><dc:title>Quarterly report</dc:title><dc:creator>Jan Kowalski</dc:creator></cp:coreProperties>"));

    /// <summary>A document with a (dummy) macro project.</summary>
    public static void WriteDocm(string path) => Zip(path,
        Types((".bin", "application/vnd.ms-office.vbaProject"), ("/word/document.xml", "application/vnd.ms-word.document.macroEnabled.main+xml"), ("/word/vbaData.xml", "application/vnd.ms-word.vbaData+xml")),
        ("_rels/.rels", Rels(("rId1", Rel + "officeDocument", "word/document.xml"))),
        ("word/document.xml", $"<w:document {WordNs}><w:body><w:p><w:r><w:t>With macros</w:t></w:r></w:p></w:body></w:document>"),
        ("word/_rels/document.xml.rels", Rels(("rId1", "http://schemas.microsoft.com/office/2006/relationships/vbaProject", "vbaProject.bin"))),
        ("word/_rels/vbaProject.bin.rels", Rels(("rId1", "http://schemas.microsoft.com/office/2006/relationships/wordVbaData", "vbaData.xml"))),
        ("word/vbaProject.bin", "not a real project"), ("word/vbaData.xml", "<x/>"));

    public static void WriteXlsx(string path, int rows = 12)
    {
        var data = new StringBuilder("<row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c><c r=\"B1\" t=\"s\"><v>1</v></c><c r=\"C1\" t=\"s\"><v>2</v></c></row>");
        for (var r = 2; r <= rows + 1; r++) data.Append($"<row r=\"{r}\"><c r=\"A{r}\" t=\"inlineStr\"><is><t>Item {r - 1}</t></is></c><c r=\"B{r}\"><v>{r * 3}</v></c><c r=\"C{r}\"><v>{r * 12.5:0.0}</v></c></row>".Replace(',', '.'));
        Zip(path,
            Types(("/xl/workbook.xml", Sheet + "sheet.main+xml"), ("/xl/worksheets/sheet1.xml", Sheet + "worksheet+xml"), ("/xl/sharedStrings.xml", Sheet + "sharedStrings+xml")),
            ("_rels/.rels", Rels(("rId1", Rel + "officeDocument", "xl/workbook.xml"))),
            ("xl/workbook.xml", "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets><sheet name=\"Budget\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>"),
            ("xl/_rels/workbook.xml.rels", Rels(("rId1", Rel + "worksheet", "worksheets/sheet1.xml"), ("rId2", Rel + "sharedStrings", "sharedStrings.xml"))),
            ("xl/worksheets/sheet1.xml", $"<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>{data}</sheetData></worksheet>"),
            ("xl/sharedStrings.xml", "<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"3\" uniqueCount=\"3\"><si><t>Name; what</t></si><si><t>Pieces</t></si><si><r><t>Pri</t></r><r><t>ce</t></r></si></sst>"));
    }

    public static void WriteOldXls(string path)
    {
        using var from = new GZipStream(new MemoryStream(Convert.FromBase64String(OldXls)), CompressionMode.Decompress);
        using var to = File.Create(path);
        from.CopyTo(to);
    }

    /// <summary>Starts like a docx and ends in the middle.</summary>
    public static void WriteDamaged(string path)
    {
        WriteDocx(path);
        var b = File.ReadAllBytes(path);
        File.WriteAllBytes(path, b[..(b.Length / 2)]);
    }

    /// <summary>The unpacked parts of a package by name.</summary>
    public static Dictionary<string, byte[]> Parts(string path)
    {
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        using var zip = new ZipArchive(fs);
        return zip.Entries.ToDictionary(e => e.FullName, e =>
        {
            using var s = e.Open();
            var ms = new MemoryStream();
            s.CopyTo(ms);
            return ms.ToArray();
        });
    }

    internal static string Escape(string s) => s.Replace("&", "&amp;").Replace("<", "&lt;");

    internal static (string, string) Types(params (string Name, string Type)[] types) => ("[Content_Types].xml",
        "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
        + string.Concat(types.Select(t => t.Name[0] == '.' ? $"<Default Extension=\"{t.Name[1..]}\" ContentType=\"{t.Type}\"/>" : $"<Override PartName=\"{t.Name}\" ContentType=\"{t.Type}\"/>")) + "</Types>");

    internal static string Rels(params (string Id, string Type, string Target)[] rels) =>
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + string.Concat(rels.Select(r => $"<Relationship Id=\"{r.Id}\" Type=\"{r.Type}\" Target=\"{r.Target}\"/>")) + "</Relationships>";

    internal static void Zip(string path, params (string Name, string Content)[] parts)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        using var zip = new ZipArchive(File.Create(path), ZipArchiveMode.Create);
        foreach (var (name, content) in parts)
        {
            using var w = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
            if (content[0] == '<') w.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n");
            w.Write(content);
        }
    }
}
