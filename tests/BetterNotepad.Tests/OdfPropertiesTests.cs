using System.IO;
using System.IO.Compression;
using System.Text;
using BetterNotepad.Metadata;

namespace BetterNotepad.Tests;

/// <summary>Properties of OpenDocument files: shown, edited, taken out, with everything else in the file left as it is.</summary>
public sealed class OdfPropertiesTests
{
    private const string Ns = "urn:oasis:names:tc:opendocument:xmlns:";

    private static byte[] Odt(string? meta = null, bool locked = false, bool signed = false)
    {
        using var ms = new MemoryStream();
        using (var z = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            void Add(string name, string text, CompressionLevel how = CompressionLevel.Optimal)
            {
                using var s = z.CreateEntry(name, how).Open();
                s.Write(Encoding.UTF8.GetBytes(text));
            }
            Add("mimetype", "application/vnd.oasis.opendocument.text", CompressionLevel.NoCompression);
            Add("content.xml", $"<office:document-content xmlns:office=\"{Ns}office:1.0\"><office:body/></office:document-content>");
            Add("meta.xml", locked ? "\u0001\u0002 ciphertext" : $"<office:document-meta xmlns:office=\"{Ns}office:1.0\" xmlns:meta=\"{Ns}meta:1.0\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:xlink=\"http://www.w3.org/1999/xlink\"><office:meta>" + (meta ??
                "<dc:title>Umowa</dc:title><meta:initial-creator>Jan Wzór</meta:initial-creator><dc:creator>Ewa Wzór</dc:creator><meta:keyword>raz</meta:keyword><meta:keyword>dwa</meta:keyword><meta:creation-date>2026-05-04T10:20:30.123456789</meta:creation-date>"
                + "<meta:editing-duration>PT1H5M12S</meta:editing-duration><meta:template xlink:href=\"file:///C:/Users/jan/x.ott\"/><meta:document-statistic meta:page-count=\"3\"/><meta:user-defined meta:name=\"Klient\">ACME</meta:user-defined>"
                + "<meta:user-defined meta:name=\"Liczba\" meta:value-type=\"float\">5</meta:user-defined>") + "</office:meta></office:document-meta>");
            Add("settings.xml", $"<office:document-settings xmlns:office=\"{Ns}office:1.0\" xmlns:config=\"{Ns}config:1.0\"><config:config-item config:name=\"PrinterName\">Drukarka Jana</config:config-item><config:config-item config:name=\"Zoom\">90</config:config-item></office:document-settings>");
            Add("Thumbnails/thumbnail.png", "picture");
            if (signed) Add("META-INF/documentsignatures.xml", "<signatures/>");
            Add("META-INF/manifest.xml", $"<manifest:manifest xmlns:manifest=\"{Ns}manifest:1.0\"><manifest:file-entry manifest:full-path=\"meta.xml\">{(locked ? "<manifest:encryption-data/>" : "")}</manifest:file-entry><manifest:file-entry manifest:full-path=\"Thumbnails/thumbnail.png\"/></manifest:manifest>");
        }
        return ms.ToArray();
    }

    private static string Part(byte[] file, string name)
    {
        using var z = new ZipArchive(new MemoryStream(file));
        using var r = new StreamReader(z.GetEntry(name)!.Open());
        return r.ReadToEnd();
    }

    [Fact]
    public void Are_shown_under_the_names_of_Office_files()
    {
        var r = ContentOps.ReadBytes(Odt());
        Assert.Equal(MetadataFormat.Office, r.Format);
        Assert.Empty(r.Warnings);
        string? Of(string key) => r.Find("office." + key)?.Value;
        Assert.Equal(("Umowa", "Jan Wzór", "Ewa Wzór", "raz, dwa", "65", "3", "ACME"), (Of("Title"), Of("Author"), Of("LastModifiedBy"), Of("Keywords"), Of("TotalTime"), Of("Pages"), Of("custom.Klient")));
        Assert.StartsWith("2026-05-04T10:20:30", Of("Created"));
        Assert.True(r.Find("office.Template")!.Sensitive);
    }

    [Fact]
    public void Can_be_changed_one_by_one()
    {
        var result = new SetResult();
        var file = ContentOps.SetBytes(Odt(), new Dictionary<string, string?>
        {
            ["office.Title"] = "Aneks <1>", ["office.Author"] = "", ["office.Keywords"] = "trzy; cztery", ["office.Subject"] = "nowy", ["office.custom.Klient"] = "Inny", ["office.custom.Liczba"] = "6", ["office.Pages"] = "9", ["office.Created"] = "kiedyś",
        }, result)!;
        Assert.Equal(["office.Author", "office.Keywords", "office.Subject", "office.Title", "office.custom.Klient"], result.Applied.Order(StringComparer.Ordinal));
        Assert.Equal(("notEditable", "unknown", "invalidValue"), (result.Rejected["office.custom.Liczba"], result.Rejected["office.Pages"], result.Rejected["office.Created"]));
        var r = ContentOps.ReadBytes(file);
        Assert.Equal(("Aneks <1>", "", "trzy, cztery", "nowy", "Inny", "Ewa Wzór"), (r.Find("office.Title")!.Value, r.Find("office.Author")!.Value, r.Find("office.Keywords")!.Value, r.Find("office.Subject")!.Value, r.Find("office.custom.Klient")!.Value, r.Find("office.LastModifiedBy")!.Value));
        Assert.Equal(Part(Odt(), "content.xml"), Part(file, "content.xml"));
    }

    [Fact]
    public void Are_taken_out_with_the_preview_and_the_printer()
    {
        var removed = new List<string>();
        var file = ContentOps.StripBytes(Odt(), StripOptions.Everything, removed)!;
        Assert.Equal(["office.core", "office.custom", "office.printer", "office.thumbnail"], removed.Order(StringComparer.Ordinal));
        using (var z = new ZipArchive(new MemoryStream(file)))
        {
            // it must stay the first entry, not packed: that is how programs know the file
            Assert.Equal("mimetype", z.Entries[0].FullName);
            Assert.Equal(z.Entries[0].Length, z.Entries[0].CompressedLength);
            foreach (var e in z.Entries)
            {
                using var s = new StreamReader(e.Open());
                var text = s.ReadToEnd();
                Assert.DoesNotContain("Jan", text);
                Assert.DoesNotContain("Wzór", text);
                Assert.DoesNotContain("thumbnail", text);
            }
        }
        Assert.Contains("90", Part(file, "settings.xml"));
        Assert.Null(ContentOps.StripBytes(file, StripOptions.Everything, []));
    }

    [Fact]
    public void Of_a_file_with_a_password_stay_closed()
    {
        var file = Odt(locked: true);
        Assert.Contains("office.coreUnreadable", ContentOps.ReadBytes(file).Warnings);
        var result = new SetResult();
        Assert.Null(ContentOps.SetBytes(file, new Dictionary<string, string?> { ["office.Title"] = "x" }, result));
        Assert.Equal("notPresent", result.Rejected["office.Title"]);
        Assert.Equal(Part(file, "meta.xml"), Part(ContentOps.StripBytes(file, StripOptions.Everything, [])!, "meta.xml"));
    }

    /// <summary>A signature that no longer fits only alarms the reader: it goes with the first change, and only then.</summary>
    [Fact]
    public void Of_a_signed_file_take_the_signature_with_them()
    {
        var file = Odt(signed: true);
        Assert.True(ContentOps.ReadBytes(file).IsSigned);
        var removed = new List<string>();
        var clean = ContentOps.StripBytes(file, StripOptions.Everything, removed)!;
        Assert.Contains("office.signature", removed);
        Assert.False(ContentOps.ReadBytes(clean).IsSigned);
        Assert.False(ContentOps.ReadBytes(ContentOps.SetBytes(file, new Dictionary<string, string?> { ["office.Title"] = "x" }, new SetResult())!).IsSigned);
        Assert.Null(ContentOps.SetBytes(file, new Dictionary<string, string?> { ["office.Pages"] = "2" }, new SetResult()));
    }

    [Fact]
    public void Of_a_signed_Office_file_as_well()
    {
        using var ms = new MemoryStream();
        using (var z = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            void Add(string name, string text)
            {
                using var s = z.CreateEntry(name).Open();
                s.Write(Encoding.UTF8.GetBytes(text));
            }
            const string rel = "http://schemas.openxmlformats.org/package/2006/relationships";
            Add("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"xml\" ContentType=\"application/vnd.openxmlformats-officedocument.x+xml\"/><Override PartName=\"/_xmlsignatures/sig1.xml\" ContentType=\"s\"/></Types>");
            Add("_rels/.rels", $"<Relationships xmlns=\"{rel}\"><Relationship Id=\"a\" Type=\"{rel}/metadata/core-properties\" Target=\"docProps/core.xml\"/><Relationship Id=\"b\" Type=\"{rel}/digital-signature/origin\" Target=\"_xmlsignatures/origin.sigs\"/></Relationships>");
            Add("docProps/core.xml", "<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\"><dc:creator>Jan</dc:creator></cp:coreProperties>");
            Add("word/document.xml", "<d/>");
            Add("_xmlsignatures/origin.sigs", "");
            Add("_xmlsignatures/sig1.xml", "<s/>");
        }
        var file = ms.ToArray();
        Assert.True(ContentOps.ReadBytes(file).IsSigned);
        var clean = ContentOps.StripBytes(file, StripOptions.Everything, [])!;
        using var now = new ZipArchive(new MemoryStream(clean));
        Assert.DoesNotContain(now.Entries, static e => e.FullName.StartsWith("_xmlsignatures", StringComparison.Ordinal));
        Assert.DoesNotContain("signature", Part(clean, "_rels/.rels") + Part(clean, "[Content_Types].xml"));
        Assert.Contains("core-properties", Part(clean, "_rels/.rels"));
    }

    private static byte[] Flat(string bom = "") => Encoding.UTF8.GetBytes(bom + $"<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document xmlns:office=\"{Ns}office:1.0\" xmlns:meta=\"{Ns}meta:1.0\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:config=\"{Ns}config:1.0\" office:mimetype=\"application/vnd.oasis.opendocument.text\">\n"
        + " <office:meta>\n  <meta:initial-creator>Jan Wzór</meta:initial-creator><dc:title>Umowa</dc:title></office:meta>\n <config:config-item  config:name=\"PrinterName\">Drukarka Jana</config:config-item>\n <office:body  ><p >Zażółć  &#x142;</p></office:body>\n</office:document>\n");

    [Theory]
    [InlineData("")]
    [InlineData("\uFEFF")]
    public void Of_a_flat_file_are_the_only_thing_that_changes(string bom)
    {
        var file = Flat(bom);
        var r = ContentOps.ReadBytes(file);
        Assert.Equal((MetadataFormat.FlatOdf, "Jan Wzór", "Umowa"), (r.Format, r.Find("office.Author")!.Value, r.Find("office.Title")!.Value));
        var changed = ContentOps.SetBytes(file, new Dictionary<string, string?> { ["office.Author"] = "Ewa & Co", ["office.Subject"] = "s" }, new SetResult())!;
        r = ContentOps.ReadBytes(changed);
        Assert.Equal(("Ewa & Co", "Umowa", "s"), (r.Find("office.Author")!.Value, r.Find("office.Title")!.Value, r.Find("office.Subject")!.Value));
        var removed = new List<string>();
        var clean = Encoding.UTF8.GetString(ContentOps.StripBytes(file, StripOptions.Everything, removed)!);
        Assert.Equal(["office.core", "office.printer"], removed.Order(StringComparer.Ordinal));
        Assert.DoesNotContain("Jan", clean);
        Assert.EndsWith("<office:body  ><p >Zażółć  &#x142;</p></office:body>\n</office:document>\n", clean);
        Assert.Null(ContentOps.StripBytes(Encoding.UTF8.GetBytes(clean), StripOptions.Everything, []));
    }
}
