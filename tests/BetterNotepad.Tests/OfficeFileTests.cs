using System.Text;
using BetterNotepad.Core;
using BetterNotepad.Documents;
using BetterNotepad.Modules.Office;

namespace BetterNotepad.Tests;

public sealed class OfficeFileTypeTests
{
    [Theory]
    [InlineData("a.docx", DocumentKind.Word)]
    [InlineData("a.DOCM", DocumentKind.Word)]
    [InlineData("a.dotx", DocumentKind.Word)]
    [InlineData("a.dotm", DocumentKind.Word)]
    [InlineData("a.doc", DocumentKind.Word)]
    [InlineData("a.xlsx", DocumentKind.Sheet)]
    [InlineData("a.xlsm", DocumentKind.Sheet)]
    [InlineData("a.xltx", DocumentKind.Sheet)]
    [InlineData("a.xltm", DocumentKind.Sheet)]
    [InlineData("a.XLS", DocumentKind.Sheet)]
    [InlineData("a.pptx", DocumentKind.Slides)]
    [InlineData("a.PPTM", DocumentKind.Slides)]
    [InlineData("a.potx", DocumentKind.Slides)]
    [InlineData("a.potm", DocumentKind.Slides)]
    [InlineData("a.ppsx", DocumentKind.Slides)]
    [InlineData("a.ppsm", DocumentKind.Slides)]
    [InlineData("a.ppt", DocumentKind.Slides)]
    [InlineData("a.pps", DocumentKind.Slides)]
    [InlineData("a.dot", DocumentKind.Word)]
    [InlineData("a.RTF", DocumentKind.Word)]
    [InlineData("a.odt", DocumentKind.Word)]
    [InlineData("a.ott", DocumentKind.Word)]
    [InlineData("a.fodt", DocumentKind.Word)]
    [InlineData("a.xlsb", DocumentKind.Sheet)]
    [InlineData("a.xlt", DocumentKind.Sheet)]
    [InlineData("a.ods", DocumentKind.Sheet)]
    [InlineData("a.ots", DocumentKind.Sheet)]
    [InlineData("a.fods", DocumentKind.Sheet)]
    [InlineData("a.pot", DocumentKind.Slides)]
    [InlineData("a.odp", DocumentKind.Slides)]
    [InlineData("a.otp", DocumentKind.Slides)]
    [InlineData("a.fodp", DocumentKind.Slides)]
    [InlineData("a.csv", DocumentKind.Csv)]
    [InlineData("docx", DocumentKind.Text)]
    public void Names_lead_to_the_right_kind_of_tab(string name, DocumentKind kind)
    {
        Assert.Equal(kind, FileTypes.KindFor(name));
        Assert.Equal(FileTypes.IsOffice(kind), OfficeFileTypes.FromName(name) is not null);
        if (OfficeFileTypes.FromName(name) is { } t) Assert.Equal(kind, t.Kind());
        Assert.False(FileTypes.IsOffice(kind) && FileTypes.IsTextual(kind));
    }

    [Fact]
    public void Every_format_goes_there_and_back()
    {
        foreach (var t in Enum.GetValues<OfficeFileType>().Where(t => !t.IsExport())) Assert.Equal(t, OfficeFileTypes.FromName("x" + t.Extension()));
    }

    [Theory]
    [InlineData(OfficeFileType.Docx, "Docx Dotx Odt Ott Rtf")]
    [InlineData(OfficeFileType.Dotx, "Dotx Docx Odt Ott Rtf")]
    [InlineData(OfficeFileType.Docm, "Docm Docx Dotm Dotx Odt Ott Rtf")]
    [InlineData(OfficeFileType.Dotm, "Dotm Docx Docm Dotx Odt Ott Rtf")]
    [InlineData(OfficeFileType.Doc, "Docx Dotx Odt Ott Rtf")]
    [InlineData(OfficeFileType.Dot, "Dotx Docx Odt Ott Rtf")]
    [InlineData(OfficeFileType.Rtf, "Rtf Docx Dotx Odt Ott")]
    [InlineData(OfficeFileType.Odt, "Odt Docx Dotx Ott Rtf")]
    [InlineData(OfficeFileType.Fodt, "Fodt Docx Dotx Odt Ott Rtf")]
    [InlineData(OfficeFileType.Xlsx, "Xlsx Xltx Ods Ots Csv")]
    [InlineData(OfficeFileType.Xlsm, "Xlsm Xlsx Xltm Xltx Ods Ots Csv")]
    [InlineData(OfficeFileType.Xls, "Xlsx Xltx Ods Ots Csv")]
    [InlineData(OfficeFileType.Xlsb, "Xlsx Xltx Ods Ots Csv")]
    [InlineData(OfficeFileType.Xlt, "Xltx Xlsx Ods Ots Csv")]
    [InlineData(OfficeFileType.Ods, "Ods Xlsx Xltx Ots Csv")]
    [InlineData(OfficeFileType.Pptx, "Pptx Potx Ppsx Odp Otp Pdf Png")]
    [InlineData(OfficeFileType.Potx, "Potx Pptx Ppsx Odp Otp Pdf Png")]
    [InlineData(OfficeFileType.Ppsx, "Ppsx Pptx Potx Odp Otp Pdf Png")]
    [InlineData(OfficeFileType.Pptm, "Pptm Pptx Potm Ppsm Potx Ppsx Odp Otp Pdf Png")]
    [InlineData(OfficeFileType.Ppsm, "Ppsm Pptx Pptm Potm Potx Ppsx Odp Otp Pdf Png")]
    [InlineData(OfficeFileType.Ppt, "Pptx Potx Ppsx Odp Otp Pdf Png")]
    [InlineData(OfficeFileType.Pps, "Pptx Potx Ppsx Odp Otp Pdf Png")]
    [InlineData(OfficeFileType.Pot, "Potx Pptx Ppsx Odp Otp Pdf Png")]
    [InlineData(OfficeFileType.Odp, "Odp Pptx Potx Ppsx Otp Pdf Png")]
    public void Save_as_offers_the_own_format_first_and_macros_only_where_there_are_some(OfficeFileType type, string expected) =>
        Assert.Equal(expected, string.Join(' ', type.SaveChoices()));

    [Theory]
    [InlineData(OfficeFileType.Docx, "report", 1, OfficeFileType.Docx, "report.docx")]
    [InlineData(OfficeFileType.Docx, "report.docx", 1, OfficeFileType.Docx, "report.docx")]
    [InlineData(OfficeFileType.Docx, "report.v2", 1, OfficeFileType.Docx, "report.v2.docx")]
    [InlineData(OfficeFileType.Docx, "report.dotx", 1, OfficeFileType.Dotx, "report.dotx")]
    [InlineData(OfficeFileType.Docx, "report", 2, OfficeFileType.Dotx, "report.dotx")]
    [InlineData(OfficeFileType.Doc, "report.doc", 1, OfficeFileType.Docx, "report.docx")]
    [InlineData(OfficeFileType.Docx, "report.docm", 1, OfficeFileType.Docx, "report.docx")] // it has no macros to keep
    [InlineData(OfficeFileType.Docx, "report.xlsx", 1, OfficeFileType.Docx, "report.docx")]
    [InlineData(OfficeFileType.Docx, "report.txt", 1, OfficeFileType.Docx, "report.txt.docx")]
    [InlineData(OfficeFileType.Xlsx, "data.CSV", 1, OfficeFileType.Csv, "data.CSV")]
    [InlineData(OfficeFileType.Xlsx, "data", 9, OfficeFileType.Xlsx, "data.xlsx")]
    [InlineData(OfficeFileType.Pptx, "talk", 6, OfficeFileType.Pdf, "talk.pdf")]
    [InlineData(OfficeFileType.Pptx, "talk.png", 1, OfficeFileType.Png, "talk.png")]
    [InlineData(OfficeFileType.Docx, "report.odt", 1, OfficeFileType.Odt, "report.odt")]
    [InlineData(OfficeFileType.Odt, "report", 2, OfficeFileType.Docx, "report.docx")]
    [InlineData(OfficeFileType.Rtf, "report.rtf", 1, OfficeFileType.Rtf, "report.rtf")]
    [InlineData(OfficeFileType.Xlsb, "data.xlsb", 1, OfficeFileType.Xlsx, "data.xlsx")]
    [InlineData(OfficeFileType.Ppt, "talk.ppt", 1, OfficeFileType.Pptx, "talk.pptx")]
    [InlineData(OfficeFileType.Pptx, "talk.pptm", 1, OfficeFileType.Pptx, "talk.pptx")]
    public void The_typed_name_and_the_picked_filter_give_format_and_path(OfficeFileType own, string typed, int filter, OfficeFileType type, string path) =>
        Assert.Equal((type, path), OfficeFileTypes.Resolve(typed, filter, own.SaveChoices()));

    [Fact]
    public void Numbers_of_the_formats_stay()
    {
        // notes of working copies written by an earlier version have them
        Assert.Equal([0, 5, 10], new[] { OfficeFileType.Docx, OfficeFileType.Xlsx, OfficeFileType.Csv }.Select(static t => (int)t));
        Assert.Equal([11, 20, 21, 24, 25, 26, 34], new[] { OfficeFileType.Pptx, OfficeFileType.Png, OfficeFileType.Dot, OfficeFileType.Xlsb, OfficeFileType.Rtf, OfficeFileType.Odt, OfficeFileType.Fodp }.Select(static t => (int)t));
    }

    [Fact]
    public void A_document_made_from_a_template_is_an_ordinary_one()
    {
        string Made(params OfficeFileType[] from) => string.Join(' ', from.Select(static t => t.FromTemplate()));
        Assert.Equal("Docx Docm Docx Odt", Made(OfficeFileType.Dotx, OfficeFileType.Dotm, OfficeFileType.Dot, OfficeFileType.Ott));
        Assert.Equal("Xlsx Xlsm Xlsx Ods", Made(OfficeFileType.Xltx, OfficeFileType.Xltm, OfficeFileType.Xlt, OfficeFileType.Ots));
        Assert.Equal("Pptx Pptm Pptx Odp", Made(OfficeFileType.Potx, OfficeFileType.Potm, OfficeFileType.Pot, OfficeFileType.Otp));
        Assert.Equal(12, Enum.GetValues<OfficeFileType>().Count(static t => t.IsTemplate()));
        Assert.All(Enum.GetValues<OfficeFileType>(), static t => Assert.Equal((t.Kind(), false), (t.FromTemplate().Kind(), t.FromTemplate().IsTemplate())));
        Assert.All(Enum.GetValues<OfficeFileType>().Where(static t => !t.IsExport()), static t => Assert.False(t.Written().IsReadOnly()));
    }

    [Theory]
    [InlineData(@"C:\d\report.docx", @"C:\d\~$report.docx")]
    [InlineData(@"C:\d\letters.docx", @"C:\d\~$etters.docx")]
    [InlineData(@"C:\d\proposal.docx", @"C:\d\~$oposal.docx")]
    [InlineData(@"C:\d\budget.xlsx", @"C:\d\~$budget.xlsx")]
    [InlineData(@"C:\d\cv.docx", @"C:\d\~$cv.docx")]
    [InlineData(@"C:\d\presentation.pptx", @"C:\d\~$presentation.pptx")]
    public void Owner_files_of_office_programs_are_recognized(string path, string owner)
    {
        // Word cuts two characters off names of eight and more, one off names of seven; Excel never does
        Assert.Contains(owner, OfficeFileTypes.OwnerFiles(path));
    }

    [Fact]
    public void Contents_are_told_apart_by_their_first_bytes()
    {
        Assert.True(OfficeSniffer.IsZip([0x50, 0x4B, 3, 4, 0]));
        Assert.True(OfficeSniffer.IsZip([0x50, 0x4B, 5, 6]));
        Assert.False(OfficeSniffer.IsZip("<html>"u8));
        Assert.False(OfficeSniffer.IsZip([0x50]));
        byte[] compound = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1, .. new byte[600]];
        Assert.True(OfficeSniffer.IsCompound(compound));
        Assert.False(OfficeSniffer.LooksEncrypted(OfficeSource.FromBytes(compound, OfficeFileType.Docx)));
        Assert.True(OfficeSniffer.LooksEncrypted(OfficeSource.FromBytes([.. compound, .. Encoding.Unicode.GetBytes("EncryptedPackage")], OfficeFileType.Docx)));
    }

    [Theory]
    [InlineData(@"{\rtf1\ansi text}", OfficeFileType.Rtf)]
    [InlineData("\uFEFF\r\n{\\rtf1 x}", OfficeFileType.Rtf)]
    [InlineData("plain text about {\\rtf1", null)]
    [InlineData(Flat + " office:mimetype=\"application/vnd.oasis.opendocument.text\">", OfficeFileType.Fodt)]
    [InlineData(Flat + " office:version='1.3' office:mimetype='application/vnd.oasis.opendocument.spreadsheet'>", OfficeFileType.Fods)]
    [InlineData(Flat + " office:mimetype=\"application/vnd.oasis.opendocument.presentation-template\">", OfficeFileType.Fodp)]
    [InlineData(Flat + " office:mimetype=\"image/png\">", null)]
    [InlineData(Flat + " office:mimetype=", null)]
    [InlineData("<html><body>1</body></html>", null)]
    [InlineData("", null)]
    public void Formats_that_are_text_are_recognized_by_their_start(string text, OfficeFileType? type) =>
        Assert.Equal(type, OfficeSniffer.TextFormat(OfficeSource.FromBytes(Encoding.UTF8.GetBytes(text), OfficeFileType.Docx)));

    [Theory]
    [InlineData(true, "application/vnd.oasis.opendocument.text", OfficeFileType.Odt)]
    [InlineData(true, "application/vnd.oasis.opendocument.spreadsheet-template", OfficeFileType.Ots)]
    [InlineData(false, "application/vnd.oasis.opendocument.presentation", OfficeFileType.Odp)]
    [InlineData(true, "application/epub+zip", null)]
    public void OpenDocument_packages_are_recognized_in_any_order(bool first, string mime, OfficeFileType? type)
    {
        using var ms = new MemoryStream();
        using (var zip = new System.IO.Compression.ZipArchive(ms, System.IO.Compression.ZipArchiveMode.Create, leaveOpen: true))
        {
            void Add(string name, string text)
            {
                using var to = zip.CreateEntry(name, name == "mimetype" ? System.IO.Compression.CompressionLevel.NoCompression : System.IO.Compression.CompressionLevel.Optimal).Open();
                to.Write(Encoding.UTF8.GetBytes(text));
            }
            if (!first) Add("content.xml", "<x/>");
            Add("mimetype", mime);
            Add("styles.xml", "<x/>");
        }
        var source = OfficeSource.FromBytes(ms.ToArray(), OfficeFileType.Docx);
        Assert.Equal(first ? type : null, OfficeSniffer.OpenDocumentStart(source.Head(160)));
        Assert.Equal(type, OfficeSniffer.OpenDocumentPackage(source));
    }

    private const string Flat = "<?xml version=\"1.0\"?><!-- x --><office:document xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\"";
}

public sealed class OfficeSourceTests
{
    [Fact]
    public void Small_files_are_read_while_another_program_writes_them_and_leave_no_handle()
    {
        using var dir = new TempDir();
        var path = dir.File("a.docx");
        File.WriteAllBytes(path, [1, 2, 3]);
        using (new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.Read)) // as Word holds it
        {
            using var s = OfficeSource.Read(path, OfficeFileType.Docx, () => throw new InvalidOperationException("no copy for a small file"));
            Assert.Equal([1, 2, 3], s.Bytes);
            Assert.Equal([1, 2], s.Head(2));
            Assert.Null(s.CopyPath);
        }
        using (new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) { }
    }

    [Fact]
    public void Large_files_get_a_private_copy_that_goes_with_the_source()
    {
        using var dir = new TempDir();
        var path = dir.File("big.xlsx");
        var data = new byte[OfficeSource.InMemoryLimit + 10];
        data[^1] = 7;
        File.WriteAllBytes(path, data);
        var copy = dir.File(@"cache\1.src");
        var s = OfficeSource.Read(path, OfficeFileType.Xlsx, () => copy);
        Assert.Null(s.Bytes);
        Assert.Equal(copy, s.CopyPath);
        File.WriteAllBytes(path, [0]); // what others do to the file does not reach the open document
        Assert.Equal(7, s.ReadAll()[^1]);
        Assert.Equal(data.Length, s.Length);
        s.Dispose();
        Assert.False(File.Exists(copy));
    }

    [Fact]
    public void Parking_moves_the_content_to_disk()
    {
        using var dir = new TempDir();
        var s = OfficeSource.FromBytes([5, 6, 7], OfficeFileType.Docx);
        var parked = s.Park(dir.File("p.src"));
        Assert.Null(parked.Bytes);
        Assert.Equal([5, 6, 7], parked.ReadAll());
        parked.Dispose();
        Assert.False(File.Exists(dir.File("p.src")));
    }
}

public sealed class AtomicWriteTests
{
    [Fact]
    public void A_free_path_leaves_alone_what_is_there()
    {
        using var dir = new TempDir();
        Assert.Equal(dir.File("slides"), FileUtil.FreePath(dir.File("slides")));
        Directory.CreateDirectory(dir.File("slides"));
        File.WriteAllText(dir.File("slides (2)"), "");
        Assert.Equal(dir.File("slides (3)"), FileUtil.FreePath(dir.File("slides")));
        File.WriteAllText(dir.File("a.png"), "");
        Assert.Equal(dir.File("a (2).png"), FileUtil.FreePath(dir.File("a.png")));
    }

    [Fact]
    public void A_failed_write_leaves_the_old_file_and_nothing_else()
    {
        using var dir = new TempDir();
        var path = dir.File("a.docx");
        File.WriteAllText(path, "old");
        Assert.Throws<InvalidDataException>(() => FileUtil.WriteAtomic(path, s =>
        {
            s.Write("half"u8);
            throw new InvalidDataException();
        }));
        Assert.Equal("old", File.ReadAllText(path));
        Assert.Single(Directory.GetFiles(dir.Path));
        FileUtil.WriteAtomic(path, s => s.Write("new"u8));
        Assert.Equal("new", File.ReadAllText(path));
        Assert.Single(Directory.GetFiles(dir.Path));
    }

    [Fact]
    public void A_file_held_by_another_program_is_told_from_missing_rights()
    {
        using var dir = new TempDir();
        var path = dir.File("a.docx");
        File.WriteAllText(path, "old");
        Assert.False(FileUtil.IsInUse(path));
        using (new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.Read))
        {
            Assert.True(FileUtil.IsInUse(path));
            var ex = Record.Exception(() => FileUtil.WriteAtomic(path, s => s.Write("new"u8)));
            Assert.True(ex is IOException or UnauthorizedAccessException);
            Assert.Single(Directory.GetFiles(dir.Path)); // no temporary file stays
        }
        Assert.Equal("old", File.ReadAllText(path));
        Assert.False(FileUtil.IsInUse(dir.File("missing.docx")));
    }
}
