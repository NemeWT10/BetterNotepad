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
    [InlineData("a.odp", DocumentKind.Info)]
    [InlineData("a.odt", DocumentKind.Info)]
    [InlineData("a.ods", DocumentKind.Info)]
    [InlineData("a.xlsb", DocumentKind.Info)]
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
    [InlineData(OfficeFileType.Docx, "Docx Dotx")]
    [InlineData(OfficeFileType.Dotx, "Dotx Docx")]
    [InlineData(OfficeFileType.Docm, "Docm Docx Dotm Dotx")]
    [InlineData(OfficeFileType.Dotm, "Dotm Docx Docm Dotx")]
    [InlineData(OfficeFileType.Doc, "Docx Dotx")]
    [InlineData(OfficeFileType.Xlsx, "Xlsx Xltx Csv")]
    [InlineData(OfficeFileType.Xlsm, "Xlsm Xlsx Xltm Xltx Csv")]
    [InlineData(OfficeFileType.Xls, "Xlsx Xltx Csv")]
    [InlineData(OfficeFileType.Pptx, "Pptx Potx Ppsx Pdf Png")]
    [InlineData(OfficeFileType.Potx, "Potx Pptx Ppsx Pdf Png")]
    [InlineData(OfficeFileType.Ppsx, "Ppsx Pptx Potx Pdf Png")]
    [InlineData(OfficeFileType.Pptm, "Pptm Pptx Potm Ppsm Potx Ppsx Pdf Png")]
    [InlineData(OfficeFileType.Ppsm, "Ppsm Pptx Pptm Potm Potx Ppsx Pdf Png")]
    [InlineData(OfficeFileType.Ppt, "Pptx Potx Ppsx Pdf Png")]
    [InlineData(OfficeFileType.Pps, "Pptx Potx Ppsx Pdf Png")]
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
    [InlineData(OfficeFileType.Pptx, "talk", 4, OfficeFileType.Pdf, "talk.pdf")]
    [InlineData(OfficeFileType.Pptx, "talk.png", 1, OfficeFileType.Png, "talk.png")]
    [InlineData(OfficeFileType.Ppt, "talk.ppt", 1, OfficeFileType.Pptx, "talk.pptx")]
    [InlineData(OfficeFileType.Pptx, "talk.pptm", 1, OfficeFileType.Pptx, "talk.pptx")]
    public void The_typed_name_and_the_picked_filter_give_format_and_path(OfficeFileType own, string typed, int filter, OfficeFileType type, string path) =>
        Assert.Equal((type, path), OfficeFileTypes.Resolve(typed, filter, own.SaveChoices()));

    [Fact]
    public void Numbers_of_the_formats_stay()
    {
        // notes of working copies written by an earlier version have them
        Assert.Equal([0, 5, 10], new[] { OfficeFileType.Docx, OfficeFileType.Xlsx, OfficeFileType.Csv }.Select(static t => (int)t));
        Assert.Equal(11, (int)OfficeFileType.Pptx);
    }

    [Fact]
    public void A_presentation_made_from_a_template_is_an_ordinary_one()
    {
        Assert.Equal(OfficeFileType.Pptx, OfficeFileType.Potx.FromTemplate());
        Assert.Equal(OfficeFileType.Pptm, OfficeFileType.Potm.FromTemplate());
        Assert.All(Enum.GetValues<OfficeFileType>().Where(static t => !t.IsSlidesTemplate()), static t => Assert.Equal(t, t.FromTemplate()));
        Assert.All(Enum.GetValues<OfficeFileType>().Where(static t => t.IsShow() || t.IsSlidesTemplate()), static t => Assert.Equal(DocumentKind.Slides, t.Kind()));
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
