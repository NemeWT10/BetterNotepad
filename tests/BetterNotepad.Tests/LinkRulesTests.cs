using BetterNotepad.Modules.Office;

namespace BetterNotepad.Tests;

public sealed class LinkRulesTests
{
    private const string Folder = @"C:\talks";

    [Theory]
    [InlineData("https://example.org/a?b=1#c", "https://example.org/a?b=1#c")]
    [InlineData(" http://example.org ", "http://example.org/")]
    [InlineData("mailto:someone@example.org", "mailto:someone@example.org")]
    public void Web_and_mail_addresses_go_to_the_system(string address, string target) => Assert.Equal((LinkAnswer.Web, target), LinkRules.Judge(address, Folder));

    [Theory]
    [InlineData("other.pptx", @"C:\talks\other.pptx")]
    [InlineData("more/zaj%C4%99cia%202.docx", @"C:\talks\more\zajęcia 2.docx")]
    [InlineData(@"..\data\numbers.xlsx#Sheet1!A1", @"C:\data\numbers.xlsx")]
    [InlineData(@"D:\papers\one.pdf", @"D:\papers\one.pdf")]
    [InlineData("file:///D:/papers/one%20two.pdf", @"D:\papers\one two.pdf")]
    [InlineData("notes.txt", @"C:\talks\notes.txt")]
    [InlineData("photo.PNG", @"C:\talks\photo.PNG")]
    [InlineData("report.docx.", @"C:\talks\report.docx")] // what Windows makes of it
    public void Documents_open_in_a_tab(string address, string path) => Assert.Equal((LinkAnswer.Tab, path), LinkRules.Judge(address, Folder));

    [Theory]
    [InlineData("setup.exe")]
    [InlineData("run.bat")]
    [InlineData("run.cmd")]
    [InlineData("run.ps1")]
    [InlineData("run.vbs")]
    [InlineData("run.js")]
    [InlineData("shortcut.lnk")]
    [InlineData("shortcut.url")]
    [InlineData("package.msi")]
    [InlineData("page.hta")]
    [InlineData("page.html")]
    [InlineData("settings.reg")]
    [InlineData("report.docx.exe")]
    [InlineData("setup.exe.")]
    [InlineData("setup.exe:report.docx")]
    [InlineData(@"C:\talks\setup.exe:report.docx")]
    [InlineData(@"C:\Windows\System32\cmd.exe")]
    [InlineData("file:///C:/Windows/System32/cmd.exe")]
    [InlineData(@"\\?\C:\talks\a.docx")]
    [InlineData(@"\\.\pipe\a.docx")]
    [InlineData(@"\talks\a.docx")]
    [InlineData("C:a.docx")]
    [InlineData("javascript:alert(1)")]
    [InlineData("ms-settings:display")]
    [InlineData("ms-word:ofe|u|https://example.org/a.docx")]
    [InlineData("vbscript:x.docx")]
    [InlineData("ftp://example.org/a.docx")]
    [InlineData("a\nb.docx")]
    [InlineData("folder")]
    [InlineData("")]
    [InlineData(null)]
    public void Everything_else_is_refused(string? address) => Assert.Equal(LinkAnswer.Refused, LinkRules.Judge(address, Folder).Answer);

    [Theory]
    [InlineData(@"\\server\share\a.docx")]
    [InlineData("//server/share/a.docx")]
    [InlineData("file://server/share/a.docx")]
    public void Other_computers_are_asked_about(string address) => Assert.Equal((LinkAnswer.Network, @"\\server\share\a.docx"), LinkRules.Judge(address, Folder));

    [Fact]
    public void A_program_on_another_computer_is_not_even_asked_about() => Assert.Equal(LinkAnswer.Refused, LinkRules.Judge(@"\\server\share\a.exe", Folder).Answer);

    [Fact]
    public void A_file_beside_a_document_that_was_never_saved_is_nowhere() => Assert.Equal(LinkAnswer.Refused, LinkRules.Judge("other.pptx", null).Answer);

    [Fact]
    public void Beside_a_document_on_another_computer_is_on_another_computer() => Assert.Equal((LinkAnswer.Network, @"\\server\share\b.docx"), LinkRules.Judge("b.docx", @"\\server\share"));
}
