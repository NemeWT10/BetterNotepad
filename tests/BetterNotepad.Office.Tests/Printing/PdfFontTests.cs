using System.Text;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Printing;
using Xunit.Abstractions;

namespace BetterNotepad.Office.Tests.Printing;

public class PdfFontTests(ITestOutputHelper output)
{
    private static PrintPage Page(string name, ushort fsType, byte[]? outlines = null)
    {
        // WPF remembers what a folder held when it first looked: every font gets its own
        var folder = Path.Combine(PdfCheck.Folder, "font-" + name);
        Directory.CreateDirectory(folder);
        var path = Path.Combine(folder, name + ".otf");
        if (!File.Exists(path)) File.WriteAllBytes(path, TestCffFont.Build("Test " + name, fsType, outlines));
        var face = new GlyphTypeface(new Uri(path));
        var text = "ABC DE CAB";
        var glyphs = text.Select(c => face.CharacterToGlyphMap[c]).ToList();
        return new PrintPage(360, 80, dc => dc.DrawGlyphRun(Brushes.Black,
            new GlyphRun(face, 0, false, 40, 1f, glyphs, new Point(12, 55), [.. glyphs.Select(g => face.AdvanceWidths[g] * 40)], null, [.. text], null, null, null, null)));
    }

    private void Check(string name, ushort fsType, bool embedded, byte[]? outlines = null) => PdfCheck.Sta(() =>
    {
        var page = Page(name, fsType, outlines);
        var difference = PdfCheck.Compare(name, page);
        var pdf = Path.Combine(PdfCheck.Folder, name + ".pdf");
        output.WriteLine($"{name}: {PdfCheck.Percent(difference)} differ, {new FileInfo(pdf).Length} bytes");
        Assert.True(difference < 0.01, PdfCheck.Percent(difference));
        Assert.Equal("ABC DE CAB", PdfCheck.Text(pdf, 0).Trim());
        var body = Encoding.Latin1.GetString(File.ReadAllBytes(pdf));
        Assert.Equal(embedded, body.Contains("/CIDFontType0C"));
        Assert.DoesNotContain("/FontFile2", body);
    });

    [Fact]
    public void CffOutlinesAreSubsetted() => Check("cff", 0, embedded: true);

    [Fact]
    public void AFontThatForbidsEmbeddingIsDrawnAsPathsAndStaysSearchable() => Check("restricted", 0x0002, embedded: false);

    [Fact]
    public void AFontThatMustStayWholeIs() => Check("whole", 0x0108, embedded: true);

    [Fact]
    public void EditableEmbeddingIsAllowed() => Check("editable", 0x0008, embedded: true);

    /// <summary>Fonts whose outlines are already CID-keyed (large East Asian ones) take another path through the subsetter.</summary>
    [Fact]
    public void CidKeyedOutlinesAreSubsettedToo()
    {
        var cid = CffSubset.Build(TestCffFont.Cff("Test cid"), [0, 1, 2, 3, 4, 5, 6], "TestCid");
        Assert.NotNull(cid);
        Check("cid", 0, embedded: true, cid);
    }

    /// <summary>Old fonts make "é" by naming "e" and the accent, which a font inside of a PDF may not do: such a glyph gets its own outline.</summary>
    [Fact]
    public void ComposedGlyphsAreRedrawn() => Check("composed", 0, embedded: true, TestCffFont.Cff("Test composed", composed: true));

    [Fact]
    public void DamagedOutlinesAreRefused()
    {
        var table = TestCffFont.Cff("Test damaged");
        Assert.Null(CffSubset.Build(table.AsSpan(0, table.Length / 2), [0, 1], "Half"));
    }

    /// <summary>A variable font's instances cannot be cut out of its file: they have to look right all the same.</summary>
    [Fact]
    public void VariableFontInstancesKeepTheirWeight() => PdfCheck.Sta(() =>
    {
        var page = new PrintPage(360, 110, dc =>
        {
            dc.DrawText(SamplePages.Line("Bahnschrift regular: Zażółć 123", "Bahnschrift", 18), new Point(10, 8));
            dc.DrawText(SamplePages.Line("Bahnschrift bold: Zażółć 123", "Bahnschrift", 18, bold: true), new Point(10, 40));
            dc.DrawText(SamplePages.Line("SemiLight Condensed words", "Bahnschrift SemiLight Condensed", 18), new Point(10, 72));
        });
        var difference = PdfCheck.Compare("variable", page);
        output.WriteLine($"variable: {PdfCheck.Percent(difference)} differ");
        Assert.True(difference < 0.05, PdfCheck.Percent(difference));
        var text = PdfCheck.Text(Path.Combine(PdfCheck.Folder, "variable.pdf"), 0);
        Assert.Contains("Bahnschrift bold: Zażółć 123", text);
        Assert.Contains("SemiLight Condensed words", text);
    });
}
