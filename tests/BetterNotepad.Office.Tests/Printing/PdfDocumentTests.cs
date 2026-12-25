using System.Diagnostics;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Pdf;
using Xunit.Abstractions;

namespace BetterNotepad.Office.Tests.Printing;

public class PdfDocumentTests(ITestOutputHelper output)
{
    private static PrintPage Words(string words) => new(595.3, 841.9, dc => dc.DrawText(SamplePages.Line(words, "Calibri", 14), new Point(72, 72)));

    private static byte[] Bytes(IReadOnlyList<PrintPage> pages, PdfExportOptions? options = null)
    {
        var stream = new MemoryStream();
        PdfWriter.Write(pages, stream, options);
        return stream.ToArray();
    }

    private static string Raw(byte[] pdf) => Encoding.Latin1.GetString(pdf);

    /// <summary>Every entry of the cross reference table has to point at the object it names.</summary>
    private static void AssertWellFormed(byte[] pdf)
    {
        var raw = Raw(pdf);
        var start = int.Parse(Regex.Match(raw, @"startxref\n(\d+)\n%%EOF\n$").Groups[1].Value);
        var table = Regex.Match(raw[start..], @"^xref\n0 (\d+)\n");
        Assert.True(table.Success);
        var count = int.Parse(table.Groups[1].Value);
        for (var i = 1; i < count; i++)
        {
            var entry = raw.Substring(start + table.Length + 20 * i, 20);
            Assert.EndsWith(" n \n", entry);
            Assert.StartsWith($"{i} 0 obj", raw[int.Parse(entry[..10])..]);
        }
    }

    [Fact]
    public void LinksOutlineLabelsAndInformation() => PdfCheck.Sta(() =>
    {
        PrintPage[] pages =
        [
            new(400, 500, dc => dc.DrawText(SamplePages.Line("contents", "Calibri", 14), new Point(20, 20)))
            {
                Label = "i",
                Links =
                [
                    new PageLink(new Rect(20, 20, 60, 16), "https://example.org/a b?q=ż"),
                    new PageLink(new Rect(20, 40, 60, 16), null, 2, 100),
                    new PageLink(new Rect(20, 60, 60, 16), "file:///C:/Windows/notepad.exe"),
                    new PageLink(new Rect(20, 80, 60, 16), null, 99),
                ],
                Bookmarks = [new PageBookmark(1, "Wstęp", 20)],
            },
            new(400, 500, _ => { }) { Label = "1", Bookmarks = [new PageBookmark(1, "Rozdział (pierwszy)", 0), new PageBookmark(2, "Sekcja", 200)] },
            new(500, 400, _ => { }) { Label = "2", Bookmarks = [new PageBookmark(3, "Głębiej", 100), new PageBookmark(1, "Koniec", 300)] },
        ];
        var pdf = Bytes(pages, new PdfExportOptions { Title = "Zażółć", Language = "pl-PL" });
        AssertWellFormed(pdf);
        var raw = Raw(pdf);
        Assert.Equal(2, Regex.Matches(raw, "/Subtype/Link").Count);
        Assert.Contains("/URI(https://example.org/a%20b?q=%C5%BC)", raw);
        Assert.DoesNotContain("notepad.exe", raw);
        Assert.Contains("/XYZ 0 300 0", raw); // 100 pt from the top of the 400 pt page
        Assert.Contains("/Type/Outlines", raw);
        Assert.Contains($"/Title<FEFF{Convert.ToHexString(Encoding.BigEndianUnicode.GetBytes("Głębiej"))}>", raw);
        Assert.Contains("/PageLabels<</Nums[0<</P<FEFF0069>>> 1<</S/D/St 1>>]>>", raw);
        Assert.Contains("/Lang<FEFF", raw);
        Assert.DoesNotContain("/Author", raw);
        Assert.DoesNotContain("Date", raw);

        var path = Path.Combine(PdfCheck.Folder, "outline.pdf");
        Directory.CreateDirectory(PdfCheck.Folder);
        File.WriteAllBytes(path, pdf);
        var doc = PdfDocumentHandle.OpenAsync(path).GetAwaiter().GetResult();
        try
        {
            Assert.Equal(3, doc.PageCount);
            Assert.Equal(400, doc.PageSizes[0].Width, 0.01);
            Assert.Equal(500, doc.PageSizes[2].Width, 0.01);
            Assert.Equal(400, doc.PageSizes[2].Height, 0.01);
            Assert.Equal("Zażółć", doc.Metadata.Title);
        }
        finally { doc.DisposeAsync().AsTask().GetAwaiter().GetResult(); }
    });

    [Fact]
    public void TheSamePagesGiveTheSameBytes() => PdfCheck.Sta(() =>
    {
        var jpeg = SamplePages.Jpeg(150, 100);
        PictureBytes.Set(jpeg.Picture, jpeg.File);
        PrintPage[] Pages() => [SamplePages.Text(), SamplePages.Shapes(), SamplePages.Gradients(), SamplePages.Effects(), SamplePages.Pictures(jpeg.Picture)];
        var first = Bytes(Pages());
        AssertWellFormed(first);
        Assert.Equal(first, Bytes(Pages()));
        output.WriteLine($"all samples: {first.Length} bytes");
    });

    [Fact]
    public void PicturesAreStoredOnceAndJpegAsItIs() => PdfCheck.Sta(() =>
    {
        var jpeg = SamplePages.Jpeg(150, 100);
        PictureBytes.Set(jpeg.Picture, jpeg.File);
        var page = new PrintPage(400, 300, dc =>
        {
            dc.DrawImage(jpeg.Picture, new Rect(0, 0, 150, 100));
            dc.DrawImage(SamplePages.Picture(64, 64, true), new Rect(0, 110, 64, 64));
            dc.DrawImage(SamplePages.Picture(64, 64, true), new Rect(100, 110, 64, 64));
        });
        var pdf = Bytes([page, page, page]);
        var raw = Raw(pdf);
        Assert.Single(Regex.Matches(raw, "/DCTDecode"));
        Assert.True(pdf.AsSpan().IndexOf(jpeg.File) > 0, "the file's bytes are in the PDF");
        // the JPEG, the picture and its soft mask
        Assert.Equal(3, Regex.Matches(raw, "/Subtype/Image").Count);
    });

    [Fact]
    public void AFileIsReplacedOnlyWhenTheNewOneIsComplete() => PdfCheck.Sta(() =>
    {
        var folder = Path.Combine(PdfCheck.Folder, "replace");
        Directory.CreateDirectory(folder);
        var path = Path.Combine(folder, "out.pdf");
        File.WriteAllText(path, "old");
        var cancel = new CancellationTokenSource();
        var failing = new PrintPage(100, 100, _ => cancel.Cancel());
        Assert.ThrowsAny<OperationCanceledException>(() => PdfWriter.Write([failing, failing], path, ct: cancel.Token));
        Assert.ThrowsAny<InvalidDataException>(() => PdfWriter.Write([new PrintPage(100, 100, _ => throw new InvalidDataException())], path));
        Assert.Equal("old", File.ReadAllText(path));
        PdfWriter.Write([Words("new")], path);
        Assert.StartsWith("%PDF-1.7", File.ReadAllText(path));
        Assert.Equal([path], Directory.GetFiles(folder));
        File.Delete(path);
    });

    [Fact]
    public void WritingOnItsOwnThreadWorksAndCanBeCancelled()
    {
        Directory.CreateDirectory(PdfCheck.Folder);
        var path = Path.Combine(PdfCheck.Folder, "async.pdf");
        PdfWriter.WriteAsync([Words("on another thread")], path).GetAwaiter().GetResult();
        Assert.Equal("on another thread", PdfCheck.Text(path, 0).Trim());
        var cancelled = new CancellationTokenSource();
        cancelled.Cancel();
        Assert.ThrowsAny<OperationCanceledException>(() => PdfWriter.WriteAsync([Words("x")], path, ct: cancelled.Token).GetAwaiter().GetResult());
    }

    /// <summary>A page of running text as a layout would hand it over: one glyph run per line.</summary>
    internal static PrintPage Running(int number) => new(595.3, 841.9, dc =>
    {
        var y = 72.0;
        for (var i = 0; i < 46; i++, y += 15.4)
            dc.DrawText(SamplePages.Line($"{number}.{i} Zażółć gęślą jaźń; the quick brown fox jumps over the lazy dog while an officer files papers.",
                i % 12 == 0 ? "Calibri" : "Times New Roman", 11, bold: i % 12 == 0), new Point(72, y));
    });

    [Fact]
    public void SixtyPagesOfText() => PdfCheck.Sta(() =>
    {
        Directory.CreateDirectory(PdfCheck.Folder);
        var path = Path.Combine(PdfCheck.Folder, "sixty.pdf");
        var pages = Enumerable.Range(1, 60).Select(Running).ToList();
        PdfWriter.Write(pages.Take(1).ToList(), path); // fonts and code loaded

        // the pages recorded beforehand, to tell the writer's own time from the time spent shaping text
        var ready = pages.Select(p =>
        {
            var g = new DrawingGroup();
            using (var dc = g.Open()) p.Draw(dc);
            g.Freeze();
            return PrintPage.FromDrawing(p.Width, p.Height, g);
        }).ToList();

        var watch = Stopwatch.StartNew();
        PdfWriter.Write(ready, path);
        var writing = watch.Elapsed;
        watch.Restart();
        PdfWriter.Write(pages, path);
        var all = watch.Elapsed;
        var size = new FileInfo(path).Length;
        output.WriteLine($"60 pages: {writing.TotalMilliseconds:F0} ms writing, {all.TotalMilliseconds:F0} ms with text shaping, {size / 1024} KB");
        Assert.True(size < 700_000, size.ToString());
        Assert.True(all < TimeSpan.FromSeconds(15), all.ToString());
        Assert.StartsWith("60.0 Zażółć gęślą jaźń; the quick brown fox", PdfCheck.Text(path, 59));
    });
}

/// <summary>Memory is counted for the whole process: these run alone.</summary>
[CollectionDefinition("memory", DisableParallelization = true)]
public sealed class MemoryCollection;

[Collection("memory")]
public class PdfMemoryTests(ITestOutputHelper output)
{
    [Fact]
    public void MemoryDoesNotGrowWithThePages() => PdfCheck.Sta(() =>
    {
        var samples = new List<long>();
        var pages = Enumerable.Range(1, 200).Select(n =>
        {
            var page = PdfDocumentTests.Running(n);
            return new PrintPage(page.Width, page.Height, dc =>
            {
                if (n % 50 == 0) samples.Add(GC.GetTotalMemory(true));
                page.Draw(dc);
            });
        }).ToList();
        PdfWriter.Write(pages, Stream.Null);
        PdfWriter.Write([.. Enumerable.Range(1, 230).Select(n => new PrintPage(200 + n, 100, _ => { }))], Path.Combine(PdfCheck.Folder, "many.pdf"));
        var many = PdfDocumentHandle.OpenAsync(Path.Combine(PdfCheck.Folder, "many.pdf")).GetAwaiter().GetResult();
        Assert.Equal((230, 430.0), (many.PageCount, Math.Round(many.PageSizes[229].Width)));
        many.DisposeAsync().AsTask().GetAwaiter().GetResult();
        output.WriteLine("managed memory every 50 pages: " + string.Join(", ", samples.Select(s => $"{s / 1024 / 1024.0:F1} MB")));
        Assert.True(samples[^1] - samples[0] < 8 * 1024 * 1024, string.Join(", ", samples));
    });
}
