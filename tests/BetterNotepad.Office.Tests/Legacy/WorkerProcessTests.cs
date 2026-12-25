using System.Diagnostics;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Legacy;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Protection;

namespace BetterNotepad.Office.Tests.Legacy;

/// <summary>The converter in a process of its own: what a broken file can do to it must not reach this one.</summary>
public class WorkerProcessTests
{
    private static readonly string Host = Path.Combine(AppContext.BaseDirectory, "BetterNotepad.Office.LegacyHost.exe");

    private static WorkerRequest Read(byte[] file, string? password = null) => new(Write: false, ForeignFormat.Excel, file, new ForeignOptions { Password = password });

    private static async Task<byte[]> Convert(byte[] file, double seconds = 30, CancellationToken cancel = default, string? password = null) =>
        (await WorkerProcess.Convert(Host, Read(file, password), TimeSpan.FromSeconds(seconds), cancel)).Bytes;

    [Fact]
    public async Task A_workbook_comes_back_converted()
    {
        FormatConverter.WorkerProgram = Host;
        using var package = OfficePackage.Open((await FormatConverter.ReadAsync(ForeignFormat.Excel, MicroXls.Build(), new ForeignOptions())).Bytes);
        Assert.Contains("Zażółć gęślą jaźń", package.ReadText("xl/sharedStrings.xml"));
    }

    [Fact]
    public async Task A_presentation_comes_back_converted()
    {
        FormatConverter.WorkerProgram = Host;
        using var package = OfficePackage.Open((await FormatConverter.ReadAsync(ForeignFormat.PowerPoint, MicroPpt.Build(OldProtection.New("ą1", 128)), new ForeignOptions { Password = "ą1" })).Bytes);
        Assert.Contains("Zażółć gęślą jaźń", package.ReadText("ppt/slides/slide1.xml"));
    }

    [Fact]
    public async Task A_full_sheet_fits_the_limits()
    {
        var file = MicroXls.Full(12);
        var time = Stopwatch.StartNew();
        using var package = OfficePackage.Open(await Convert(file, 60));
        Assert.True(time.Elapsed.TotalSeconds < 30, $"took {time.Elapsed}");
        Assert.True(package.SizeOf("xl/worksheets/sheet1.xml") > 20_000_000);
    }

    /// <summary>A million and a half cells are 170 MB of XML in an .ods: written in one array that did not fit the limits.</summary>
    [Fact]
    public async Task A_large_sheet_becomes_ods_and_comes_back()
    {
        const int rows = 100_000, columns = 15;
        byte[] package;
        using (var book = BetterNotepad.Sheet.Workbook.New(BetterNotepad.Sheet.SheetCulture.English))
        {
            var values = new BetterNotepad.Sheet.CellValue[rows, columns];
            for (var r = 0; r < rows; r++)
                for (var c = 0; c < columns; c++) values[r, c] = BetterNotepad.Sheet.CellValue.Of(r * 1.25 + c);
            book.Editor.SetValues(book.Sheets[0], new BetterNotepad.Sheet.CellRef(0, 0), values);
            package = book.ToBytes();
        }
        async Task<byte[]> Run(bool write, byte[] file) => (await WorkerProcess.Convert(Host, new WorkerRequest(write, ForeignFormat.Ods, file, new ForeignOptions()), TimeSpan.FromSeconds(60), default)).Bytes;
        using var back = Sheet.SheetCorpus.Open(OfficePackage.Open(await Run(write: false, await Run(write: true, package))));
        var sheet = back.Sheets[0];
        sheet.EnsureLoaded();
        Assert.Equal(new BetterNotepad.Sheet.CellRange(0, 0, rows - 1, columns - 1), sheet.UsedRange);
        foreach (var r in new[] { 0, 1, 40_000, 77_777, rows - 1 })
            for (var c = 0; c < columns; c++) Assert.Equal(r * 1.25 + c, sheet.Value(r, c).Number);
    }

    [Fact]
    public async Task Refusals_keep_their_reason()
    {
        var w = new CompoundWriter();
        w.Add("Workbook", OldProtection.Old("ą1").Workbook(MicroXls.Workbook()));
        var file = w.ToArray();
        Assert.Equal(ForeignProblem.Encrypted, (await Assert.ThrowsAsync<ForeignException>(() => Convert(file))).Problem);
        Assert.Equal(ForeignProblem.WrongPassword, (await Assert.ThrowsAsync<ForeignException>(() => Convert(file, password: "a1"))).Problem);
        Assert.NotEmpty(await Convert(file, password: "ą1"));
        Assert.Equal(ForeignProblem.Failed, (await Assert.ThrowsAsync<ForeignException>(() =>
            WorkerProcess.Convert(Host + ".missing", Read(file), TimeSpan.FromSeconds(5), default))).Problem);
    }

    [Theory]
    [InlineData("hang", 1.5, ForeignProblem.Damaged)]
    [InlineData("idle", 0.7, ForeignProblem.Failed)] // no work done: the computer was busy with something else, the file is not to blame
    [InlineData("overflow", 30, ForeignProblem.Damaged)]
    [InlineData("memory", 30, ForeignProblem.Damaged)]
    [InlineData("exit", 30, ForeignProblem.Damaged)]
    public async Task A_converter_that_misbehaves_ends_in_an_exception(string how, double seconds, object problem)
    {
        var time = Stopwatch.StartNew();
        // also with more input than a pipe takes at once
        foreach (var file in (byte[][])[MicroXls.Build(), new byte[4 << 20]])
            Assert.Equal(problem, (await Assert.ThrowsAsync<ForeignException>(() =>
                WorkerProcess.Convert(Host, Read(file), TimeSpan.FromSeconds(seconds), default, how))).Problem);
        // (a crash writes its report first, which takes a while when all other tests run at the same time)
        Assert.True(time.Elapsed.TotalSeconds < 60, $"{how} took {time.Elapsed}");
    }

    /// <summary>Too much for the memory is no damage; only a small file that asks for that much is not believed.</summary>
    [Theory]
    [InlineData("large")]
    [InlineData("large at the end")]
    public async Task Too_large_is_not_called_damaged(string how)
    {
        async Task<ForeignProblem> Of(WorkerRequest r) => (await Assert.ThrowsAsync<ForeignException>(() => WorkerProcess.Convert(Host, r, TimeSpan.FromSeconds(30), default, how))).Problem;
        Assert.Equal(ForeignProblem.TooLarge, await Of(Read(new byte[4 << 20])));
        Assert.Equal(ForeignProblem.Damaged, await Of(Read(new byte[1000])));
        Assert.Equal(ForeignProblem.TooLarge, await Of(new WorkerRequest(true, ForeignFormat.Excel, new byte[1000], new ForeignOptions())));
    }

    [Fact]
    public async Task Cancelling_stops_the_converter()
    {
        using var cancel = new CancellationTokenSource();
        Process? converter = null;
        // no time is measured, which a busy computer would change: the limit is so far away that only the cancelling can end this
        var conversion = WorkerProcess.Convert(Host, Read(new byte[4 << 20]), TimeSpan.FromMinutes(20), cancel.Token, "hang", id => converter = Process.GetProcessById(id));
        using (converter)
        {
            Assert.False(converter!.HasExited);
            cancel.Cancel();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => conversion.WaitAsync(TimeSpan.FromMinutes(3)));
            Assert.True(converter.WaitForExit(60_000));
        }
    }
}
