using System.Diagnostics;
using BetterNotepad.Office.Legacy;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Protection;

namespace BetterNotepad.Office.Tests.Legacy;

/// <summary>The converter in a process of its own: what a broken file can do to it must not reach this one.</summary>
public class WorkerProcessTests
{
    private static readonly string Host = Path.Combine(AppContext.BaseDirectory, "BetterNotepad.Office.LegacyHost.exe");

    private static Task<byte[]> Convert(byte[] file, double seconds = 30, CancellationToken cancel = default, string? password = null) =>
        WorkerProcess.Convert(Host, LegacyKind.Excel, file, password, TimeSpan.FromSeconds(seconds), cancel);

    [Fact]
    public async Task A_workbook_comes_back_converted()
    {
        LegacyConverter.WorkerProgram = Host;
        using var package = OfficePackage.Open(await LegacyConverter.ToXlsxAsync(new MemoryStream(MicroXls.Build())));
        Assert.Contains("Zażółć gęślą jaźń", package.ReadText("xl/sharedStrings.xml"));
    }

    [Fact]
    public async Task A_presentation_comes_back_converted()
    {
        LegacyConverter.WorkerProgram = Host;
        using var package = OfficePackage.Open(await LegacyConverter.ToPptxAsync(new MemoryStream(MicroPpt.Build(OldProtection.New("ą1", 128))), "ą1"));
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

    [Fact]
    public async Task Refusals_keep_their_reason()
    {
        var w = new CompoundWriter();
        w.Add("Workbook", OldProtection.Old("ą1").Workbook(MicroXls.Workbook()));
        var file = w.ToArray();
        Assert.Equal(LegacyProblem.Encrypted, (await Assert.ThrowsAsync<LegacyException>(() => Convert(file))).Problem);
        Assert.Equal(LegacyProblem.WrongPassword, (await Assert.ThrowsAsync<LegacyException>(() => Convert(file, password: "a1"))).Problem);
        Assert.NotEmpty(await Convert(file, password: "ą1"));
        Assert.Equal(LegacyProblem.Failed, (await Assert.ThrowsAsync<LegacyException>(() =>
            WorkerProcess.Convert(Host + ".missing", LegacyKind.Excel, file, null, TimeSpan.FromSeconds(5), default))).Problem);
    }

    [Theory]
    [InlineData("hang", 1.5, LegacyProblem.Damaged)]
    [InlineData("idle", 0.7, LegacyProblem.Failed)] // no work done: the computer was busy with something else, the file is not to blame
    [InlineData("overflow", 30, LegacyProblem.Damaged)]
    [InlineData("memory", 30, LegacyProblem.Damaged)]
    [InlineData("exit", 30, LegacyProblem.Damaged)]
    public async Task A_converter_that_misbehaves_ends_in_an_exception(string how, double seconds, object problem)
    {
        var time = Stopwatch.StartNew();
        // also with more input than a pipe takes at once
        foreach (var file in (byte[][])[MicroXls.Build(), new byte[4 << 20]])
            Assert.Equal(problem, (await Assert.ThrowsAsync<LegacyException>(() =>
                WorkerProcess.Convert(Host, LegacyKind.Excel, file, null, TimeSpan.FromSeconds(seconds), default, how))).Problem);
        // (a crash writes its report first, which takes a while when all other tests run at the same time)
        Assert.True(time.Elapsed.TotalSeconds < 60, $"{how} took {time.Elapsed}");
    }

    [Fact]
    public async Task Cancelling_stops_the_converter()
    {
        using var cancel = new CancellationTokenSource();
        Process? converter = null;
        // no time is measured, which a busy computer would change: the limit is so far away that only the cancelling can end this
        var conversion = WorkerProcess.Convert(Host, LegacyKind.Excel, new byte[4 << 20], null, TimeSpan.FromMinutes(20), cancel.Token, "hang", id => converter = Process.GetProcessById(id));
        using (converter)
        {
            Assert.False(converter!.HasExited);
            cancel.Cancel();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => conversion.WaitAsync(TimeSpan.FromMinutes(3)));
            Assert.True(converter.WaitForExit(60_000));
        }
    }
}
