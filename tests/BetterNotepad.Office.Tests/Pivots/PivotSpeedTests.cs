using System.Diagnostics;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;
using Xunit.Abstractions;

namespace BetterNotepad.Office.Tests.Pivots;

/// <summary>Reports over 100 000 rows. The limits are far above what a quiet computer needs: they find something that got ten times slower.</summary>
public class PivotSpeedTests(ITestOutputHelper output)
{
    [ExcelFact]
    public void A_hundred_thousand_rows()
    {
        var file = Directory.GetFiles(Path.Combine(ExcelTruthTests.Folder!, "big"), "*.xlsx").Order(StringComparer.Ordinal).First();
        using var w = Sheet.SheetCorpus.Open(file);
        long Time(string what, Action action)
        {
            var before = GC.GetTotalAllocatedBytes(true);
            var watch = Stopwatch.StartNew();
            action();
            watch.Stop();
            output.WriteLine($"{what}: {watch.ElapsedMilliseconds} ms, {(GC.GetTotalAllocatedBytes(true) - before) >> 20} MB");
            return watch.ElapsedMilliseconds;
        }
        Time("sheets", () => { foreach (var s in w.Sheets) s.EnsureLoaded(); });
        PivotTable T() => w.PivotTables.First().Table;
        Time("definition and lines", () => T());
        Time("records of the file", () => _ = T().Cache.HasRecords);
        var slowest = 0L;
        for (var i = 0; i < 3; i++) slowest = Time("refresh " + i, () => w.Editor.RefreshPivot(T()));
        output.WriteLine($"{T().Cache.RecordCount} records, {T().Fields.Count} fields, report {w.PivotTables.First().Range}, data {T().Cache.Records!.Bytes >> 20} MB");
        for (var f = 0; f < T().Fields.Count; f++)
        {
            var field = f;
            if (T().Fields[f].Axis == PivotAxis.None && T().Cache.Items(f).Count < 5000) Time($"place {T().NameOf(f)} ({T().Cache.Items(f).Count} items)", () => { try { w.Editor.SetPivot(T().Place(field, PivotAxis.Row)); } catch (PivotException e) { output.WriteLine(e.Message); } });
        }
        Time("undo", () => w.Editor.Undo());
        Time("sort by value", () => w.Editor.SetPivot(T().Sort(T().RowFields[0], PivotSortOrder.Descending, 0)));
        Time("saving", () => w.ToBytes());
        var made = 0L;
        var source = w.SourceNow(T().Cache);
        var next = w.Editor.AddSheet(9);
        made = Time("a new one", () => w.Editor.CreatePivot(source, next, new CellRef(2, 0)));
        Assert.True(slowest < 10_000 && made < 10_000, $"{slowest} {made}");
    }
}
