using System.Diagnostics;
using System.Windows.Input;
using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>
/// Times on the big generated workbook (100 000 rows). Printed, with generous limits: they only fail when something is badly wrong.
/// Numbers worth quoting come from a Release build on a quiet machine.
/// </summary>
public sealed class GridSpeed(Xunit.Abstractions.ITestOutputHelper output)
{
    private static double Ms(long from) => Stopwatch.GetElapsedTime(from).TotalMilliseconds;

    [Fact]
    public void OpeningAndScrollingABigSheet()
    {
        if (GridHarness.Corpus is not { } corpus || Path.Combine(corpus, "xlsx", "13-big.xlsx") is var path && !File.Exists(path)) return;
        GridHarness.OnUi(() =>
        {
            for (var round = 0; round < 3; round++)
            {
                GC.Collect();
                var before = GC.GetTotalMemory(true);
                var t = Stopwatch.GetTimestamp();
                using var book = Workbook.Open(OfficePackage.Open(File.ReadAllBytes(path)), SheetCulture.Polish);
                var view = new WorkbookView(new WorkbookViewOptions { Animated = static () => false });
                view.Resources.MergedDictionaries.Add(ViewHarness.Theme(false));
                view.Book = book;
                // as in the app: the first rows arrive from the background and are drawn
                while (view.Surface.CellsShown == 0 && Ms(t) < 20_000)
                {
                    GridHarness.Pump(System.Windows.Threading.DispatcherPriority.Background);
                    GridHarness.Draw(view, 1600, 900);
                }
                var first = Ms(t);
                while (view.Sheet!.State != LoadState.Ready && Ms(t) < 60_000) GridHarness.Pump(System.Windows.Threading.DispatcherPriority.Background);
                GridHarness.Pump();
                var all = Ms(t);
                GridHarness.Draw(view, 1600, 900);
                GC.Collect();
                var memory = (GC.GetTotalMemory(true) - before) / 1048576.0;

                // a wheel turned through the sheet: every frame scrolls by a notch, some tiles are new
                var rows = view.Surface.Layout.MainRows;
                var frames = new List<double>();
                var tiles = view.Surface.TilesDrawn;
                for (var i = 0; i < 300; i++)
                {
                    var f = Stopwatch.GetTimestamp();
                    view.ScrollBy(rows, -120, sideways: false);
                    view.UpdateLayout();
                    frames.Add(Ms(f));
                }
                frames.Sort();
                var perFrame = (view.Surface.TilesDrawn - tiles) / 300.0;

                // jumps: everything is new
                var jumps = new List<double>();
                for (var i = 1; i <= 40; i++)
                {
                    var f = Stopwatch.GetTimestamp();
                    view.ScrollTo(new CellRef(i * 2400, 0));
                    view.UpdateLayout();
                    jumps.Add(Ms(f));
                }
                jumps.Sort();
                var keys = Stopwatch.GetTimestamp();
                view.HandleKey(Key.End, false, true, false);
                view.UpdateLayout();
                view.HandleKey(Key.Home, false, true, false);
                view.HandleKey(Key.Down, false, true, false);
                view.UpdateLayout();
                var keysTook = Ms(keys);
                // finding a text nobody has and counting one in every seventh row, over 1.1 million cells
                view.OpenFind(replace: false);
                var find = Stopwatch.GetTimestamp();
                view.Finder!.Pattern = "Wkręt";
                view.Finder.Now();
                var longest = 0.0;
                while (view.IsSearching)
                {
                    var step = Stopwatch.GetTimestamp();
                    GridHarness.Pump(System.Windows.Threading.DispatcherPriority.Background);
                    longest = Math.Max(longest, Ms(step));
                }
                output.WriteLine($"  find: {view.Found.Count} cells in {Ms(find):0} ms, longest time without looking at the keyboard {longest:0} ms");
                view.CloseFind();
                var sum = Stopwatch.GetTimestamp();
                view.HandleKey(Key.A, false, true, false);
                // the summary starts a moment later, off this thread: wait for the one that covers everything
                while (view.Summary is not { Count: > 1_000_000 } && Ms(sum) < 20_000) GridHarness.Pump(System.Windows.Threading.DispatcherPriority.Background);
                output.WriteLine($"  select all: {Ms(sum):0} ms until its sum is there ({view.Summary?.Count} cells, sum {view.Summary?.Sum:0})");
                output.WriteLine($"round {round + 1}: first rows drawn {first:0} ms, all rows {all:0} ms, managed memory {memory:0} MB; scroll frame median {frames[150]:0.0} ms, "
                    + $"95 % {frames[285]:0.0} ms, worst {frames[^1]:0.0} ms ({perFrame:0.0} tiles per frame); jump median {jumps[20]:0.0} ms; Ctrl+End, Ctrl+Home, "
                    + $"Ctrl+Down {keysTook:0} ms; kept {view.Surface.TilesKept} tiles");
                Assert.True(frames[150] < 60, "scrolling is slow");
                view.Dispose();
            }
        });
    }

    [Fact]
    public void ReadingAlone()
    {
        if (GridHarness.Corpus is not { } corpus || Path.Combine(corpus, "xlsx", "13-big.xlsx") is var path && !File.Exists(path)) return;
        var bytes = File.ReadAllBytes(path);
        for (var round = 0; round < 6; round++)
        {
            GC.Collect();
            var t = Stopwatch.GetTimestamp();
            using var book = Workbook.Open(OfficePackage.Open(bytes), SheetCulture.Polish);
            var structure = Ms(t);
            book.LoadAllAsync().GetAwaiter().GetResult();
            var all = Ms(t);
            var state = book.Sheets[0].State;
            long cells = 0;
            double sum = 0;
            book.Sheets[0].ForEachCell(new CellRange(0, 0, CellRef.MaxRows - 1, CellRef.MaxColumns - 1), (in SheetCell c) =>
            {
                cells++;
                if (c.Value.Kind == ValueKind.Number) sum += c.Value.Number;
            });
            var visited = Ms(t);
            // the least it can take: only unpacking the sheet's part, on one thread
            var z = Stopwatch.GetTimestamp();
            long length = 0;
            using (var zip = new System.IO.Compression.ZipArchive(new MemoryStream(bytes)))
            using (var part = zip.GetEntry("xl/worksheets/sheet1.xml")!.Open())
            {
                var buffer = new byte[1 << 16];
                for (int n; (n = part.Read(buffer)) > 0;) length += n;
            }
            output.WriteLine($"round {round + 1}: structure {structure:0} ms, LoadAllAsync back after {all:0} ms with state {state}, every cell visited after {visited:0} ms, {cells} cells, "
                + $"sum {sum:0}; unpacking alone {Ms(z):0} ms for {length / 1048576.0:0.0} MB");
        }
    }
}
