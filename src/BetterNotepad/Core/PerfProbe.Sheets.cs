using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using BetterNotepad.Modules.Office;
using BetterNotepad.Modules.Sheet;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf;
using BetterNotepad.Sheet.Wpf.Controls;
using BetterNotepad.UI.Windows;

namespace BetterNotepad.Core;

/// <summary>
/// Work in workbooks: <c>officepivot</c> = the first workbook of the files gets a report over its first sheet (one with a report in it is refreshed),
/// the list of fields, slicers; <c>officegoal</c> = goal seeking, running and stopped; <c>officesave</c> = every file changed and saved in its own
/// format. Each says what a step costs, what stays in memory, and what still moves when nobody touches anything; then everything is closed.
/// </summary>
internal static partial class PerfProbe
{
    /// <summary>One step of work: until it is done and drawn.</summary>
    private static async Task Step(MainWindow w, string what, Func<Task> work)
    {
        await Settle(w, 500);
        var (cpu, longest, sw) = (CpuMs(), new LongestPause(w.Dispatcher), Stopwatch.StartNew());
        await work();
        await w.Dispatcher.InvokeAsync(static () => { }, System.Windows.Threading.DispatcherPriority.Loaded);
        CompleteRender(w.Dispatcher);
        Line($"{what}: {sw.Elapsed.TotalMilliseconds:0} ms, CPU {CpuMs() - cpu:0} ms, longest pause of the UI thread {longest.Stop():0} ms");
    }

    private static Task Step(MainWindow w, string what, Action work) => Step(w, what, () =>
    {
        work();
        return Task.CompletedTask;
    });

    private static async Task RunPivot(MainWindow w, string[] files)
    {
        Record("start (visible)");
        foreach (var f in files)
        {
            if (await OpenTimed(w, f) is not { State: OfficeState.Ready } || w.ActiveView is not OfficeDocumentView { Content: SheetTabContent { View: var view } }) continue;
            var book = view.Book!;
            if (!book.PivotTables.Any())
            {
                PivotTable? made = null;
                await Step(w, "a new report over the first sheet", () =>
                {
                    var data = book.Sheets[0];
                    made = book.Editor.CreatePivotOnNewSheet(book.Editor.PivotSourceFor(data, new CellRange(3, 3, 3, 3)), data, static t => t.Place(1, PivotAxis.Row).Place(2, PivotAxis.Row).Place(3, PivotAxis.Column).AddValue(6));
                    view.ShowSheet(book.Pivot(made.Key)!.Sheet);
                });
            }
            var place = book.PivotTables.First();
            PivotTable Table() => book.Pivot(place.Table.Key)!.Table;
            view.ShowSheet(place.Sheet);
            view.GoTo("Z200"); // outside of the report: no list of fields
            await Settle(w, 1000);
            await Step(w, "list of fields, the first time", () => view.Selection!.Select(place.Range.TopLeft));
            Line($"list of fields: {(view.Pane is null ? "NOT SHOWN" : "shown")}");
            await Step(w, "list of fields gone", () => view.GoTo("Z200"));
            await Step(w, "list of fields, again", () => view.Selection!.Select(place.Range.TopLeft));
            for (var i = 1; i <= 3; i++) await Step(w, $"refresh {i}", () => view.RefreshPivot(Table()));
            await Step(w, "another field in the rows", () => book.Editor.SetPivot(Table().Place(4, PivotAxis.Row)));
            await Step(w, "undo", () => book.Editor.Undo());
            await Step(w, "two slicers", () => view.AddSlicers([1, 4], timeline: false));
            var slicer = ((IEnumerable<SheetSlicer>)place.Sheet.Slicers).First();
            await Step(w, "one item in a slicer", () => book.Editor.SelectInSlicer(slicer, [0]));
            await Step(w, "a timeline", () => view.AddSlicers([0], timeline: true));
            Record("report, slicers, list of fields");
            await Settle(w, 15000);
            Line("nobody touches the report");
            await Idle(w);
            await Rest(w);
            Record($"report ({After})");
        }
        await CloseAll(w);
    }

    private static async Task RunGoal(MainWindow w, string[] files)
    {
        Record("start (visible)");
        if (await OpenTimed(w, files[0]) is not { State: OfficeState.Ready } || w.ActiveView is not OfficeDocumentView { Content: SheetTabContent { View: var view } }) return;
        var (book, sheet) = (view.Book!, view.Sheet!);
        var row = (sheet.UsedRange?.Bottom ?? 0) + 5;
        void Input(int column, string text) => book.Editor.SetInput(sheet, row, column, text);
        Input(0, "1");
        Input(1, $"=A{row + 1}^3+A{row + 1}");
        Input(2, $"=SUM(ROW(1:60000))*0+SIN(A{row + 1})/3"); // never two: the search goes on until its last try
        async Task Seek(string cell, string goal, Func<GoalSeekPanel, Task> then)
        {
            view.GoTo(cell);
            view.OpenGoalSeek();
            var panel = view.GoalPanel!;
            (panel.SetCell.Text, panel.Goal.Text, panel.ByCell.Text) = (cell, goal, $"A{row + 1}");
            Press(panel, "_ok");
            await then(panel);
        }
        await Step(w, "goal seeking that finds", () => Seek($"B{row + 1}", "1010", async _ => await view.GoalTask));
        Line($"goal seeking: {view.GoalPanel?.Now}, A = {sheet.Value(row, 0).Number}");
        if (view.GoalPanel is { } done) Press(done, "_ok"); // keeps it
        await Seek($"C{row + 1}", "2", async panel =>
        {
            await Wait(300);
            Line($"goal seeking while it runs: {panel.Now}");
            await Idle(w);
            Line($"then: {panel.Now}");
            Press(panel, "_cancel");
        });
        await Settle(w, 5000);
        Line("goal seeking stopped");
        await Idle(w);
        Record("goal seeking stopped");
        await CloseAll(w);
    }

    private static void Press(GoalSeekPanel panel, string button) =>
        ((Button)typeof(GoalSeekPanel).GetField(button, BindingFlags.NonPublic | BindingFlags.Instance)!.GetValue(panel)!).RaiseEvent(new RoutedEventArgs(System.Windows.Controls.Primitives.ButtonBase.ClickEvent));

    private static async Task RunSaving(MainWindow w, string[] files)
    {
        Record("start (visible)");
        foreach (var f in files)
        {
            if (await OpenTimed(w, f) is not { State: OfficeState.Ready, Session: { } session } doc) continue;
            var to = Path.Combine(AppEnv.LocalDir, Path.GetFileName(f));
            for (var i = 1; i <= 3; i++)
            {
                await Step(w, $"{doc.Title}: a change", () => OfficeProbe.Append(session, "perf probe edit " + i));
                await Settle(w, 1500); // the working copy
                await Step(w, $"{doc.Title}: save {i}", async () =>
                {
                    if (!await doc.SaveToAsync(to)) Line("PERF FAIL: not saved");
                });
            }
            Line($"{Path.GetFileName(f)}: {new FileInfo(f).Length} bytes, saved {(File.Exists(to) ? new FileInfo(to).Length : -1)}");
            Record($"{Path.GetFileName(f)} saved");
        }
        await CloseAll(w);
    }

    /// <summary>Every Office tab closed: what is left a while after it, and which of our own libraries were needed for all this.</summary>
    private static async Task CloseAll(MainWindow w)
    {
        foreach (var d in w.Model.AllDocuments.OfType<OfficeDocument>().ToList())
        {
            await d.SaveToAsync(Path.Combine(AppEnv.LocalDir, "closed " + Path.GetFileName(d.FilePath ?? d.Title))); // nothing is asked then
            await w.CloseTabAsync(w.Model.ActiveGroup, d);
        }
        await Wait(26000);
        Record("all closed +26 s");
        Loaded();
    }

    /// <summary>Our own libraries that are in memory now.</summary>
    private static void Loaded() => Line("own libraries loaded: " + string.Join(", ", AppDomain.CurrentDomain.GetAssemblies().Select(static a => a.GetName().Name!).Where(static n => n.StartsWith("BetterNotepad", StringComparison.Ordinal)).Order()));
}
