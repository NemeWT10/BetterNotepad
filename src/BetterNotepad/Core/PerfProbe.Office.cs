using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Documents;
using BetterNotepad.Modules.Office;
using BetterNotepad.Modules.Sheet;
using BetterNotepad.Modules.Slides;
using BetterNotepad.Modules.Word;
using BetterNotepad.UI.Windows;

namespace BetterNotepad.Core;

/// <summary>
/// Word, Excel and PowerPoint scenarios of the probe; the files come from <c>BETTERNOTEPAD_PERF_FILES</c> (apart by ";").
/// <c>start</c> = the files are on the command line: process start → first page on screen; <c>open</c> = every file opened in turn in the running
/// app: time to its first page and until all of it is there; <c>office</c> = memory with the files open, hidden, let go of, closed again;
/// <c>officetray</c> = the files open (and one of each kind edited), then the tray timeline; <c>officecycle</c> = rounds of tray → back → work;
/// <c>officeidle</c> = every file in front for a while without a hand on it; <c>officerest</c> = the same without an edit, and for presentations with the pane of animations and during a show; <c>officeleak</c> = opened and closed many times; <c>officebackup</c> = what the
/// working copy of an edited file costs the UI thread; <c>officeshow</c> = a slide show of every presentation: until its first slide shows, memory while it runs and after it;
/// <c>officepivot</c>, <c>officegoal</c>, <c>officesave</c> = work in workbooks, and saving (PerfProbe.Sheets.cs).
/// </summary>
internal static partial class PerfProbe
{
    private static bool IsOfficeScenario => Scenario is "start" or "open" or "realword" || Scenario.StartsWith("office", StringComparison.Ordinal);

    private static string[] OfficeFiles => (Environment.GetEnvironmentVariable("BETTERNOTEPAD_PERF_FILES") ?? "").Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);

    private static async Task RunOffice(MainWindow w)
    {
        var files = OfficeFiles;
        switch (Scenario)
        {
            case "start":
                await Settle(w, 1500);
                Record("start + 1.5 s");
                break;
            case "open":
                Record("start (visible)");
                foreach (var f in files) await OpenTimed(w, f);
                break;
            case "office":
                await RunOfficeMemory(w, files);
                break;
            case "officetray":
                Record("start (visible)");
                await OpenOffice(w, files, edit: true);
                await RunTray(w, "office files used");
                break;
            case "officecycle":
                await OpenOffice(w, files, edit: true);
                await Cycles(w);
                break;
            case "officeidle":
                Record("start (visible)");
                await OpenOffice(w, files, edit: true);
                foreach (var d in w.Model.AllDocuments.OfType<OfficeDocument>().ToList())
                {
                    w.Model.ActiveGroup.Active = d;
                    await Settle(w, 25000); // the working copy, spelling and what else follows an edit
                    Line($"in front: {d.Title}");
                    await Idle(w);
                }
                break;
            case "officerest":
                await RunRest(w, files);
                break;
            case "realword":
                await RunRealWord(w, files);
                break;
            case "officekinds":
                await RunKinds(w, files);
                break;
            case "officeleak":
                await RunOfficeLeaks(w, files);
                break;
            case "officeshow":
                await RunShow(w, files);
                break;
            case "officebackup":
                await RunOfficeBackup(w, files);
                break;
            case "officepivot":
                await RunPivot(w, files);
                break;
            case "officegoal":
                await RunGoal(w, files);
                break;
            case "officesave":
                await RunSaving(w, files);
                break;
        }
    }

    // ───────────── opening ─────────────

    [System.Runtime.InteropServices.LibraryImport("kernel32.dll", EntryPoint = "GetCurrentThread")]
    private static partial IntPtr ThisThread();

    [System.Runtime.InteropServices.LibraryImport("kernel32.dll", EntryPoint = "GetThreadTimes")]
    [return: System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.Bool)]
    private static partial bool TimesOf(IntPtr thread, out long created, out long ended, out long kernel, out long user);

    /// <summary>Processor time of the calling thread in ms: much less than what passed means that it waited.</summary>
    private static double ThreadCpu() => TimesOf(ThisThread(), out _, out _, out var kernel, out var user) ? (kernel + user) / 10000.0 : 0;

    /// <summary>From the first moment of the app on (called while it starts): when is the first page of the file on the command line on screen?</summary>
    private static void WatchStart(MainWindow w)
    {
        // with BETTERNOTEPAD_PERF_STEPS=1 also what the thread of the window did until then: passes, collections, and whether it worked or waited
        var steps = Environment.GetEnvironmentVariable("BETTERNOTEPAD_PERF_STEPS") == "1" ? new List<string>() : null;
        var began = Process.GetCurrentProcess().StartTime;
        double Now() => (DateTime.Now - began).TotalMilliseconds;
        var collected = 0;
        var locks = Monitor.LockContentionCount;
        void Step(string what)
        {
            var g = GC.CollectionCount(0);
            var gc = g == collected ? "" : $" [GC {g}/{GC.CollectionCount(1)}/{GC.CollectionCount(2)}, {GC.GetGCMemoryInfo(GCKind.Any) switch { var i => $"gen {i.Generation}, {i.HeapSizeBytes >> 20} MB heap, {i.TotalCommittedBytes >> 20} MB committed, compacted {i.Compacted}" }}, paused {GC.GetTotalPauseDuration().TotalMilliseconds:0} ms]";
            collected = g;
            var waits = Monitor.LockContentionCount;
            steps!.Add($"{Now():0} {what} ({GC.GetTotalAllocatedBytes() >> 20} MB, this thread {ThreadCpu():0} ms, {System.Runtime.JitInfo.GetCompiledMethodCount(true)} methods compiled here, {System.Runtime.JitInfo.GetCompiledMethodCount()} in all{(waits > locks ? $", {waits - locks} waits for locks" : "")}){gc}");
            locks = waits;
        }
        var from = 0.0;
        if (steps is not null)
        {
            Step("watch");
            w.Dispatcher.Hooks.OperationStarted += (_, _) => from = Now();
            w.LayoutUpdated += (_, _) => Step("layout done");
            w.Dispatcher.Hooks.OperationCompleted += (_, e) =>
            {
                if (Now() - from >= 4) Step($"op of {Now() - from:0} ms {Describe(e.Operation)}");
            };
        }
        void OnFrame(object? sender, EventArgs e)
        {
            if (steps is not null) Step("frame");
            if (!HasFirstPage(w)) return;
            CompositionTarget.Rendering -= OnFrame;
            CompleteRender(w.Dispatcher);
            if (steps is not null)
            {
                Step("composed");
                Line("  " + string.Join("\n  ", steps));
            }
            Line($"process start → first page on screen: {(DateTime.Now - Process.GetCurrentProcess().StartTime).TotalMilliseconds:0} ms ({w.ActiveDocument?.Title})");
        }
        CompositionTarget.Rendering += OnFrame;
    }

    /// <summary>Something of the document is drawn: the first page, the first cells, the first slide.</summary>
    private static bool HasFirstPage(MainWindow w) => (w.ActiveView as OfficeDocumentView)?.Content switch
    {
        WordContent c => c.View.Status.Pages > 0,
        SheetTabContent c => c.View.Surface.CellsShown > 0,
        SlidesContent s => SlidesProbe.HasDrawn(s),
        _ => false,
    };

    internal static Action<string>? Mark;

    private static async Task<OfficeDocument?> OpenTimed(MainWindow w, string file, bool record = true)
    {
        Jit?.Tell(); // until now
        var (jit0, compiled0, cpu0) = (System.Runtime.JitInfo.GetCompilationTime(), System.Runtime.JitInfo.GetCompiledMethodCount(), CpuMs());
        var longest = new LongestPause(w.Dispatcher);
        var steps = new List<string>();
        var sw = Stopwatch.StartNew();
        void Step(string what)
        {
            lock (steps) steps.Add($"{what} {sw.Elapsed.TotalMilliseconds:0}");
        }
        Mark = Step;
        var traced = Environment.GetEnvironmentVariable("BETTERNOTEPAD_PERF_STEPS") == "1";
        var opStart = 0.0;
        void OnOpStarted(object? s, DispatcherHookEventArgs e) => opStart = sw.Elapsed.TotalMilliseconds;
        void OnOpDone(object? s, DispatcherHookEventArgs e)
        {
            var ms = sw.Elapsed.TotalMilliseconds - opStart;
            if (ms >= 4) Step($"[op {ms:0} ms {Describe(e.Operation)}]");
        }
        if (traced)
        {
            w.Dispatcher.Hooks.OperationStarted += OnOpStarted;
            w.Dispatcher.Hooks.OperationCompleted += OnOpDone;
        }
        w.OpenFile(file);
        Step("tab");
        var doc = w.ActiveDocument as OfficeDocument;
        void OnState() => Step(doc!.State.ToString());
        if (doc is not null) doc.StateChanged += OnState;
        var frames = 0;
        void OnFrame(object? sender, EventArgs e) => Step("frame " + ++frames);
        CompositionTarget.Rendering += OnFrame;
        await FirstPage(w);
        var first = sw.Elapsed;
        CompositionTarget.Rendering -= OnFrame;
        if (doc is not null) doc.StateChanged -= OnState;
        if (traced)
        {
            w.Dispatcher.Hooks.OperationStarted -= OnOpStarted;
            w.Dispatcher.Hooks.OperationCompleted -= OnOpDone;
            lock (steps) Line("  " + string.Join(", ", steps));
        }
        if (doc is null || doc.State != OfficeState.Ready)
        {
            Line($"open {Path.GetFileName(file)}: NOT SHOWN ({doc?.State})");
            longest.Stop();
            return doc;
        }
        var thumbnails = "";
        if ((w.ActiveView as OfficeDocumentView)?.Content is SlidesContent slides)
        {
            await SlidesProbe.Thumbnails(slides);
            thumbnails = $"thumbnails in sight {sw.Elapsed.TotalMilliseconds:0} ms, ";
        }
        await Everything(w, doc);
        var all = sw.Elapsed;
        var jit = System.Runtime.JitInfo.GetCompilationTime() - jit0;
        Line($"open {Path.GetFileName(file)}: first page {first.TotalMilliseconds:0} ms, {thumbnails}everything {all.TotalMilliseconds:0} ms; CPU {CpuMs() - cpu0:0} ms, of it JIT {jit.TotalMilliseconds:0} ms ({System.Runtime.JitInfo.GetCompiledMethodCount() - compiled0} methods), longest pause of the UI thread {longest.Stop():0} ms");
        Jit?.Tell();
        await Settle(w, 1500);
        if (record) Record(Path.GetFileName(file));
        return doc;
    }

    /// <summary>The first page is drawn and composed.</summary>
    private static async Task FirstPage(MainWindow w)
    {
        var done = new TaskCompletionSource();
        var limit = Stopwatch.StartNew();
        void OnFrame(object? sender, EventArgs e)
        {
            var failed = (w.ActiveDocument as OfficeDocument)?.State is OfficeState.Failed or OfficeState.NeedsPassword;
            if (!HasFirstPage(w) && !failed && limit.Elapsed.TotalSeconds < 60) return;
            CompositionTarget.Rendering -= OnFrame;
            CompleteRender(w.Dispatcher);
            done.TrySetResult();
        }
        CompositionTarget.Rendering += OnFrame;
        await done.Task;
    }

    private static async Task Everything(MainWindow w, OfficeDocument doc)
    {
        if (doc.Session is { } s) await s.FullyLoaded;
        if ((w.ActiveView as OfficeDocumentView)?.Content is WordContent c)
        {
            await c.View.WhenLaidOut();
            for (var i = 0; i < 200 && c.View.IsLoadingPictures; i++) await Wait(10);
        }
        await w.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ContextIdle);
    }

    /// <summary>How long the UI thread did not answer at most: a thread of its own asks it all the time.</summary>
    private sealed class LongestPause
    {
        private readonly Thread _thread;
        private volatile bool _stop;
        private double _longest;

        public LongestPause(Dispatcher ui)
        {
            _thread = new Thread(() =>
            {
                while (!_stop)
                {
                    var sw = Stopwatch.StartNew();
                    var op = ui.InvokeAsync(() => { }, DispatcherPriority.Send);
                    op.Task.Wait(20000);
                    _longest = Math.Max(_longest, sw.Elapsed.TotalMilliseconds);
                    Thread.Sleep(1);
                }
            }) { IsBackground = true, Name = "Probe" };
            _thread.Start();
        }

        public double Stop()
        {
            _stop = true; // not joined: it may be waiting for this very thread
            return _longest;
        }
    }

    /// <summary>Opens the files one after the other and works a little in each: scrolls, and changes something in the first of every kind.</summary>
    private static async Task OpenOffice(MainWindow w, IEnumerable<string> files, bool edit)
    {
        var edited = new HashSet<DocumentKind>();
        foreach (var f in files)
        {
            if (await OpenTimed(w, f) is not { State: OfficeState.Ready, Session: { } session } doc || w.ActiveView is not OfficeDocumentView { Content: { } content }) continue;
            await Scroll(w, content);
            if (!edit || !edited.Add(doc.Kind)) continue;
            OfficeProbe.Append(session, "perf probe edit");
            await Settle(w, 1000);
        }
        await Settle(w, 2500); // the working copies are written
        Record("office files used");
    }

    private static async Task Scroll(MainWindow w, IOfficeContent content)
    {
        for (var i = 1; i <= 5; i++)
        {
            if (content is WordContent word) word.View.ScrollToPage(Math.Min(i * 2, Math.Max(0, word.View.Status.Pages - 1)));
            else if (content is SlidesContent) SlidesProbe.Go(content, i * 2);
            else ((SheetTabContent)content).View.GoTo("A" + i * 200);
            await Settle(w, 60);
        }
        // back to where there are cells: a tab comes back at the place it was left, and that something is drawn is seen by its cells
        if (content is SheetTabContent sheet) sheet.View.GoTo("A1");
        await Settle(w, 60);
    }

    // ───────────── memory ─────────────

    private static async Task RunOfficeMemory(MainWindow w, string[] files)
    {
        // a text tab stays (one with something in it: the first file takes the place of an empty one)
        Record("start (visible)");
        var text = w.ActiveDocument!;
        w.ActiveView?.Editor?.Document.Insert(0, "stays open");
        foreach (var f in files)
        {
            await OpenTimed(w, f, record: false);
            if (w.ActiveView is OfficeDocumentView { Content: { } c }) await Scroll(w, c);
            await Rest(w);
            Record($"{Path.GetFileName(f)} open ({After})");
        }
        if (NamesHolders) HeapByHolder(w);
        w.Model.ActiveGroup.Active = text;
        await Settle(w, 1000);
        Record("hidden behind a text tab +1 s");
        await Wait(21000); // drawings go after 20 s
        Record("hidden +22 s");
        foreach (var d in w.Model.AllDocuments.OfType<OfficeDocument>().ToList())
        {
            var s = d.Session;
            Line($"let go of {d.Title}: {d.TryRelease()} (modified {s?.IsModified}, history {s?.HasHistory}, loaded {s?.FullyLoaded.Status})");
        }
        OfficeModule.GiveBackSoon();
        await Wait(5000);
        Record("let go of (after 3 min hidden)");
        foreach (var f in files) await OpenTimed(w, f, record: false); // shown again
        await Rest(w);
        Record($"shown again ({After})");
        foreach (var d in w.Model.AllDocuments.OfType<OfficeDocument>().ToList()) await w.CloseTabAsync(w.Model.ActiveGroup, d);
        await Wait(6000);
        Record("all Office tabs closed +6 s");
        Line(CommitBreakdown());
        await Wait(20000);
        Record("all Office tabs closed +26 s");
        await RunTray(w, "after closing");
    }

    /// <summary>With BETTERNOTEPAD_PERF_COLLECT=1 a collection by force, for comparing what is held; else nothing but time: what the program does by itself.</summary>
    private static bool Forces => Environment.GetEnvironmentVariable("BETTERNOTEPAD_PERF_COLLECT") == "1";

    private static bool NamesHolders => Environment.GetEnvironmentVariable("BETTERNOTEPAD_PERF_HEAP") == "1";

    private static string After => Forces ? "after GC" : "+10 s";

    private static Task Rest(MainWindow w) => Forces ? CollectNow(w) : Wait(10000);

    private static async Task CollectNow(MainWindow w)
    {
        await Settle(w, 300);
        GC.Collect(2, GCCollectionMode.Forced, blocking: true, compacting: true);
        GC.WaitForPendingFinalizers();
        GC.Collect(2, GCCollectionMode.Forced, blocking: true, compacting: true);
        await Settle(w, 300);
    }

    /// <summary>
    /// Opens and closes every file many times: memory must settle by itself, and nothing of a closed document may stay alive. Only behind the last
    /// round a collection is forced: what it still finds is held by something, and that is named.
    /// </summary>
    private static async Task RunOfficeLeaks(MainWindow w, string[] files)
    {
        var rounds = int.TryParse(Environment.GetEnvironmentVariable("BETTERNOTEPAD_PERF_ROUNDS"), out var n) ? n : 10;
        Record("start (visible)");
        var alive = new List<(string Name, WeakReference Ref)>();
        for (var round = 1; round <= rounds; round++)
        {
            foreach (var f in files) alive.AddRange(await OpenAndClose(w, f));
            await Wait(8000); // the last one closed: a collection 3 s later
            if (Forces || round == rounds)
            {
                Record($"round {round}: closed +8 s");
                Line("before a collection by force: still alive: " + Left(alive));
                await CollectNow(w);
            }
            Record($"round {round}: closed");
            Line($"round {round}: still alive: {Left(alive)}");
        }
        foreach (var (name, held) in alive.Where(static a => a.Ref.IsAlive).DistinctBy(static a => a.Name).ToList()) Line($"held: {name}: {HolderOf(w, held)}");
        if (NamesHolders) HeapByHolder(w);
        Line(CommitBreakdown());
    }

    private static string Left(List<(string Name, WeakReference Ref)> alive) =>
        alive.Where(static a => a.Ref.IsAlive).GroupBy(static a => a.Name).Select(static g => $"{g.Key} ×{g.Count()}").ToList() is { Count: > 0 } left ? string.Join(", ", left) : "nothing";

    /// <summary>The shortest way of references from static fields or the window to an object: what keeps a closed document in memory.</summary>
    private static string HolderOf(MainWindow w, WeakReference target)
    {
        var from = new Dictionary<object, (object? Parent, string Field)>(ReferenceEqualityComparer.Instance);
        var next = new Queue<object>();
        void Add(object? o, object? parent, string field)
        {
            if (o is null or string or Type or Pointer or WeakReference || ReferenceEquals(o, from) || ReferenceEquals(o, next) || ReferenceEquals(o, target)) return;
            var t = o.GetType();
            if (t.IsPrimitive || t.IsEnum || t.IsArray && t.GetElementType() is { IsPrimitive: true } || t.FullName is { } n && (n.StartsWith("System.WeakReference", StringComparison.Ordinal) || n.StartsWith("System.Reflection", StringComparison.Ordinal))) return;
            if (from.TryAdd(o, (parent, field))) next.Enqueue(o);
        }
        Add(w, null, "main window");
        foreach (var a in AppDomain.CurrentDomain.GetAssemblies())
            foreach (var t in a.GetTypes())
            {
                if (t.ContainsGenericParameters || t.Name.Contains("PerfProbe", StringComparison.Ordinal) || a.GetName().Name!.StartsWith("Microsoft.Web", StringComparison.Ordinal)) continue;
                foreach (var f in t.GetFields(BindingFlags.Static | BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.DeclaredOnly))
                {
                    if (f.IsLiteral || f.FieldType.IsPrimitive || f.FieldType.IsPointer || f.FieldType.IsByRefLike) continue;
                    try
                    {
                        Add(f.GetValue(null), null, t.Name + "." + f.Name);
                    }
                    catch (Exception ex) when (ex is TargetInvocationException or TypeInitializationException or NotSupportedException or FieldAccessException or InvalidOperationException)
                    {
                        // a class that does not start here
                    }
                }
            }
        var goal = target.Target;
        while (next.TryDequeue(out var o))
        {
            if (ReferenceEquals(o, goal))
            {
                var path = new List<string>();
                for (var at = o; at is not null; at = from[at].Parent) path.Add($"{from[at].Field} → {at.GetType().Name}");
                path.Reverse();
                return string.Join(" | ", path);
            }
            if (o is Array { Length: > 0 } array)
            {
                if (array.Rank == 1 && !array.GetType().GetElementType()!.IsPointer)
                    foreach (var item in array) Add(item, o, "[]");
                continue;
            }
            for (var t = o.GetType(); t is not null && t != typeof(object); t = t.BaseType)
                foreach (var f in t.GetFields(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.DeclaredOnly))
                    if (!f.FieldType.IsPrimitive && !f.FieldType.IsPointer && !f.FieldType.IsFunctionPointer && !f.FieldType.IsEnum) Add(f.GetValue(o), o, f.Name);
        }
        return $"not found among {from.Count} objects";
    }

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
    private static async Task<List<(string, WeakReference)>> OpenAndClose(MainWindow w, string file)
    {
        w.OpenFile(file);
        await FirstPage(w);
        var doc = (OfficeDocument)w.ActiveDocument!;
        await Everything(w, doc);
        await Settle(w, 100);
        var refs = Parts(w, doc);
        await w.CloseTabAsync(w.Model.ActiveGroup, doc);
        await Settle(w, 50);
        return refs;
    }

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
    private static List<(string, WeakReference)> Parts(MainWindow w, OfficeDocument doc)
    {
        var refs = new List<(string, WeakReference)> { (doc.GetType().Name, new(doc)), (doc.Session!.GetType().Name, new(doc.Session)) };
        if (w.ActiveView is OfficeDocumentView { Content: { } c } view)
        {
            refs.Add((view.GetType().Name, new(view)));
            refs.Add((c.GetType().Name, new(c)));
            if (c is WordContent word) refs.AddRange([("WordView", new(word.View)), ("WordDocument", new(word.View.Editor.Document))]);
            if (c is SheetTabContent sheet) refs.AddRange([("WorkbookView", new(sheet.View)), ("Workbook", new(sheet.View.Book))]);
            if (c is SlidesContent) refs.AddRange(SlidesProbe.Parts(c, doc.Session));
            if (((RibbonedContent)c).Ribbon is { } ribbon) refs.Add(("RibbonView", new(ribbon)));
        }
        return refs;
    }

    /// <summary>Every kind of file once in this very exe, all views of it, then print view and PDF for Word, Excel and PowerPoint: nothing may be missing in the bundle.</summary>
    private static async Task RunKinds(MainWindow w, string[] files)
    {
        foreach (var f in files)
        {
            w.OpenFile(f);
            await Settle(w, 1500);
            if (w.ActiveDocument is OfficeDocument { State: OfficeState.Loading } loading) for (var i = 0; i < 100 && loading.State == OfficeState.Loading; i++) await Wait(100);
            var modes = "";
            if (w.ActiveDocument is TextDocument text && FileTypes.HasPreview(text.Kind))
                foreach (var mode in Enum.GetValues<ViewMode>())
                {
                    text.ViewMode = mode;
                    await Settle(w, 2500);
                    modes += " " + mode;
                }
            if (w.ActiveView is OfficeDocumentView { Content: { } c })
            {
                await c.ShowPrintAsync(Path.GetFileName(f), f);
                await Settle(w, 1500);
                var pdf = Path.Combine(AppEnv.LocalDir, Path.GetFileName(f) + ".pdf");
                if (OfficeProbe.PrintPanel(c) is { } panel) await panel.SavePdfAsync(pdf);
                OfficeProbe.EndPrint(c);
                modes += $" print, PDF {(File.Exists(pdf) ? new FileInfo(pdf).Length : -1)} bytes";
            }
            Line($"opened {Path.GetFileName(f)}: {w.ActiveDocument?.GetType().Name} {w.ActiveView?.GetType().Name} {(w.ActiveDocument as OfficeDocument)?.State}{modes}");
        }
        ThroughWindows();
        foreach (var missing in App.MissingAssemblies.Distinct()) Line("PERF FAIL: assembly not found: " + missing);
        Line("browser part: " + (Process.GetCurrentProcess().Modules.Cast<ProcessModule>().Any(static m => m.ModuleName.Contains("WebView2", StringComparison.OrdinalIgnoreCase)) ? "used" : "not used"));
    }

    /// <summary>
    /// F5 in every presentation, four slides on, the windows closed, a few times over: how soon the first slide is on the screen, what the show
    /// takes, and what is given back a little later. At last a collection by force: what is still there then is really held.
    /// </summary>
    private static async Task RunShow(MainWindow w, string[] files)
    {
        var rounds = int.TryParse(Environment.GetEnvironmentVariable("BETTERNOTEPAD_PERF_ROUNDS"), out var n) ? n : 3;
        Record("start (visible)");
        foreach (var f in files)
        {
            if (await OpenTimed(w, f) is not { State: OfficeState.Ready } || w.ActiveView is not OfficeDocumentView { Content: { } content } view) continue;
            await Wait(12000);
            Record("open +12 s");
            Line(CommitBreakdown());
            // what any second window costs for good (Direct3D and its driver): no show can be cheaper
            var empty = new System.Windows.Window { Width = 1280, Height = 720, Left = 0, Top = 0, WindowStyle = System.Windows.WindowStyle.None, ShowInTaskbar = false, ShowActivated = false, Background = System.Windows.Media.Brushes.Black };
            if (Modules.Slides.Monitors.OnHiddenDesktop) empty.Show();
            await Settle(w, 1500);
            Record("an empty window");
            empty.Close();
            await Settle(w, 1500);
            Record("the empty window is gone");
            for (var round = 1; round <= rounds; round++)
            {
                var sw = Stopwatch.StartNew();
                view.Run(OfficeCommandIds.ShowFromStart);
                for (var i = 0; i < 500 && !content.IsPresenting; i++) await Wait(10);
                CompleteRender(w.Dispatcher);
                Line($"show {round} of {Path.GetFileName(f)}: {(content.IsPresenting ? $"first slide {sw.Elapsed.TotalMilliseconds:0} ms" : "DID NOT START")}");
                await Settle(w, 1500);
                Record("show runs");
                for (var i = 0; i < 4; i++)
                {
                    SlidesProbe.NextInShow(content);
                    await Settle(w, 700);
                }
                Record("four slides on");
                foreach (var window in System.Windows.Application.Current.Windows.OfType<System.Windows.Window>().Where(x => x is not MainWindow).ToList()) window.Close();
                await Settle(w, 1500);
                Record($"show over (still presenting: {content.IsPresenting})");
                await Wait(12000);
                Record("show over +12 s");
            }
            await CollectNow(w);
            Record("after a collection by force");
            Line(CommitBreakdown());
            BetterNotepad.UI.Native.ReleaseFreeHeapMemory();
            await Settle(w, 300);
            Record("free heap memory given back");
        }
    }

    /// <summary>Nobody touches anything: a presentation in front, with the pane of animations, while its show stands still, with the presenter view. Nothing should happen then.</summary>
    private static async Task RunRest(MainWindow w, string[] files)
    {
        foreach (var f in files)
        {
            if (await OpenTimed(w, f) is not { State: OfficeState.Ready } || w.ActiveView is not OfficeDocumentView { Content: { } content } view) continue;
            await At("in front");
            if (content is not SlidesContent) continue;
            OfficeProbe.Execute(content, "slides.anim.pane", null);
            await At("pane of animations");
            foreach (var (command, what) in new[] { (OfficeCommandIds.ShowFromStart, "slide show"), (OfficeCommandIds.PresenterView, "with presenter view") })
            {
                SlidesProbe.PretendScreens(two: command == OfficeCommandIds.PresenterView);
                view.Run(command);
                for (var i = 0; i < 1000 && !content.IsPresenting; i++) await Wait(10);
                await At($"{what} ({System.Windows.Application.Current.Windows.OfType<System.Windows.Window>().Count(x => x is not MainWindow && x.IsVisible)} windows of the show)");
                foreach (var window in System.Windows.Application.Current.Windows.OfType<System.Windows.Window>().Where(x => x is not MainWindow).ToList()) window.Close();
                await Settle(w, 1500);
            }
            await At("the show is over");

            async Task At(string where)
            {
                await Settle(w, 15000); // reading on, thumbnails, spelling
                Line($"{Path.GetFileName(f)}: {where}");
                await Idle(w);
            }
        }
    }

    // ───────────── working copy ─────────────

    /// <summary>One cell or word changed, then the working copy: how long the UI thread stands still, a few times over.</summary>
    private static async Task RunOfficeBackup(MainWindow w, string[] files)
    {
        foreach (var f in files)
        {
            if (await OpenTimed(w, f) is not { Session: { } session } doc) continue;
            for (var i = 0; i < 5; i++)
            {
                var edit = Stopwatch.StartNew();
                OfficeProbe.Append(session, "perf probe edit " + i);
                var typed = edit.Elapsed;
                await Settle(w, 50);
                var pause = new LongestPause(w.Dispatcher);
                var gc = GC.GetTotalPauseDuration();
                var sw = Stopwatch.StartNew();
                var write = doc.WriteBackupAsync();
                var sync = sw.Elapsed;
                await write;
                var all = sw.Elapsed;
                Line($"{doc.Title}: edit {typed.TotalMilliseconds:0.0} ms; working copy {all.TotalMilliseconds:0} ms, UI thread {sync.TotalMilliseconds:0.0} ms at once, longest pause {pause.Stop():0.0} ms, garbage collections {(GC.GetTotalPauseDuration() - gc).TotalMilliseconds:0.0} ms");
                await Settle(w, 200);
            }
            Record(doc.Title + " edited");
            await Wait(10000);
            Record(doc.Title + " edited +10 s");
            session.ReleaseCaches();
            await CollectNow(w);
            Record(doc.Title + " edited, hidden (after GC)");
        }
    }
}
