#if DEBUG
using System.Diagnostics;
using System.IO;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Windows;
using BetterNotepad.Core;
using BetterNotepad.Documents;
using BetterNotepad.Html;
using BetterNotepad.UI.Windows;
using TextDocument = BetterNotepad.Documents.TextDocument;

namespace BetterNotepad.Modules.Html;

internal static partial class HtmlSelfTest
{
    /// <summary>
    /// A preview that is let go of while its browser starts: tab closed, or hidden and gone to the tray and shown again. Whatever the start had
    /// reached, nothing of it stays (browser process, waiting methods, the closed document) and the next one shows its page.
    /// </summary>
    private static async Task StartChecks(MainWindow w, HtmlFixtures.Site site)
    {
        int[] moments = [0, 5, 20, 40, 70, 110, 160, 230, 320, 450, 700];
        // (more rounds than one: to look for something that happens once in a hundred times)
        var rounds = int.TryParse(Environment.GetEnvironmentVariable("BETTERNOTEPAD_SELFTEST_STARTS"), out var asked) ? asked : 1;
        for (var round = 0; round < rounds; round++)
        {
            var gone = new List<(string Name, WeakReference Ref)>();
            foreach (var after in moments)
            {
                Check(await WaitFor(static () => Browsers() == 0, 15000), $"start let go of after {after} ms: a browser of the round before is left");
                var (_, document, preview) = await ShowAndClose(w, site, after);
                gone.AddRange([($"document after {after} ms", document), ($"preview after {after} ms", preview)]);
            }
            Check(await WaitFor(static () => Browsers() == 0, 15000), $"closed while starting: {Browsers()} browser processes left");
            await Idle(w, 500);
            var waits = SelfTestWatch.Waiting("WebPreview");
            Check(waits.Count == 0, "closed while starting: still waiting: " + string.Join(" | ", waits));
            var left = await SelfTestRoots.Left(gone);
            Check(left.Length == 0, "closed while starting: still there: " + left);

            left = await SelfTestRoots.Left(await CloseWhileAsked(w, site));
            Check(left.Length == 0, "closed while asked: still there: " + left);
            Log.Info($"html selftest: closed while starting, round {round + 1}: browsers {Browsers()}, views {WebViewRuntime.ActiveViews}, running {WebViewRuntime.IsBrowserRunning}, failures so far {_failures.Count}");
        }

        foreach (var after in moments)
        {
            Check(await WaitFor(static () => Browsers() == 0, 15000), $"tray after {after} ms: a browser of the round before is left");
            await TrayAndBack(w, site, after);
        }
        Check(await WaitFor(static () => Browsers() == 0, 15000), "tray while starting: browser processes left");
        var waiting = SelfTestWatch.Waiting("WebPreview");
        Check(waiting.Count == 0, "tray while starting: still waiting: " + string.Join(" | ", waiting));
        Check(WebViewRuntime.ActiveViews == 0 && !WebViewRuntime.IsBrowserRunning, $"starts let go of: views {WebViewRuntime.ActiveViews}, running {WebViewRuntime.IsBrowserRunning}");
        await BesideAnother(w, site, moments);
        await NeverAnswers(w, site);
    }

    /// <summary>
    /// Closed in the moment in which the page exists and was asked for something it has not answered: it never does then, and what waits for the
    /// answer stays with the browser's page object (in the self test, whose watch keeps every method that has not ended). Not the document.
    /// </summary>
    [MethodImpl(MethodImplOptions.NoInlining)]
    private static async Task<List<(string Name, WeakReference Ref)>> CloseWhileAsked(MainWindow w, HtmlFixtures.Site site)
    {
        var (doc, pv) = await OpenHidden(w, site, "asked.html");
        var parts = new List<(string, WeakReference)>();
        WebPreview.WhenAsked = _ =>
        {
            WebPreview.WhenAsked = null;
            parts.AddRange([("document", new(doc)), ("view", new(pv)), ("preview", new(pv.Preview)), ("tab", new(w.ActiveView)), ("control", new(pv.Preview.NativeHost))]);
            Close(w, doc);
        };
        doc.ViewMode = ViewMode.Split;
        w.UpdateLayout();
        Check(await WaitFor(() => parts.Count > 0, 20000), "closed while asked: the page was never asked");
        await Idle(w, 100);
        return parts;
    }

    /// <summary>With another preview the browser stays, so a page that comes too late would stay in it.</summary>
    private static async Task BesideAnother(MainWindow w, HtmlFixtures.Site site, int[] moments)
    {
        var release = HtmlPreviewView.ReleaseAfter;
        HtmlPreviewView.ReleaseAfter = TimeSpan.FromMinutes(5);
        try
        {
            var (doc, pv) = await OpenHidden(w, site, "neighbour.html");
            doc.ViewMode = ViewMode.Split;
            Check(await Loaded(pv.Preview), "neighbour: page not ready");
            async Task<int> Pages() => pv.Preview.Core is { } core
                ? (await core.Environment.GetProcessExtendedInfosAsync()).Sum(static p => p.AssociatedFrameInfos.Count(static f => f.FrameKind == Microsoft.Web.WebView2.Core.CoreWebView2FrameKind.MainFrame)) : -1;
            var (other, otherView) = await OpenHidden(w, site, "second.html");
            other.ViewMode = ViewMode.Split;
            Check(await Loaded(otherView.Preview) && await Pages() == 2, $"two previews, but {await Pages()} pages counted");
            Close(w, other);
            for (var round = 0; round < 3; round++)
                foreach (var after in moments) await ShowAndClose(w, site, after);
            var one = await WaitFor(async () => await Pages() == 1, 8000);
            Log.Info($"html selftest: beside another preview: {await Pages()} pages in the browser, views {WebViewRuntime.ActiveViews}");
            Check(one && WebViewRuntime.ActiveViews == 1, $"closed while starting beside another preview: {await Pages()} pages, {WebViewRuntime.ActiveViews} views");
            Close(w, doc);
        }
        finally
        {
            HtmlPreviewView.ReleaseAfter = release;
        }
        Check(await WaitFor(static () => Browsers() == 0, 15000), "beside another preview: browser processes left");
    }

    /// <summary>A browser that hangs keeps neither the closed document nor the next preview.</summary>
    private static async Task NeverAnswers(MainWindow w, HtmlFixtures.Site site)
    {
        var never = new TaskCompletionSource();
        WebPreview.StartInstead = () => never.Task;
        try
        {
            var gone = await ShowAndClose(w, site, 60);
            await Idle(w, 500);
            var waiting = SelfTestWatch.Waiting("WebPreview");
            var left = await SelfTestRoots.Left([("document", gone.Item2), ("preview", gone.Item3)]);
            Log.Info($"html selftest: browser never answers: waiting [{string.Join(" | ", waiting)}], still there [{left}], views {WebViewRuntime.ActiveViews}");
            Check(waiting.Count == 0 && left.Length == 0, "a browser that never answers keeps: " + left);
            var (doc, pv) = await OpenHidden(w, site, "hang.html");
            doc.ViewMode = ViewMode.Split;
            await Idle(w, 100);
            doc.ViewMode = ViewMode.Edit;
            w.UpdateLayout();
            w.ReleaseForTray();
            WebPreview.StartInstead = null;
            doc.ViewMode = ViewMode.Split;
            Check(await Loaded(pv.Preview), "after a start that hung the page never comes");
            Close(w, doc);
        }
        finally
        {
            WebPreview.StartInstead = null;
            GC.KeepAlive(never);
        }
        Check(await WaitFor(static () => Browsers() == 0, 15000), "a browser that never answered: processes left");
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static async Task<(int, WeakReference, WeakReference)> ShowAndClose(MainWindow w, HtmlFixtures.Site site, int after)
    {
        var (doc, pv) = await OpenHidden(w, site, $"start-{after}.html");
        doc.ViewMode = ViewMode.Split;
        w.UpdateLayout();
        await Task.Delay(after);
        var result = (after, new WeakReference(doc), new WeakReference(pv.Preview));
        Close(w, doc);
        await Idle(w, 100);
        return result;
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static async Task TrayAndBack(MainWindow w, HtmlFixtures.Site site, int after)
    {
        var (doc, pv) = await OpenHidden(w, site, $"tray-{after}.html");
        doc.ViewMode = ViewMode.Split;
        w.UpdateLayout();
        await Task.Delay(after);
        doc.ViewMode = ViewMode.Edit;
        w.UpdateLayout();
        w.ReleaseForTray();
        Check(!pv.Preview.IsBrowserCreated, $"tray after {after} ms: not released");
        // back at once, with the first start perhaps still on its way
        doc.ViewMode = ViewMode.Split;
        var clock = Stopwatch.StartNew();
        var shown = await Loaded(pv.Preview);
        Log.Info($"html selftest: tray after {after} ms and back: {(shown ? $"page after {clock.ElapsedMilliseconds} ms" : "NO PAGE")}, views {WebViewRuntime.ActiveViews}");
        Check(shown, $"tray after {after} ms and back: the page never comes");
        if (shown) Check((await Js(pv, "document.body.textContent")).Contains(Path.GetFileName(doc.FilePath!), StringComparison.Ordinal), $"tray after {after} ms: wrong page");
        Check(WebViewRuntime.ActiveViews == 1, $"tray after {after} ms and back: {WebViewRuntime.ActiveViews} views");
        Close(w, doc);
        await Idle(w, 100);
    }

    private static async Task<(TextDocument Doc, HtmlPreviewView View)> OpenHidden(MainWindow w, HtmlFixtures.Site site, string name)
    {
        var path = Path.Combine(site.Folder, name);
        File.WriteAllText(path, $"<!doctype html><title>x</title><body>{name}</body>");
        w.OpenFile(path);
        var doc = (TextDocument)DocumentManager.I.FindByPath(path)!;
        doc.ViewMode = ViewMode.Edit;
        await doc.LoadAsync();
        await Idle(w, 100);
        return (doc, PreviewOf(w)!);
    }

    /// <summary>Browser processes this program started (others of the same name are not looked at).</summary>
    private static int Browsers()
    {
        var count = 0;
        var all = CreateToolhelp32Snapshot(2 /* TH32CS_SNAPPROCESS */, 0);
        if (all == -1) return 0;
        try
        {
            var e = new ProcessEntry { Size = (uint)Marshal.SizeOf<ProcessEntry>() };
            for (var ok = Process32First(all, ref e); ok; ok = Process32Next(all, ref e))
                if (e.Parent == Environment.ProcessId && e.Name.Equals("msedgewebview2.exe", StringComparison.OrdinalIgnoreCase)) count++;
        }
        finally
        {
            CloseHandle(all);
        }
        return count;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct ProcessEntry
    {
        public uint Size, Usage, Id;
        public nint Heap;
        public uint Module, Threads, Parent;
        public int Priority;
        public uint Flags;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)] public string Name;
    }

#pragma warning disable SYSLIB1054 // a fixed text inside a struct
    [DllImport("kernel32.dll")]
    private static extern nint CreateToolhelp32Snapshot(uint flags, uint process);

    [DllImport("kernel32.dll", EntryPoint = "Process32FirstW", CharSet = CharSet.Unicode)]
    private static extern bool Process32First(nint snapshot, ref ProcessEntry entry);

    [DllImport("kernel32.dll", EntryPoint = "Process32NextW", CharSet = CharSet.Unicode)]
    private static extern bool Process32Next(nint snapshot, ref ProcessEntry entry);

    [DllImport("kernel32.dll")]
    private static extern bool CloseHandle(nint handle);
#pragma warning restore SYSLIB1054
}
#endif
