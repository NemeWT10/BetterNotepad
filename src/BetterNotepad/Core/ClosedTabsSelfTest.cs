#if DEBUG
using System.Diagnostics;
using System.IO;
using System.Runtime.CompilerServices;
using System.Windows.Automation;
using System.Windows.Interop;
using BetterNotepad.Documents;
using BetterNotepad.UI.Windows;
using TextDocument = BetterNotepad.Documents.TextDocument;

namespace BetterNotepad.Core;

/// <summary>
/// A closed file does not stay in memory, also when a program like a screen reader has walked through the window and keeps everything it was given.
/// The client here is a real one: it asks through Windows, from another thread, as those programs do.
/// </summary>
internal static class ClosedTabsSelfTest
{
    public static async Task Run(MainWindow w, List<string> failures)
    {
        var folder = Path.Combine(AppEnv.LocalDir, "selftest-closed");
        Directory.CreateDirectory(folder);
        foreach (var (name, text) in new[] { ("secret.txt", "a secret\nof two lines\n"), ("secret.md", "# A secret\n\n- one\n- two\n"), ("secret.csv", "name;amount\nsecret;12\n"), ("secret.json", "{\n  \"secret\": [1, 2]\n}\n") })
        {
            var path = Path.Combine(folder, name);
            File.WriteAllText(path, text);
            await One(w, failures, name, () => w.OpenFile(path));
        }
        foreach (var command in new[] { "office.newWord", "office.newSheet", "office.newSlides" }) await One(w, failures, command, () => w.RunCommand(command));

        // even a closed document that somebody holds has no text any more, and can never put its emptiness in the place of the file
        var kept = Path.Combine(folder, "kept.txt");
        File.WriteAllText(kept, "still in the file");
        var (doc, buffer) = await OpenAndClose(w, kept);
        var left = await SelfTestRoots.Left([("text", buffer)]);
        if (left.Length > 0) failures.Add("closed tabs: the text of a closed document is still there: " + left);
        var refused = false;
        try
        {
            doc.SaveTo(kept);
        }
        catch (InvalidOperationException)
        {
            refused = true;
        }
        if (!refused || doc.NeedsBackup || File.ReadAllText(kept) != "still in the file") failures.Add($"closed tabs: a closed document was saved (refused {refused}, backup {doc.NeedsBackup})");
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static async Task<(TextDocument, WeakReference)> OpenAndClose(MainWindow w, string path)
    {
        w.OpenFile(path);
        await Task.Delay(300);
        var doc = (TextDocument)w.ActiveView!.Document;
        await doc.LoadAsync();
        var text = new WeakReference(doc.Buffer);
        if (Workspace.I.Locate(doc) is { } where) where.Group.Remove(doc);
        DocumentManager.I.Close(doc);
        return (doc, text);
    }

    private static async Task One(MainWindow w, List<string> failures, string name, Action open)
    {
        var (parts, kept) = await ReadAndClose(w, open);
        var left = await SelfTestRoots.Left(parts);
        Log.Info($"closed tabs: {name}: a client keeps {kept.Count} elements; still there: [{left}]");
        if (kept.Count < 20) failures.Add($"closed tabs: {name}: the client saw only {kept.Count} elements");
        if (left.Length > 0) failures.Add($"closed tabs: {name}: closed, but still there: {left}");
        GC.KeepAlive(kept);
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static async Task<(List<(string, WeakReference)> Parts, List<AutomationElement> Kept)> ReadAndClose(MainWindow w, Action open)
    {
        open();
        await Task.Delay(700);
        var doc = w.ActiveView!.Document;
        var window = new WindowInteropHelper(w).Handle;
        var kept = await Task.Run(() => Walk(window));
        var parts = new List<(string, WeakReference)> { ("document", new(doc)), ("view", new(w.ActiveView)) };
        if (doc is TextDocument { HasBuffer: true } t) parts.Add(("text", new(t.Buffer)));
        if (Workspace.I.Locate(doc) is { } where) where.Group.Remove(doc);
        DocumentManager.I.Close(doc);
        await Task.Delay(400);
        return (parts, kept);
    }

    private static List<AutomationElement> Walk(nint window)
    {
        var all = new List<AutomationElement>();
        var clock = Stopwatch.StartNew();
        void Into(AutomationElement at)
        {
            all.Add(at);
            if (all.Count > 1500 || clock.ElapsedMilliseconds > 15000) return;
            try
            {
                for (var c = TreeWalker.RawViewWalker.GetFirstChild(at); c is not null; c = TreeWalker.RawViewWalker.GetNextSibling(c)) Into(c);
            }
            catch (ElementNotAvailableException)
            {
                // it went while it was asked
            }
        }
        Into(AutomationElement.FromHandle(window));
        return all;
    }
}
#endif
