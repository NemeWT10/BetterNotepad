using System.Windows;
using System.Windows.Threading;
using BetterNotepad.Core;
using BetterNotepad.Documents;
using BetterNotepad.Documents.Views;
using BetterNotepad.UI;

namespace BetterNotepad.Modules.Office;

/// <summary>
/// Word, Excel and PowerPoint tabs. Registering them costs nothing: the Office assemblies are loaded by the first tab that shows such a
/// document (an unopened tab of the last session does not count), and everything held for them goes with the last one.
/// </summary>
public static class OfficeModule
{
    private static readonly DocumentKind[] Kinds = [DocumentKind.Word, DocumentKind.Sheet, DocumentKind.Slides];

    private static Debouncer? _giveBack;

    public static void Register()
    {
        Word.WordModule.Register();
        Sheet.SheetModule.Register();
        Slides.SlidesModule.Register();
        OfficeEngines.RegisterConverter(() => new OfficeConverter());
        foreach (var kind in Kinds) DocumentViewRegistry.RegisterView(kind, d => new OfficeDocumentView((OfficeDocument)d));
        OfficeCommands.Register();

        // after the session is back: working copies no tab belongs to any more (the app went down between a close and its cleanup)
        Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, OfficeBackup.DeleteOrphans);
        // quitting never asks: edits made in the last moment are written before the process ends
        if (Application.Current is { } app) app.Exit += (_, _) =>
        {
            FlushBackups();
            foreach (var kind in Kinds) OfficeEngines.Started(kind)?.Quit();
        };
        DocumentManager.I.Closed += OnClosed;
    }

    internal static void FlushBackups()
    {
        foreach (var d in DocumentManager.I.Documents.OfType<OfficeDocument>().ToList()) d.FlushBackup();
    }

    /// <summary>The last tab of a kind is closed: its engine drops what it caches, and the memory of the documents goes back to Windows.</summary>
    private static void OnClosed(Document doc)
    {
        if (doc is not OfficeDocument closed) return;
        if (DocumentManager.I.Documents.All(d => d.Kind != closed.Kind)) OfficeEngines.Started(closed.Kind)?.ReleaseShared();
        GiveBackSoon();
    }

    /// <summary>A document was closed or let go of: when things are quiet, its memory goes back to Windows. Nothing else would bring that about for a long time.</summary>
    internal static void GiveBackSoon() => (_giveBack ??= new Debouncer(TimeSpan.FromSeconds(3), GiveBack, DispatcherPriority.ApplicationIdle)).Trigger();

    /// <summary>
    /// No Office document is on screen (the last tab closed, everything in the tray): fonts, colors and measures they share go.
    /// Loads nothing: an engine that never started has nothing to give back.
    /// </summary>
    internal static void ReleaseShared()
    {
        var started = Kinds.Select(OfficeEngines.Started).OfType<IOfficeEngine>().ToList();
        if (started.Count == 0) return;
        foreach (var e in started) e.ReleaseShared();
        TrimFonts();
    }

    // (a method of its own: the Office assembly is needed as soon as it is called)
    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
    private static void TrimFonts() => OfficeDrawings.TrimFonts();

    private static Debouncer? _dropBuffers;

    /// <summary>A large file was written: one collection (some 35 ms for a sheet of 100,000 rows) when nothing was written for a while, not between two edits.</summary>
    internal static void DropBuffersSoon() => (_dropBuffers ??= new Debouncer(TimeSpan.FromSeconds(8), static () => GC.Collect(2, GCCollectionMode.Aggressive, blocking: true, compacting: true), DispatcherPriority.ApplicationIdle)).Trigger();

    private static void GiveBack()
    {
        if (!DocumentManager.I.Documents.OfType<OfficeDocument>().Any()) ReleaseShared();
        // twice: pictures, fonts and what else has a finalizer keep hold of their memory until it has run
        GC.Collect(2, GCCollectionMode.Forced, blocking: true, compacting: true);
        GC.WaitForPendingFinalizers();
        System.Runtime.GCSettings.LargeObjectHeapCompactionMode = System.Runtime.GCLargeObjectHeapCompactionMode.CompactOnce;
        GC.Collect(2, GCCollectionMode.Aggressive, blocking: true, compacting: true);
        Native.ReleaseFreeHeapMemory();
    }
}
