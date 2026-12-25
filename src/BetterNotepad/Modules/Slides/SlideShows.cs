using System.IO;
using System.Windows.Threading;
using BetterNotepad.Core;
using BetterNotepad.Core.Localization;
using BetterNotepad.Core.Settings;
using BetterNotepad.Modules.Office;
using BetterNotepad.Slides.Wpf.Show;
using BetterNotepad.Slides.Wpf.Show.Media;
using BetterNotepad.UI;

namespace BetterNotepad.Modules.Slides;

/// <summary>What all slide shows of the app have in common: how the presenter view is arranged, the folder films lie in while they play, which shows run.</summary>
internal static class SlideShows
{
    private static readonly List<SlideShow> Running = [];
    private static PresenterMemory? _presenter;

    public static ShowLabels Labels()
    {
        LibraryTexts.Add(ShowTexts.All);
        return new ShowLabels { Text = LibraryTexts.Of, Culture = Loc.I.Culture, Polish = Loc.I.IsPolish };
    }

    public static ShowOptions Options(SlidesSession session, IOfficeHost host, Action<string> openLink) => new()
    {
        Package = session.Editor.Package, Labels = Labels(), MediaFolder = OfficeBackup.ShowDir, Folder = host.Folder, OpenLink = openLink, Presenter = Presenter(),
        Silent = AppEnv.TestMode,
    };

    private static PresenterMemory Presenter()
    {
        if (_presenter is { } known) return known;
        var s = SettingsService.I.Get<SlidesSettings>();
        var m = _presenter = new PresenterMemory { NotesSize = s.PresenterNotesSize, SlideShare = s.PresenterSlideShare, NextShare = s.PresenterNextShare };
        m.Changed += () => (s.PresenterNotesSize, s.PresenterSlideShare, s.PresenterNextShare) = (m.NotesSize, m.SlideShare, m.NextShare);
        return m;
    }

    public static void Began(SlideShow show) => Running.Add(show);

    /// <summary>A show is over: its films go from the disk. The player lets go of a file only after a moment, so this is tried for a while.</summary>
    public static async void Ended(SlideShow show)
    {
        Running.Remove(show);
        (_giveBack ??= new Debouncer(TimeSpan.FromSeconds(3), GiveBack, DispatcherPriority.ApplicationIdle)).Trigger();
        for (var i = 0; i < 20 && Running.Count == 0 && !await Task.Run(OfficeBackup.ClearShowFiles); i++) await Task.Delay(500);
    }

    /// <summary>
    /// Slides in the size of a big screen are tens of megabytes outside of the managed heap, which .NET does not notice: without this they
    /// would stay until something else needs a collection. Twice, because pictures let go only after their finalizers have run.
    /// </summary>
    private static void GiveBack()
    {
        if (Running.Count > 0) return; // the next one is running already and gives back when it ends
        GC.Collect(2, GCCollectionMode.Forced, blocking: true, compacting: false);
        GC.WaitForPendingFinalizers();
        GC.Collect(2, GCCollectionMode.Aggressive, blocking: true, compacting: true);
        Native.ReleaseFreeHeapMemory();
    }

    private static Debouncer? _giveBack;

    /// <summary>The app is quitting: no show stays on the screen and no film on the disk. (What is still held then goes at the next start.)</summary>
    public static void Quit()
    {
        foreach (var s in Running.ToList()) s.End();
        for (var i = 0; i < 15 && !(OfficeBackup.ClearShowFiles() & OfficeBackup.ClearFilmFiles()); i++) Thread.Sleep(100);
    }

    /// <summary>Sentences about films and sounds that will not play; <paramref name="here"/> = only what fails on this very computer.</summary>
    public static async Task<IReadOnlyList<string>> CheckAsync(SlidesSession session, IOfficeHost host, bool here)
    {
        var (presentation, package, folder, closing, labels) = (session.Editor.Presentation, session.Editor.Package, host.Folder, session.Closing, Labels());
        var look = Task.Run(() => MediaCheck.Look(presentation, package, folder, closing));
        session.Keep(look);
        var problems = await look;
        return ShowChecks.Describe(problems.Where(p => !here || p.FailsHere), labels);
    }
}
