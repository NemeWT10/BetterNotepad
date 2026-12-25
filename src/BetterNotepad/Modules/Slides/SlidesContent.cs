using System.Windows;
using BetterNotepad.Core;
using BetterNotepad.Core.Localization;
using BetterNotepad.Core.Settings;
using BetterNotepad.Documents;
using BetterNotepad.Modules.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Wpf.Printing;
using BetterNotepad.Slides.Wpf.Show;
using BetterNotepad.Slides.Wpf.View;

namespace BetterNotepad.Modules.Slides;

/// <summary>A PowerPoint tab: the ribbon and the slides.</summary>
internal sealed class SlidesContent : RibbonedContent
{
    /// <summary>The app's commands in the words of the ribbon.</summary>
    private static readonly RibbonKindInfo Kind = new(DocumentKind.Slides, () => SlidesRibbon.Definition, new Dictionary<string, (string Id, object? Value)>(StringComparer.Ordinal)
    {
        [OfficeCommandIds.Undo] = ("slides.undo", null), [OfficeCommandIds.Redo] = ("slides.redo", null), [OfficeCommandIds.Cut] = ("slides.cut", null), [OfficeCommandIds.Copy] = ("slides.copy", null),
        [OfficeCommandIds.Paste] = ("slides.paste", null), [OfficeCommandIds.PasteText] = ("slides.paste.text", null), [OfficeCommandIds.SelectAll] = ("slides.select.all", null),
        [OfficeCommandIds.Find] = ("slides.find", null), [OfficeCommandIds.Replace] = ("slides.replace", null), [OfficeCommandIds.FindNext] = ("slides.find.next", null), [OfficeCommandIds.FindPrevious] = ("slides.find.previous", null),
        [OfficeCommandIds.GoTo] = ("slides.goto", null),
        [OfficeCommandIds.Bold] = ("slides.bold", null), [OfficeCommandIds.Italic] = ("slides.italic", null), [OfficeCommandIds.Underline] = ("slides.underline", null), [OfficeCommandIds.Strikethrough] = ("slides.strike", null),
        [OfficeCommandIds.FontGrow] = ("slides.font.grow", null), [OfficeCommandIds.FontShrink] = ("slides.font.shrink", null), [OfficeCommandIds.CopyFormat] = ("slides.painter", null), [OfficeCommandIds.ClearFormat] = ("slides.format.clear", null),
        [OfficeCommandIds.ChangeCase] = ("slides.case.next", null), [OfficeCommandIds.Superscript] = ("slides.superscript", null), [OfficeCommandIds.Subscript] = ("slides.subscript", null), [OfficeCommandIds.FontDialog] = ("slides.font.dialog", null),
        [OfficeCommandIds.ParagraphDialog] = ("slides.paragraph.dialog", null), [OfficeCommandIds.AlignLeft] = ("slides.align.left", null), [OfficeCommandIds.AlignCenter] = ("slides.align.center", null),
        [OfficeCommandIds.AlignRight] = ("slides.align.right", null), [OfficeCommandIds.Justify] = ("slides.align.justify", null), [OfficeCommandIds.Indent] = ("slides.indent", null), [OfficeCommandIds.Outdent] = ("slides.outdent", null),
        [OfficeCommandIds.Bullets] = ("slides.bullets", null), [OfficeCommandIds.Numbering] = ("slides.numbering", null), [OfficeCommandIds.FitText] = ("slides.fit", null),
        [OfficeCommandIds.Link] = ("slides.link", null), [OfficeCommandIds.Comment] = ("slides.comment.new", null), [OfficeCommandIds.Spelling] = ("slides.spelling", null), [OfficeCommandIds.Picture] = ("slides.picture", null),
        [OfficeCommandIds.NewSlide] = ("slides.new", null), [OfficeCommandIds.Duplicate] = ("slides.duplicate", null), [OfficeCommandIds.DuplicateSlide] = ("slides.slide.duplicate", null), [OfficeCommandIds.DeleteSlide] = ("slides.slide.delete", null),
        [OfficeCommandIds.HideSlide] = ("slides.slide.hide", null), [OfficeCommandIds.ResetSlide] = ("slides.layout.reset", null), [OfficeCommandIds.AddSection] = ("slides.section.add", null),
        [OfficeCommandIds.ShowFromStart] = ("slides.show.start", null), [OfficeCommandIds.ShowFromHere] = ("slides.show.current", null), [OfficeCommandIds.PresenterView] = ("slides.app.presenter", null), [OfficeCommandIds.ShowScreen] = ("slides.app.screen", null),
        [OfficeCommandIds.Group] = ("slides.object.group.make", null), [OfficeCommandIds.Ungroup] = ("slides.object.group.split", null), [OfficeCommandIds.BringForward] = ("slides.object.front", null), [OfficeCommandIds.SendBackward] = ("slides.object.back", null),
        [OfficeCommandIds.BringToFront] = ("slides.object.front.all", null), [OfficeCommandIds.SendToBack] = ("slides.object.back.all", null), [OfficeCommandIds.TextBox] = ("slides.textbox", null), [OfficeCommandIds.Table] = ("slides.table.dialog", null),
        [OfficeCommandIds.Chart] = ("slides.chart.insert", "column"), [OfficeCommandIds.Equation] = ("slides.equation", null), [OfficeCommandIds.Video] = ("slides.video", null), [OfficeCommandIds.Audio] = ("slides.audio", null),
        [OfficeCommandIds.HeaderFooter] = ("slides.headerfooter", null), [OfficeCommandIds.SetUpShow] = ("slides.show.setup", null), [OfficeCommandIds.NumbersAfterTitle] = ("slides.number.skiptitle", null), [OfficeCommandIds.SlideSize] = ("slides.size.dialog", null), [OfficeCommandIds.Background] = ("slides.background.dialog", null),
        [OfficeCommandIds.DeckFonts] = ("slides.fonts", null), [OfficeCommandIds.DeckSize] = ("slides.filesize", null), [OfficeCommandIds.DeckLanguage] = ("slides.language", null), [OfficeCommandIds.AnimationPane] = ("slides.anim.pane", null),
        [OfficeCommandIds.SelectionPane] = ("slides.selection", null), [OfficeCommandIds.Guides] = ("slides.view.guides", null), [OfficeCommandIds.Grid] = ("slides.view.grid", null), [OfficeCommandIds.Ruler] = ("slides.view.ruler", null),
        [OfficeCommandIds.Notes] = ("slides.view.notes", null), [OfficeCommandIds.SlideSorter] = ("slides.view.sorter", null), [OfficeCommandIds.NormalView] = ("slides.view.normal", null), [OfficeCommandIds.MasterView] = ("slides.view.master", null),
        [OfficeCommandIds.EditShapeText] = ("slides.app.text", null), [OfficeCommandIds.SavePictures] = ("slides.app.pictures", null), [OfficeCommandIds.FitWindow] = ("slides.zoom.fit", null),
    });

    private readonly SlidesSession _session;
    private readonly PresentationEditor _editor; // (the session lets go of it before a view hears of a reload)
    private readonly SlidesView _view;
    private readonly ShowHost _windows;
    private SlideShow? _show;

    public SlidesContent(SlidesSession session, OfficeViewOptions options, IOfficeHost host) : base(Kind, options, host)
    {
        _session = session;
        _editor = session.Editor;
        _windows = new ShowHost(host);
        void Start(bool first, bool? presenter) => _ = StartShowAsync(first ? 0 : Math.Max(0, _view!.Status.Slide - 1), presenter);
        _view = new SlidesView(_editor, SlidesServices.For(session, host, Memory, KeysOf, first => Start(first, null)), SlidesServices.Options(options));
        SlidesAppCommands.Connect(_view.Connected, host, _windows, Start, Print, () => _ = CheckMediaAsync(), () => !IsPresenting && !_editor.Presentation.Slides.IsEmpty);
        _view.Connected.Add("slides.app.pictures", () => SlidesPictureForm.Open(_view, session, host, host.DocumentName), () => !Options.Compact && !_editor.Presentation.Slides.IsEmpty);
        // the app would take F2 for renaming the file
        _view.Connected.Add("slides.app.text", () => _view.HandleKey(System.Windows.Input.Key.F2, System.Windows.Input.ModifierKeys.None), () => !Options.ReadOnly);
        _view.StateChanged += OnState;
        _view.StatusChanged += RaiseStatus;
        _view.OptionsChanged += SlidesServices.Keep;
        _view.Failed += ex =>
        {
            Log.Error("slides: drawing", ex);
            host.Notify(Loc.T("office.slides.failed"), warning: true);
        };
        _view.OperationFailed += static ex => Log.Error("slides: operation", ex);
        Build(_view, ThemeHere);
    }

    /// <summary>Colors and fonts of the page in front: a presentation may have several masters.</summary>
    private Theme ThemeHere => _editor.Page is { } page ? _editor.Resolver(page).Theme : Theme.Default;

    private void OnState()
    {
        if (Ribbon is { } ribbon && ThemeHere is var theme && !ReferenceEquals(ribbon.Theme, theme)) ribbon.Theme = theme;
        var contexts = _view.ContextNames;
        // whoever goes to the masters wants what can be done there
        var masters = contexts.Contains("master");
        RefreshRibbon(contexts, masters && !_masters ? "master" : null);
        _masters = masters;
    }

    private bool _masters;

    internal SlidesView View => _view;

    internal SlideShow? Show => _show;

    internal ShowHost Windows => _windows;

    /// <summary>Buttons nothing answers to.</summary>
    internal IReadOnlyList<string> Dead => _view.Connected.Missing(SlidesRibbon.Definition);

    protected override IRibbonCommands Commands => _view.Commands;

    // ───────────── slide show ─────────────

    private bool _starting, _disposed;

    public override bool IsPresenting => _show is not null;

    public override event Action? PresentingChanged;

    /// <summary>The show keeps the version of the presentation it was started with.</summary>
    private async Task StartShowAsync(int from, bool? presenter)
    {
        if (_show is not null || _starting) return;
        _starting = true;
        try
        {
            // said before the audience sees it; a presentation that takes long to look through is not waited for
            var check = SlideShows.CheckAsync(_session, Host, here: true);
            if (await Task.WhenAny(check, Task.Delay(700)) == check && check is { IsCompletedSuccessfully: true, Result: { Count: > 0 } problems }
                && !await Host.TellAsync(Loc.T("office.show.media"), problems, Loc.T("office.show.anyway"))) return;
        }
        finally
        {
            _starting = false;
        }
        if (_disposed) return;
        var show = _show = new SlideShow(_windows, _editor.Presentation, _session.Renderer, from, SlideShows.Options(_session, Host, Follow));
        SlideShows.Began(show);
        show.Ended += Over;
        PresentingChanged?.Invoke();
        try
        {
            if (!await show.StartAsync(presenter)) Over();
        }
        catch (Exception ex)
        {
            Log.Error("slides: show", ex);
            show.End();
            Over();
            Host.Notify(Loc.T("office.show.failed"), warning: true);
        }

        void Over()
        {
            if (_show != show) return;
            _show = null;
            SlideShows.Ended(show);
            PresentingChanged?.Invoke();
            if (_disposed) return;
            _view.GoToSlide(show.Index);
            Ribbon?.Refresh();
            // back where the show was started, unless the app waits in the tray or its window is put away
            if (!AppEnv.TestMode && Host.Window is { IsVisible: true, WindowState: not System.Windows.WindowState.Minimized } w) w.Activate();
            FocusContent();
        }
    }

    /// <summary>A link clicked during the show.</summary>
    private async void Follow(string address)
    {
        var answer = LinkRules.Judge(address, Host.Folder).Answer;
        // a question or a document appears in the app's window, a web page in the browser: the show is not to hide them
        if (answer != LinkAnswer.Refused) _windows.StepAside();
        if (answer is LinkAnswer.Tab or LinkAnswer.Network) (Host.Window as BetterNotepad.UI.Windows.MainWindow)?.BringToFront();
        await Host.FollowLinkAsync(address);
    }

    private async Task CheckMediaAsync()
    {
        try
        {
            var problems = await SlideShows.CheckAsync(_session, Host, here: false);
            if (_disposed) return;
            if (problems.Count == 0) Host.Notify(Loc.T("office.show.mediaFine"));
            else await Host.TellAsync(Loc.T("office.show.mediaCheck"), problems);
        }
        catch (OperationCanceledException)
        {
            // the tab was closed
        }
    }

    // ───────────── what the app asks for ─────────────

    protected override void OnApply() => _view.Options = SlidesServices.Options(Options);

    public override void FocusContent() => _view.FocusDocument();

    public override string? CaptureState() => _view.CaptureState();

    public override void RestoreState(string state) => _view.RestoreState(state);

    public override double Zoom { get => _view.Zoom; set => _view.Zoom = value; }

    public override void ZoomStep(int direction) => _view.ZoomStep(direction);

    public override OfficeStatus? Status => _view.Status is { } s ? new SlidesStatus(s.Slide, s.Slides, _view.FrontSlide is { Hidden: true }, s.Selected, s.Language, s.SmallTexts) : null;

    protected override (IDisposable Session, PrintPanel Panel, FrameworkElement? Cover) BeginPrint(PrintLabels labels, string title, string? path)
    {
        LibraryTexts.Add(SlidesPrintTexts.All);
        var presentation = _editor.Presentation;
        var start = new SlidesPrintStart(Math.Max(0, _view.Status.Slide - 1), [.. _editor.Selection.Slides.Select(presentation.IndexOf).Where(static i => i >= 0).Order()], title, path) { Options = _session.PrintOptions };
        var session = new PrintSession(new SlidesPrintSession(presentation, _editor.Package, _session.Layouter, Printers, labels, start, SlidesServices.SceneLabels()), _session);
        return (session, session.Of.Panel, session.Of.Pages);
    }

    /// <summary>The options stay for the next print of this presentation; its file is not changed by printing.</summary>
    private sealed class PrintSession(SlidesPrintSession of, SlidesSession presentation) : IDisposable
    {
        public SlidesPrintSession Of => of;

        public void Dispose()
        {
            presentation.PrintOptions = of.Model.Options;
            of.Dispose();
        }
    }

    /// <summary>"slides", "notes", "outline", "handout6": what the ribbon's print menu asks for.</summary>
    private void Print(string what)
    {
        var o = _session.PrintOptions ?? SlidesPrintOptions.Of(_editor.Presentation);
        _session.PrintOptions = what switch
        {
            "notes" => o with { Layout = PrintedLayout.Notes }, "outline" => o with { Layout = PrintedLayout.Outline },
            _ when what.StartsWith("handout", StringComparison.Ordinal) && int.TryParse(what.AsSpan(7), out var n) => o with { Layout = PrintedLayout.Handouts, PerPage = n },
            _ => o with { Layout = PrintedLayout.Slides },
        };
        Host.RunCommand("office.print");
    }

    public override void ReleaseRendering() => _view.ReleaseHeavyContent();

    protected override void OnDispose()
    {
        _disposed = true;
        _show?.End();
        _windows.CloseAll();
        _view.Dispose();
    }
}
