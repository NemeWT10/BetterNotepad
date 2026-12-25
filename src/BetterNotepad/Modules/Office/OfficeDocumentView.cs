using System.ComponentModel;
using System.Diagnostics;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Animation;
using BetterNotepad.Core;
using BetterNotepad.Core.Commands;
using BetterNotepad.Core.Localization;
using BetterNotepad.Core.Settings;
using BetterNotepad.Documents;
using BetterNotepad.Documents.Views;
using BetterNotepad.Editor;
using BetterNotepad.Modules.Info;
using BetterNotepad.Modules.Pdf;
using BetterNotepad.UI;
using BetterNotepad.UI.Controls;
using BetterNotepad.UI.Windows;

namespace BetterNotepad.Modules.Office;

/// <summary>
/// A Word, Excel or PowerPoint tab on screen: the engine's content (<see cref="IOfficeContent"/>: ribbon and pages, grid or slides) with what the
/// app puts around it — a quiet "loading", the password question and the locked state, the Info card with the reason when the
/// file cannot be shown, the file info panel, the status bar texts, zoom and edit commands. Content is made when the tab is
/// visible for the first time and dropped again when nobody has looked at it for a while.
/// </summary>
public sealed class OfficeDocumentView : Grid, IDocumentView, IZoomableView, ICompactView, IReleasableView, IStatusSlotsView, IEditableView, IContentFocusView, IOfficeHost
{
    /// <summary>A file read faster than this shows no "loading" at all.</summary>
    private const double LoadingDelayMs = 220;

    /// <summary>A hidden tab without unsaved changes and undo steps lets go of its document after this time.</summary>
    private static readonly TimeSpan ReleaseAfter = TimeSpan.FromMinutes(3);

    private readonly OfficeDocument _doc;
    private readonly Grid _host = new();
    private readonly InfoSidePanel _info = new();
    private readonly Debouncer _showLoading;
    private Debouncer? _releaseDrawing;
    private Debouncer? _releaseAll;
    private IOfficeContent? _content;
    private IOfficeSession? _contentOf;
    private FrameworkElement? _overlay;
    private InfoView? _failed;
    private bool _compact;
    private bool _wantsFocus;
    private bool _passwordDeclined;
    private bool _disposed;

    public OfficeDocumentView(OfficeDocument doc)
    {
        _doc = doc;
        SetResourceReference(BackgroundProperty, "Brush.Editor.Bg");
        Focusable = true;
        FocusVisualStyle = null;
        ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        Children.Add(_host);
        SetColumn(_info, 1);
        Children.Add(_info);
        _info.Closed += FocusContent;
        _info.Stripped += OnMetadataCleared;
        _showLoading = new Debouncer(TimeSpan.FromMilliseconds(LoadingDelayMs), ShowLoading);
        doc.Attach(this);
        doc.StateChanged += OnStateChanged;
        doc.FileChanged += OnFileChanged;
        doc.PropertyChanged += OnDocChanged;
        IsVisibleChanged += OnVisibleChanged;
        GotKeyboardFocus += (_, _) => _doc.LeadView = this;
        Loaded += OnLoaded;
        Unloaded += OnUnloaded;
    }

    public Document Document => _doc;

    public FrameworkElement Element => this;

    public CodeEditor? Editor => null;

    /// <summary>The engine's view, null while there is none (loading, locked, failed, let go).</summary>
    internal IOfficeContent? Content => _content;

    internal InfoView? FailureCard => _failed;

    internal InfoSidePanel InfoPanel => _info;

    /// <summary>The password question on screen (tests and snapshots).</summary>
    internal PdfPasswordPrompt? Prompt { get; private set; }

    /// <summary>The locked state with "Enter password" is shown.</summary>
    internal bool ShowsLocked { get; private set; }

    internal bool ShowsLoading { get; private set; }

    /// <summary>Pinned on top in a small window.</summary>
    internal bool IsCompact => _compact;

    // ───────────── state → what is shown ─────────────

    private void OnVisibleChanged(object sender, DependencyPropertyChangedEventArgs e)
    {
        if (!IsVisible || _disposed) return;
        _releaseDrawing?.Cancel();
        _releaseAll?.Cancel();
        // after the layout pass this event comes from
        Dispatcher.BeginInvoke(() =>
        {
            if (IsVisible && !_disposed) Follow();
        }, System.Windows.Threading.DispatcherPriority.Loaded);
    }

    private void OnStateChanged()
    {
        if (!_disposed) Follow();
    }

    /// <summary>Brings what is on screen in line with the document's state.</summary>
    private void Follow()
    {
        if (_doc.State != OfficeState.Loading) _showLoading.Cancel();
        switch (_doc.State)
        {
            case OfficeState.NotLoaded:
                if (IsVisible) _ = _doc.LoadAsync();
                break;
            case OfficeState.Loading:
                if (_content is null && _overlay is null or { Tag: "failed" }) _showLoading.Trigger(); // a reload keeps showing the old content
                break;
            case OfficeState.Ready:
                if (IsVisible) ShowContent();
                else if (!ReferenceEquals(_contentOf, _doc.Session)) DropContent(); // of an older session: made anew when shown
                break;
            case OfficeState.NeedsPassword:
                DropContent();
                if (_passwordDeclined || Prompt is not null) ShowLocked();
                else if (IsVisible) _ = AskPasswordAsync();
                break;
            case OfficeState.Failed:
                DropContent();
                ShowFailed();
                break;
        }
        RaiseStatus();
    }

    private void ShowContent()
    {
        if (_doc.Session is not { } session || ReferenceEquals(_contentOf, session)) return;
        var state = _doc.SessionState;
        DropContent(capture: false);
        SetOverlay(null);
        try
        {
            _content = OfficeEngines.For(_doc.Kind).CreateContent(session, Options(), this);
        }
        catch (Exception ex)
        {
            Log.Error($"office: no view for {_doc.Title}", ex);
            ShowMessage(Loc.T("office.fail.other"));
            return;
        }
        _contentOf = session;
        if (state is not null) _content.RestoreState(state);
        _content.StatusChanged += RaiseStatus;
        _content.PresentingChanged += OnPresentingChanged;
        _host.Children.Insert(0, _content.Element);
        if (_wantsFocus || IsKeyboardFocusWithin)
        {
            _wantsFocus = false;
            Dispatcher.BeginInvoke(FocusContent, System.Windows.Threading.DispatcherPriority.Input);
        }
        if (_doc.TellConverted() && !_compact && _doc.Kind == DocumentKind.Slides)
            Toast(Loc.T("office.converted", _doc.Title, OfficeFileTypes.Plain(_doc.Kind).Extension()), ToastKind.Info, 7);
        if (_doc.OffersShow && !_compact)
        {
            _doc.OffersShow = false;
            if (CanRun(OfficeCommandIds.ShowFromStart)) MainWindow.Of(this)?.Toasts.Show(Loc.T("office.show.offer", _doc.Title), ToastKind.Info, Loc.T("office.show.start"), () => Run(OfficeCommandIds.ShowFromStart), seconds: 10);
        }
        if (_doc.HeldBy is { } program && !_compact && _doc.TellHeld()) Toast(Loc.T("office.heldBy", _doc.Title, program), ToastKind.Info, 6);
        RaiseStatus();
        CommandManager.InvalidateRequerySuggested();
    }

    /// <summary>The engine's view goes; its state is kept in the document (<paramref name="capture"/>).</summary>
    internal void DropContent(bool capture = true)
    {
        if (_content is not { } c) return;
        if (capture) KeepState();
        TabGroupView.ForgetFocus(c.Element);
        AutomationRelease.LetGo(c.Element);
        _host.Children.Remove(c.Element);
        c.StatusChanged -= RaiseStatus;
        c.PresentingChanged -= OnPresentingChanged;
        c.Dispose();
        _content = null;
        _contentOf = null;
    }

    /// <summary>A slide show of this view runs.</summary>
    internal bool IsPresenting => _content?.IsPresenting == true;

    private void OnPresentingChanged()
    {
        if (!IsPresenting) _doc.AfterShow();
    }

    private OfficeViewOptions Options() => SettingsService.I.Get<OfficeSettings>().ViewOptions(_doc.IsLocked, _compact);

    private void ApplyOptions() => _content?.Apply(Options());

    // ───────────── loading, locked, failed ─────────────

    private void SetOverlay(FrameworkElement? e)
    {
        if (_overlay is not null) _host.Children.Remove(_overlay);
        _failed?.Dispose();
        _failed = null;
        ShowsLoading = ShowsLocked = false;
        _overlay = e;
        if (e is not null) _host.Children.Add(e);
    }

    private void ShowLoading()
    {
        if (_disposed || _content is not null || _doc.State != OfficeState.Loading) return;
        SetOverlay(LoadingPanel());
        ShowsLoading = true;
    }

    private static StackPanel LoadingPanel()
    {
        var text = new TextBlock { Text = Loc.T("view.loading"), FontSize = 12.5, HorizontalAlignment = HorizontalAlignment.Center, Margin = new Thickness(0, 0, 0, 12) };
        text.SetResourceReference(TextBlock.ForegroundProperty, "Brush.TextFaint");
        // a thin line with a light running along it
        const double width = 132, light = 44;
        var move = new TranslateTransform(-light, 0);
        var runner = new Border { Width = light, HorizontalAlignment = HorizontalAlignment.Left, CornerRadius = new CornerRadius(1.5), RenderTransform = move };
        runner.SetResourceReference(Border.BackgroundProperty, "Brush.AccentGradientH");
        var track = new Border { Width = width, Height = 3, CornerRadius = new CornerRadius(1.5), ClipToBounds = true, Child = runner };
        track.SetResourceReference(Border.BackgroundProperty, "Brush.SurfaceHover");
        Motion.WhileVisible(track,
            () => move.BeginAnimation(TranslateTransform.XProperty, new DoubleAnimation(-light, width, TimeSpan.FromMilliseconds(1100)) { RepeatBehavior = RepeatBehavior.Forever, EasingFunction = Motion.EaseOut }),
            () => move.BeginAnimation(TranslateTransform.XProperty, null));
        return new StackPanel { VerticalAlignment = VerticalAlignment.Center, HorizontalAlignment = HorizontalAlignment.Center, Children = { text, track } };
    }

    /// <summary>Snapshots: the loading state over a document that is open already.</summary>
    internal void ShowLoadingForTest()
    {
        if (_content is not null) _content.Element.Visibility = Visibility.Hidden;
        SetOverlay(LoadingPanel());
    }

    internal void HideLoadingForTest()
    {
        SetOverlay(null);
        if (_content is not null) _content.Element.Visibility = Visibility.Visible;
    }

    private void ShowMessage(string text)
    {
        var t = new TextBlock { Text = text, FontSize = 13, TextWrapping = TextWrapping.Wrap, MaxWidth = 420, TextAlignment = TextAlignment.Center, HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center };
        t.SetResourceReference(TextBlock.ForegroundProperty, "Brush.TextDim");
        SetOverlay(t);
    }

    /// <summary>The password question was cancelled: lock badge, explanation, "Enter password".</summary>
    private void ShowLocked()
    {
        if (ShowsLocked) return;
        var badge = new Border { Width = 60, Height = 60, CornerRadius = new CornerRadius(20), HorizontalAlignment = HorizontalAlignment.Center };
        badge.SetResourceReference(Border.BackgroundProperty, "Brush.AccentSoft");
        var icon = new Icon { Glyph = Glyphs.Lock, FontSize = 26 };
        icon.SetResourceReference(TextBlock.ForegroundProperty, "Brush.AccentText");
        badge.Child = icon;
        var title = new TextBlock { Text = Loc.T("office.pw.lockedTitle"), FontSize = 17, FontWeight = FontWeights.SemiBold, HorizontalAlignment = HorizontalAlignment.Center, Margin = new Thickness(0, 18, 0, 6) };
        title.SetResourceReference(TextBlock.ForegroundProperty, "Brush.Text");
        title.SetResourceReference(TextBlock.FontFamilyProperty, "Font.Display");
        var text = new TextBlock { Text = Loc.T("office.pw.lockedText"), FontSize = 13, TextWrapping = TextWrapping.Wrap, TextAlignment = TextAlignment.Center, MaxWidth = 380 };
        text.SetResourceReference(TextBlock.ForegroundProperty, "Brush.TextDim");
        var label = new StackPanel { Orientation = Orientation.Horizontal };
        label.Children.Add(new Icon { Glyph = "\uE8D7", FontSize = 13, Margin = new Thickness(0, 1, 8, 0), VerticalAlignment = VerticalAlignment.Center }); // a key
        label.Children.Add(new TextBlock { Text = Loc.T("pdf.locked.unlock") });
        var unlock = new Button { Content = label, HorizontalAlignment = HorizontalAlignment.Center, Margin = new Thickness(0, 20, 0, 0), MinWidth = 150 };
        unlock.SetResourceReference(StyleProperty, "PrimaryButton");
        unlock.Click += (_, _) => _ = AskPasswordAsync();
        var panel = new StackPanel { VerticalAlignment = VerticalAlignment.Center, HorizontalAlignment = HorizontalAlignment.Center, Margin = new Thickness(24), Children = { badge, title, text, unlock } };
        SetOverlay(panel);
        ShowsLocked = true;
        Motion.Appear(panel, rise: 10, fromScale: 0.98, ms: 260);
    }

    /// <summary>The file cannot be shown: the Info tab's card with the reason and what can be done.</summary>
    private void ShowFailed()
    {
        var error = _doc.Error ?? OfficeOpenError.Other;
        // (of a format that belongs to no program: what the name promises)
        string Reason() => error == OfficeOpenError.WrongContent && _doc.Type.IsForeign() ? Loc.T("office.fail.wrongformat", _doc.Type.Extension()) : Loc.T("office.fail." + error.ToString().ToLowerInvariant(), Loc.T("office.kind." + _doc.Kind));
        var copy = error == OfficeOpenError.WorkingCopy;
        if (_doc.FilePath is not { } path)
        {
            ShowMessage(Reason());
            return;
        }
        var card = new InfoView(new FileInfoDocument(path, DocumentKind.Info))
        {
            Reason = Reason,
            // an unreadable working copy: the file itself may be fine. Something in the way (a lock, missing rights) may be gone by now
            Remedy = copy ? (() => Loc.T("office.fail.useFile"), Glyphs.Refresh, () => _ = _doc.ReloadAsync())
                : error is OfficeOpenError.WrongContent && MainWindow.CanOpenAsText(_doc) ? (() => Loc.T("cmd.office.openAsText"), Glyphs.Text, () => MainWindow.Of(this)?.OpenAsText(_doc))
                : error is OfficeOpenError.Unsupported or OfficeOpenError.WrongContent or OfficeOpenError.OldFormat or OfficeOpenError.Protection ? null
                : (() => Loc.T("office.fail.retry"), Glyphs.Refresh, () => _ = _doc.RetryAsync()),
        };
        card.Tag = "failed";
        SetOverlay(card);
        _failed = card;
    }

    // ───────────── password ─────────────

    /// <summary>
    /// The password question (the PDF tab's): a wrong one keeps it open and says so. Cancelled → the locked state. A second
    /// view of the same document waits for the first one's answer.
    /// </summary>
    internal async Task AskPasswordAsync()
    {
        if (_disposed || _doc.State != OfficeState.NeedsPassword || MainWindow.Of(this) is not { } w) return;
        if (_doc.PasswordAsked)
        {
            ShowLocked();
            return;
        }
        _doc.PasswordAsked = true;
        _passwordDeclined = false;
        var prompt = Prompt = new PdfPasswordPrompt();
        string? choice;
        try
        {
            ShowLocked(); // behind the dialog
            choice = await w.DialogLayer.Show(Loc.T("office.pw.title"), Loc.T("office.pw.text", _doc.Title),
                [
                    new DialogButton("cancel", Loc.T("common.cancel"), DialogButtonKind.Ghost, IsCancel: true),
                    new DialogButton("open", Loc.T("pdf.pw.open"), DialogButtonKind.Primary, IsDefault: true),
                ],
                prompt.Element, Glyphs.Lock,
                validate: async _ =>
                {
                    if (prompt.Password.Length == 0)
                    {
                        prompt.ShowError(Loc.T("pdf.pw.empty"));
                        return false;
                    }
                    await _doc.UnlockAsync(prompt.Password);
                    if (_doc.State != OfficeState.NeedsPassword) return true; // open, or it failed for another reason (shown in the tab)
                    prompt.ShowError(Loc.T("pdf.pw.wrong"));
                    return false;
                },
                focus: prompt.FocusTarget);
        }
        finally
        {
            Prompt = null;
            _doc.PasswordAsked = false;
        }
        if (_disposed || _doc.State != OfficeState.NeedsPassword) return;
        _passwordDeclined = choice != "open";
        ShowLocked();
    }

    // ───────────── file info ─────────────

    public void ToggleInfo()
    {
        if (_info.IsOpen) _info.Close();
        else if (!_compact && _doc.FilePath is { } path) _info.Open(path, readOnly: _doc.IsLocked || _doc.IsDirty);
    }

    private void OnFileChanged()
    {
        RaiseStatus();
        if (_info.IsOpen && _doc.FilePath is { } path) _info.Open(path, readOnly: _doc.IsLocked || _doc.IsDirty);
    }

    /// <summary>"Clear metadata" rewrote the file (only offered while nothing is unsaved): read it again, or a save would bring the metadata back.</summary>
    private void OnMetadataCleared()
    {
        if (!_doc.HasOwnChanges) _ = _doc.ReloadAsync();
        else _doc.RefreshDiskStamp();
    }

    // ───────────── events ─────────────

    private void OnDocChanged(object? sender, PropertyChangedEventArgs e)
    {
        switch (e.PropertyName)
        {
            case nameof(Documents.Document.IsLocked):
                ApplyOptions();
                OnFileChanged();
                break;
            case nameof(Documents.Document.FilePath):
                OnFileChanged();
                break;
        }
    }

    private void OnLoaded(object sender, RoutedEventArgs e)
    {
        Loc.LanguageChanged -= OnLanguageChanged;
        Loc.LanguageChanged += OnLanguageChanged;
        SettingsService.I.Changed -= OnSettingsChanged;
        SettingsService.I.Changed += OnSettingsChanged;
    }

    private void OnUnloaded(object sender, RoutedEventArgs e)
    {
        Loc.LanguageChanged -= OnLanguageChanged;
        SettingsService.I.Changed -= OnSettingsChanged;
    }

    private void OnLanguageChanged()
    {
        _info.ApplyTexts();
        if (_content is not null)
        {
            // all texts of the ribbon and the view are in the other language: a new content over the same open document
            CommitEdit(saving: false);
            DropContent();
            Follow();
        }
        if (ShowsLocked)
        {
            ShowsLocked = false;
            ShowLocked();
        }
        RaiseStatus();
    }

    private void OnSettingsChanged(SettingsSection section, string? property)
    {
        if (section is OfficeSettings || section is Slides.SlidesSettings && _doc.Kind == DocumentKind.Slides) ApplyOptions();
    }

    // ───────────── commands ─────────────

    /// <summary>Whether an Office command (<see cref="OfficeCommandIds"/>) can run now.</summary>
    public bool CanRun(string command) => _content?.CanRun(command) == true;

    public void Run(string command)
    {
        if (CanRun(command)) _content!.Run(command);
    }

    public bool CanEdit(EditAction action) => CanRun(IdOf(action));

    public void Edit(EditAction action) => Run(IdOf(action));

    private static string IdOf(EditAction a) => a switch
    {
        EditAction.Undo => OfficeCommandIds.Undo, EditAction.Redo => OfficeCommandIds.Redo, EditAction.Cut => OfficeCommandIds.Cut, EditAction.Copy => OfficeCommandIds.Copy,
        EditAction.Paste => OfficeCommandIds.Paste, EditAction.SelectAll => OfficeCommandIds.SelectAll, EditAction.Find => OfficeCommandIds.Find, EditAction.Replace => OfficeCommandIds.Replace,
        EditAction.FindNext => OfficeCommandIds.FindNext, EditAction.FindPrevious => OfficeCommandIds.FindPrevious, _ => OfficeCommandIds.GoTo,
    };

    public bool ContentHasFocus => _content?.Element.IsKeyboardFocusWithin == true;

    // ───────────── what the engine's view asks for ─────────────

    /// <summary>Test instances: the address a link would have opened.</summary>
    internal static string? LastLink { get; private set; }

    /// <summary>Test instances never touch the user's clipboard: what was copied stays here.</summary>
    internal static IDataObject? TestClipboard { get; set; }

    void IOfficeHost.RunCommand(string id) => MainWindow.Of(this)?.RunCommand(id);

    string IOfficeHost.GestureText(string id) => Keymap.GestureText(id);

    bool IOfficeHost.IsFreed(Key key, ModifierKeys modifiers) => OfficeCommands.IsFreed(_doc.Kind, new KeyChord(modifiers, key));

    bool IOfficeHost.IsInFront => MainWindow.Of(this) is { } w && ReferenceEquals(w.ActiveView, this) && !w.DialogLayer.IsOpen;

    /// <summary>Test instances: the picture files the user would choose.</summary>
    internal static Func<IReadOnlyList<string>>? PickPicturesForTest { get; set; }

    IReadOnlyList<string> IOfficeHost.PickPictures()
    {
        if (AppEnv.TestMode) return PickPicturesForTest?.Invoke() ?? [];
        var files = SettingsService.I.Get<FilesSettings>();
        var dlg = new Microsoft.Win32.OpenFileDialog
        {
            Multiselect = true, Title = Loc.T("office.pickPictures"), InitialDirectory = files.LastPictureFolder ?? Environment.GetFolderPath(Environment.SpecialFolder.MyPictures),
            Filter = $"{Loc.T("dialog.filterImages")}|{string.Join(";", FileTypes.ImageExt.Append(".svg").Append(".emf").Append(".wmf").Select(e => "*" + e))}|{Loc.T("dialog.filterAll")}|*.*",
        };
        if (dlg.ShowDialog(MainWindow.Of(this)) != true) return [];
        files.LastPictureFolder = System.IO.Path.GetDirectoryName(dlg.FileNames[0]);
        return dlg.FileNames;
    }

    /// <summary>Test instances: the films and sounds the user would choose.</summary>
    internal static Func<bool, IReadOnlyList<string>>? PickMediaForTest { get; set; }

    IReadOnlyList<string> IOfficeHost.PickMedia(bool video)
    {
        if (AppEnv.TestMode) return PickMediaForTest?.Invoke(video) ?? [];
        string[] extensions = video ? [".mp4", ".m4v", ".mov", ".wmv", ".avi", ".mpg", ".mpeg"] : [".mp3", ".m4a", ".wav", ".wma", ".aac", ".aiff", ".mid"];
        var dlg = new Microsoft.Win32.OpenFileDialog
        {
            Title = Loc.T(video ? "office.pickVideo" : "office.pickAudio"), InitialDirectory = Environment.GetFolderPath(video ? Environment.SpecialFolder.MyVideos : Environment.SpecialFolder.MyMusic),
            Filter = $"{Loc.T(video ? "dialog.filterVideo" : "dialog.filterAudio")}|{string.Join(";", extensions.Select(e => "*" + e))}|{Loc.T("dialog.filterAll")}|*.*",
        };
        return dlg.ShowDialog(MainWindow.Of(this)) == true ? dlg.FileNames : [];
    }

    /// <summary>Test instances: the theme or presentation the user would choose.</summary>
    internal static Func<string?>? PickThemeForTest { get; set; }

    string? IOfficeHost.PickTheme()
    {
        if (AppEnv.TestMode) return PickThemeForTest?.Invoke();
        var dlg = new Microsoft.Win32.OpenFileDialog
        {
            Title = Loc.T("office.pickTheme"), InitialDirectory = System.IO.Path.GetDirectoryName(_doc.FilePath) ?? Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
            Filter = $"{Loc.T("dialog.filterTheme")}|*.thmx;*.potx;*.potm;*.pptx;*.pptm;*.ppsx;*.ppsm|{Loc.T("dialog.filterAll")}|*.*",
        };
        return dlg.ShowDialog(MainWindow.Of(this)) == true ? dlg.FileName : null;
    }

    void IOfficeHost.SavePicture(string name, byte[] picture)
    {
        var extension = System.IO.Path.GetExtension(name);
        if (MainWindow.Of(this) is not { } w || w.AskSaveFile(name, $"{Loc.T("dialog.filterImages")} (*{extension})|*{extension}", 1, _doc.FilePath) is not { } picked) return;
        try
        {
            FileUtil.WriteAllBytesAtomic(picked.Path, picture);
            w.Toasts.Show(Loc.T("save.done", System.IO.Path.GetFileName(picked.Path)), ToastKind.Success, Loc.T("office.pdf.open"), () => w.OpenFile(picked.Path), seconds: 5);
        }
        catch (Exception ex) when (ex is System.IO.IOException or UnauthorizedAccessException)
        {
            Toast(Loc.T("save.failed", System.IO.Path.GetFileName(picked.Path), ex.Message), ToastKind.Error);
        }
    }

    void IOfficeHost.ExportPictures(bool all) => MainWindow.Fire(OfficeCommands.ExportPictures(this, all));

    /// <summary>Test instances: the folder the user would choose.</summary>
    internal static Func<string?>? PickFolderForTest { get; set; }

    string? IOfficeHost.PickFolder()
    {
        if (AppEnv.TestMode) return PickFolderForTest?.Invoke();
        var dlg = new Microsoft.Win32.OpenFolderDialog { Title = Loc.T("office.pictures.folder"), InitialDirectory = System.IO.Path.GetDirectoryName(_doc.FilePath) ?? Environment.GetFolderPath(Environment.SpecialFolder.MyPictures) };
        return dlg.ShowDialog(MainWindow.Of(this)) == true ? dlg.FolderName : null;
    }

    string IOfficeHost.DocumentName => System.IO.Path.GetFileNameWithoutExtension(_doc.Title);

    void IOfficeHost.Reveal(string path) => MainWindow.Of(this)?.RevealPath(path);

    long? IOfficeHost.FileSize => _doc.FilePath is { } path && new System.IO.FileInfo(path) is { Exists: true } file ? file.Length : null;

    Window? IOfficeHost.Window => MainWindow.Of(this);

    string? IOfficeHost.PickPdfFile() => MainWindow.Of(this)?.AskSaveFile(System.IO.Path.ChangeExtension(_doc.Title, ".pdf"), Loc.T("office.type.pdf") + " (*.pdf)|*.pdf", 1, _doc.FilePath)?.Path;

    void IOfficeHost.PdfSaved(string path)
    {
        if (MainWindow.Of(this) is { } w) w.Toasts.Show(Loc.T("save.done", System.IO.Path.GetFileName(path)), ToastKind.Success, Loc.T("office.pdf.open"), () => w.OpenFile(path), seconds: 5);
    }

    Task<byte[]?> IOfficeHost.EditPictureAsync(byte[] picture) => MainWindow.Of(this) is { } w ? PictureEditor.EditAsync(w, picture) : Task.FromResult<byte[]?>(null);

    async Task<bool> IOfficeHost.AskAsync(string text, string yes)
    {
        if (MainWindow.Of(this) is not { } w) return false;
        return await w.DialogLayer.Show(_doc.Title, text,
        [
            new DialogButton("yes", yes, DialogButtonKind.Primary, IsDefault: true),
            new DialogButton("no", Loc.T("common.cancel"), DialogButtonKind.Ghost, IsCancel: true),
        ], glyph: Glyphs.ForKind(_doc.Kind)) == "yes";
    }

    string IOfficeHost.Author => SettingsService.I.Get<OfficeSettings>().Author;

    Task<bool> IOfficeHost.SignAsync() => SettingsService.I.Get<OfficeSettings>().AuthorKnown || MainWindow.Of(this) is not { } w ? Task.FromResult(true) : SignatureQuestion.AskAsync(w);

    void IOfficeHost.OpenLink(string address)
    {
        if (!Uri.TryCreate(address, UriKind.Absolute, out var uri) || uri.Scheme is not ("http" or "https" or "mailto")) return; // never a program or a file
        LastLink = uri.AbsoluteUri;
        if (AppEnv.TestMode) return;
        try
        {
            Process.Start(new ProcessStartInfo(uri.AbsoluteUri) { UseShellExecute = true });
        }
        catch (Exception ex)
        {
            Toast(ex.Message, ToastKind.Error);
        }
    }

    string? IOfficeHost.Folder => System.IO.Path.GetDirectoryName(_doc.FilePath);

    async Task<bool> IOfficeHost.FollowLinkAsync(string address)
    {
        var (answer, target) = LinkRules.Judge(address, ((IOfficeHost)this).Folder);
        if (answer == LinkAnswer.Web)
        {
            ((IOfficeHost)this).OpenLink(target);
            return true;
        }
        if (answer == LinkAnswer.Refused || MainWindow.Of(this) is not { } w)
        {
            Toast(Loc.T("office.link.refused", address.Length > 80 ? address[..80] + "…" : address), ToastKind.Warning, 5);
            return false;
        }
        // not even looked for before the user agrees
        if (answer == LinkAnswer.Network && !await ((IOfficeHost)this).AskAsync(Loc.T("office.link.network", target), Loc.T("office.link.open"))) return false;
        if (!await Task.Run(() => System.IO.File.Exists(target)))
        {
            Toast(Loc.T("file.notFound", System.IO.Path.GetFileName(target)), ToastKind.Warning);
            return false;
        }
        w.OpenFile(target);
        return true;
    }

    async Task<bool> IOfficeHost.TellAsync(string title, IReadOnlyList<string> remarks, string? yes)
    {
        if (MainWindow.Of(this) is not { } w) return true;
        const int most = 8;
        var text = string.Join("\n", remarks.Take(most)) + (remarks.Count > most ? "\n" + Loc.T("office.more", remarks.Count - most) : "");
        DialogButton[] buttons = yes is null ? [new DialogButton("ok", Loc.T("office.ok"), DialogButtonKind.Primary, IsDefault: true, IsCancel: true)]
            : [new DialogButton("ok", yes, DialogButtonKind.Primary, IsDefault: true), new DialogButton("cancel", Loc.T("common.cancel"), DialogButtonKind.Ghost, IsCancel: true)];
        return await w.DialogLayer.Show(title, text, buttons, glyph: Glyphs.ForKind(_doc.Kind)) == "ok";
    }

    void IOfficeHost.Notify(string text, bool warning) => Toast(text, warning ? ToastKind.Warning : ToastKind.Info);

    void IOfficeHost.Offer(string text, string button, Action action) => MainWindow.Of(this)?.Toasts.Show(text, ToastKind.Info, button, action, seconds: 6);

    void IOfficeHost.SetClipboard(IDataObject data)
    {
        if (AppEnv.TestMode)
        {
            TestClipboard = data;
            return;
        }
        try
        {
            Clipboard.SetDataObject(data, copy: true);
        }
        catch (System.Runtime.InteropServices.ExternalException ex)
        {
            Toast(ex.Message, ToastKind.Error); // held by another program
        }
    }

    IDataObject? IOfficeHost.GetClipboard()
    {
        if (AppEnv.TestMode) return TestClipboard;
        try
        {
            return Clipboard.GetDataObject();
        }
        catch (System.Runtime.InteropServices.ExternalException)
        {
            return null;
        }
    }

    private void Toast(string text, ToastKind kind, double seconds = 3) => MainWindow.Of(this)?.Toasts.Show(text, kind, seconds: seconds);

    // ───────────── status bar ─────────────

    public event Action? StatusChanged;

    private void RaiseStatus() => StatusChanged?.Invoke();

    public string? StatusText => null;

    public IReadOnlyList<StatusSlot> StatusLeft => _content?.Status switch
    {
        WordStatus w => OfficeStatusTexts.Left(w, CanRun(OfficeCommandIds.GoTo) ? () => Run(OfficeCommandIds.GoTo) : null, CanRun(OfficeCommandIds.WordCount) ? () => Run(OfficeCommandIds.WordCount) : null,
            null),
        SheetStatus s => OfficeStatusTexts.Left(s),
        SlidesStatus s => OfficeStatusTexts.Left(s, CanRun(OfficeCommandIds.DeckLanguage) ? () => Run(OfficeCommandIds.DeckLanguage) : null, StopMarkingSmallText),
        _ => [],
    };

    /// <summary>A click on "2 texts too small": the mark goes for good (it is a setting), one more click brings it back.</summary>
    private void StopMarkingSmallText()
    {
        var s = SettingsService.I.Get<Slides.SlidesSettings>();
        s.MarkSmallText = false;
        MainWindow.Of(this)?.Toasts.Show(Loc.T("office.status.smallOff"), ToastKind.Info, Loc.T("office.status.smallOn"), () => s.MarkSmallText = true, seconds: 6);
    }

    public IReadOnlyList<StatusSlot> StatusRight => _content?.Status is SheetStatus s ? OfficeStatusTexts.Right(s) : [];

    public string? StatusZoom => _content is { } c ? Math.Round(c.Zoom * 100).ToString(Loc.I.Culture) + "%" : null;

    public string? StatusZoomTip => Loc.T(_doc.Kind == DocumentKind.Slides ? "office.status.zoomTipFit" : "office.status.zoomTip");

    public void StatusZoomClicked() => ZoomReset();

    // ───────────── IDocumentView and friends ─────────────

    public void OnActivated()
    {
        _releaseDrawing?.Cancel();
        _releaseAll?.Cancel();
        _doc.LeadView = this;
    }

    /// <summary>Out of sight: drawings go after a moment, the whole document after some minutes when it can simply be read again.</summary>
    public void OnDeactivated()
    {
        CaptureState();
        (_releaseDrawing ??= new Debouncer(TimeSpan.FromSeconds(20), () =>
        {
            if (!IsVisible && !IsPresenting) _content?.ReleaseRendering();
        })).Trigger();
        (_releaseAll ??= new Debouncer(ReleaseAfter, () =>
        {
            if (IsVisible) return;
            _doc.TryRelease();
            OfficeModule.GiveBackSoon();
        })).Trigger();
    }

    /// <summary>The window waits in the tray: everything that can be read again goes now.</summary>
    public void ReleaseRendering()
    {
        _releaseDrawing?.Cancel();
        _releaseAll?.Cancel();
        if (IsPresenting) return; // only the app's window is hidden, the audience still looks at the slides
        if (!_doc.TryRelease()) _content?.ReleaseRendering();
    }

    public void EnterCompact()
    {
        if (_compact) return;
        _compact = true;
        _info.Close();
        ApplyOptions();
    }

    public void ZoomStep(int direction) => _content?.ZoomStep(direction);

    public void ZoomReset()
    {
        // 100 % means nothing for a slide: it is as large as the window lets it be
        if (CanRun(OfficeCommandIds.FitWindow)) Run(OfficeCommandIds.FitWindow);
        else if (_content is not null) _content.Zoom = 1;
    }

    /// <summary>The tab is left, saved, closed or the app quits: what is being typed is taken over first.</summary>
    public void CaptureState()
    {
        CommitEdit(saving: false);
        KeepState();
    }

    internal bool CommitEdit(bool saving) => _content?.CommitEdit(saving) ?? true;

    internal bool HasContent => _content is not null;

    internal Task BeforeWriteAsync() => _content?.BeforeWriteAsync() ?? Task.CompletedTask;

    /// <summary>View state → document. With the same document shown twice, the view used last speaks for it.</summary>
    internal void KeepState()
    {
        if (_content?.CaptureState() is { } s && (_doc.LeadView is null || ReferenceEquals(_doc.LeadView, this))) _doc.SessionState = s;
    }

    public void FocusContent()
    {
        if (_content is { } c)
        {
            c.FocusContent();
            return;
        }
        _wantsFocus = true;
        Keyboard.Focus(this);
    }

    public void Dispose()
    {
        if (_disposed) return;
        DropContent();
        _disposed = true;
        _showLoading.Cancel();
        _releaseDrawing?.Cancel();
        _releaseAll?.Cancel();
        SetOverlay(null);
        _info.Close();
        if (ReferenceEquals(_doc.LeadView, this)) _doc.LeadView = null;
        _doc.Detach(this);
        _doc.StateChanged -= OnStateChanged;
        _doc.FileChanged -= OnFileChanged;
        _doc.PropertyChanged -= OnDocChanged;
        Loc.LanguageChanged -= OnLanguageChanged;
        SettingsService.I.Changed -= OnSettingsChanged;
    }
}
