using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;
using Grid = System.Windows.Controls.Grid;
using BetterNotepad.Word.Wpf.View.Input;
using BetterNotepad.Word.Wpf.View.Pages;

namespace BetterNotepad.Word.Wpf.View;

/// <summary>
/// Shows and edits a Word document: pages on a desk, caret, selection, pictures, tables, comments. The document itself lives in the
/// <see cref="DocumentEditor"/>; several views can share one (a split tab). Everything the ribbon and the app's shortcuts do goes
/// through <see cref="Commands"/>.
/// </summary>
public sealed partial class WordView : Grid, IDisposable
{
    private readonly PageSurface _surface = new();
    private readonly Canvas _overlay = new() { ClipToBounds = true };
    private readonly ScrollBar _vertical = new() { Orientation = Orientation.Vertical }, _horizontal = new() { Orientation = Orientation.Horizontal, Visibility = Visibility.Collapsed };
    private readonly LayoutHost _host;
    private readonly WordViewServices _services;
    private WordViewOptions _options;
    private bool _restarting, _disposed, _released;

    public WordView(DocumentEditor editor, WordViewServices? services = null, WordViewOptions? options = null)
    {
        Editor = editor;
        _services = services ?? new WordViewServices();
        _options = options ?? new WordViewOptions();
        _host = new LayoutHost(new LayoutEngine(editor.Package, _services.Drawings ?? new DrawingFactory(), _services.Math ?? new MathFactory()), Dispatcher);
        editor.Labels = new WordLabels { Above = Labels["reference.is.above"], Below = Labels["reference.is.below"], NoContents = Labels["toc.none"] };
        Skin.Follow(this);
        _menu = new MenuHost(_surface, Commands, new RibbonLabels
        {
            // the ribbon's own texts, and those only this view has
            Text = key => (_services.RibbonText ?? (k => RibbonTexts.All.TryGetValue(k, out var t) ? Labels.Polish ? t.Pl : t.En : null))(key) ?? Labels.Text(WordViewTexts.Prefix + key[RibbonTexts.Prefix.Length..]),
            Keys = _services.Labels.Keys, Culture = Labels.Culture,
        }, _services.Memory);
        _menu.Popups.AllClosed += StopTrying;
        Build();
        _surface.GotKeyboardFocus += (_, _) => StopTrying();
        editor.Changed += OnDocumentChanged;
        editor.SelectionChanged += OnSelectionChanged;
        _host.Shown += OnPagesShown;
        _host.Failed += ex => Failed?.Invoke(ex);
        _surface.PaintOver = PaintOver;
        _surface.PaintTop = PaintTop;
        _surface.Moved += OnMoved;
        _surface.Resized += OnResized;
        Loaded += (_, _) => OnShown();
        IsVisibleChanged += (_, _) =>
        {
            if (IsVisible) OnShown();
            else UpdateCaret();
        };
        Restart();
    }

    public DocumentEditor Editor { get; }

    private WordDocument Document => Editor.Document;
    private WordViewLabels Labels => _services.Labels;
    private DocumentLayout? Layout => _host.Current;

    /// <summary>The formatting at the caret or what is selected may be another one: the ribbon asks again. At most once per frame.</summary>
    public event Action? StateChanged;

    /// <summary><see cref="Status"/> is another one.</summary>
    public event Action? StatusChanged;

    /// <summary>The document cannot be laid out (an error of this program, not of the file).</summary>
    public event Action<Exception>? Failed;

    /// <summary>Options changed by the user inside the view (ruler, marks, navigation…): the app may keep them.</summary>
    public event Action<WordViewOptions>? OptionsChanged;

    internal string AccessibleName => Labels["name"];

    private void Build()
    {
        ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        ColumnDefinitions.Add(new ColumnDefinition());
        ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        RowDefinitions.Add(new RowDefinition());
        RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        SetResourceReference(BackgroundProperty, "Brush.Bg");
        Put(_surface, 1, 2);
        Put(_overlay, 1, 2);
        Put(_vertical, 1, 3);
        Put(_horizontal, 2, 2);
        _vertical.Scroll += (_, e) => OnScrollBar(e);
        _horizontal.Scroll += (_, e) =>
        {
            StopGlide();
            _surface.MoveTo(e.NewValue, _surface.OffsetY);
        };
        BuildParts();
        ConnectInput();
    }

    private void Put(UIElement el, int row, int column)
    {
        SetRow(el, row);
        SetColumn(el, column);
        Children.Add(el);
    }

    // ───────────── options ─────────────

    public WordViewOptions Options
    {
        get => _options;
        set
        {
            if (value == _options) return;
            var old = _options;
            _options = value;
            ApplyOptions(old);
            RaiseState();
        }
    }

    /// <summary>Changed from inside (a check box of the ribbon): the app hears of it.</summary>
    private void Change(WordViewOptions options)
    {
        Options = options;
        OptionsChanged?.Invoke(options);
    }

    private bool CanEdit => !_options.ReadOnly;

    private void ApplyOptions(WordViewOptions old)
    {
        ApplyParts();
        if (old.DarkPaper != _options.DarkPaper) UpdatePaper();
        if (old.Comments != _options.Comments || old.Compact != _options.Compact) UpdateComments();
        if (old.Marks != _options.Marks || old.Spelling != _options.Spelling)
        {
            StartSpelling();
            _surface.RedrawOver();
        }
        if (old.ReadOnly != _options.ReadOnly)
        {
            UpdateCaret();
            UpdateObjectParts();
        }
    }

    private void UpdatePaper() => _surface.Paper = PaperLook.Of(Skin.Of(this), _options.DarkPaper, Document.Background?.Resolve(Document.Theme) is { } c ? Color.FromRgb(c.R, c.G, c.B) : null);

    protected override void OnPropertyChanged(DependencyPropertyChangedEventArgs e)
    {
        base.OnPropertyChanged(e);
        // another theme: the inherited skin is a new one
        if (e.Property != Skin.Property || _surface is null) return;
        UpdatePaper();
        _surface.RedrawOver();
        UpdateCaret();
    }

    // ───────────── layout ─────────────

    /// <summary>Lays out from the beginning (opening, coming back from <see cref="ReleaseHeavyContent"/>).</summary>
    private void Restart()
    {
        _released = false;
        _restarting = true;
        UpdatePaper();
        _host.Update(Document, l => l.Pages.Count > 0, wait: false);
    }

    private void OnShown()
    {
        if (!IsVisible || _disposed) return;
        if (_released) Restart();
        UpdateCaret();
    }

    private DocAnchor? _anchor;
    /// <summary>Something was written since the pages were complete.</summary>
    private bool _edited;
    /// <summary>The last complete pages of the document itself, to see what an edit moved to another page.</summary>
    private DocumentLayout? _shownLayout;

    /// <summary>A line on the screen and how far it was from the top, to find it again after pages above changed.</summary>
    private readonly record struct DocAnchor(DocPosition At, double Y);

    private void OnDocumentChanged(DocumentChange change)
    {
        ForgetHover();
        MapParts(change);
        _edited |= change is { Cause: ChangeCause.Edit, Kind: EditKind.Typing or EditKind.Break or EditKind.Delete };
        if (_released) return;
        if (change.Before.Background != change.After.Background) UpdatePaper();
        if (_trying) (_trying, _preview) = (false, _math is null ? null : _preview);
        _anchor = KeepPlace(change);
        ShowDocument(Document);
        RaiseState();
        CountWords();
    }

    /// <summary>Lays out and shows a version: the current one, or one that only exists while something is dragged or previewed.</summary>
    private void ShowDocument(WordDocument d)
    {
        var last = _surface.Visible.Last;
        var caret = Editor.Caret;
        _host.Update(d, l => l.Pages.Count > last && (d != Document || caret.Story.Kind != StoryKind.Body || l.PageOf(caret) >= 0), wait: IsVisible || !IsLoaded);
    }

    private void OnPagesShown(bool complete)
    {
        if (_shownLayout is { } before && Layout is { } now && !_disposed) KeepFreeDrawings(before, now);
        if (complete && Layout is { } done && !_disposed) KeepBoxSizes(done);
        if (Layout is { Complete: true } whole && whole.Document == Document) _shownLayout = whole;
        double? y = null;
        if (_anchor is { } a && Layout is { } l && l.Document == Document)
        {
            BuildStack(null);
            if (l.CaretAt(a.At) is { } at) y = _surface.Stack[at.Page].Top + at.Bounds.Top * _surface.Scale - a.Y;
            if (complete || y is not null) _anchor = null;
        }
        BuildStack(y);
        if (_restarting) RestorePlace(complete);
        UpdateScrollBars();
        UpdateCaret();
        // unfinished pages of a long document come in often: the rest can wait for the last of them
        if (_follow) Follow();
        if (complete)
        {
            _follow = false;
            _restarting = false;
            UpdateComments();
            UpdateNavigation();
            StartSpelling();
            if (_edited)
            {
                _edited = false;
                _busyPage = CaretPage;
            }
            UpdateBlankCards(rebuild: true);
        }
        UpdateObjectParts();
        PlaceMath();
        RaiseStatus();
    }

    private void BuildStack(double? y) =>
        _surface.Set(_host.Pages, _surface.Zoom, CommentRoom, IsSideBySide, y is { } v ? new Point(_surface.OffsetX, v) : null);

    /// <summary>The first line in sight, when the change lies above of it.</summary>
    private DocAnchor? KeepPlace(DocumentChange change)
    {
        if (Layout is not { } l || _surface.ActualHeight <= 0) return null;
        var (first, last) = _surface.Visible;
        for (var i = first; i <= last && i < l.Pages.Count; i++)
            foreach (var line in l.Pages[i].Lines)
            {
                if (line.Paragraph.Repeated || line.Paragraph.Story.Kind != StoryKind.Body) continue;
                var y = _surface.ToSurface(i, new Point(0, line.Top)).Y;
                if (y < 0) continue;
                if (y > _surface.ActualHeight) return null;
                var path = line.Paragraph.Path;
                foreach (var c in change.Stories)
                    if (c.Story.Kind == StoryKind.Body)
                    {
                        if (path.Top < c.Start + c.OldCount) return null;
                        path = path.Shift(c.NewCount - c.OldCount);
                    }
                return new DocAnchor(new DocPosition(StoryId.Body, path, line.Start), y);
            }
        return null;
    }

    /// <summary>All pages are laid out (printing, tests).</summary>
    public Task WhenLaidOut() => _host.WhenComplete();

    /// <summary>The complete layout, null while pages are missing.</summary>
    public DocumentLayout? CompleteLayout => _host.IsComplete ? _host.Current : null;

    /// <summary>Hidden for a while: drops pages, drawings and shaped text. Everything comes back when the view is visible again.</summary>
    public void ReleaseHeavyContent()
    {
        if (_released) return;
        _place ??= CapturePlace();
        _released = true;
        CancelDrag();
        StopGlide();
        StopSpelling();
        CloseMath(true);
        _shownLayout = null;
        _surface.Release();
        _host.Release();
    }

    /// <summary>Pictures in sight are still being decoded.</summary>
    internal bool IsLoadingPictures => _surface.IsLoading;

    private bool _statePending;

    private void RaiseState()
    {
        if (_statePending) return;
        _statePending = true;
        Dispatcher.BeginInvoke(DispatcherPriority.Input, () =>
        {
            _statePending = false;
            if (!_disposed) StateChanged?.Invoke();
        });
    }

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;
        Editor.Changed -= OnDocumentChanged;
        Editor.SelectionChanged -= OnSelectionChanged;
        CancelDrag();
        StopGlide();
        StopSpelling();
        _counting?.Cancel();
        CloseParts();
        _surface.Release();
        _host.Release();
    }

    protected override AutomationPeer OnCreateAutomationPeer() => new WordViewPeer(this);
}
