using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Threading;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View.Desk;
using BetterNotepad.Slides.Wpf.View.Panels;

namespace BetterNotepad.Slides.Wpf.View;

/// <summary>
/// Shows and edits a presentation: panel of slides, the slide on its desk, notes, panes at the side. The presentation itself lives in
/// the <see cref="PresentationEditor"/>; several views can share one (a split tab). Everything the ribbon and the app's shortcuts do
/// goes through <see cref="Commands"/>.
/// </summary>
public sealed partial class SlidesView : Grid, IDisposable, IStripHost
{
    private readonly SlideSurface _surface = new();
    private readonly System.Windows.Controls.Canvas _overlay = new() { ClipToBounds = true };
    private readonly ScrollBar _vertical = new() { Orientation = Orientation.Vertical }, _horizontal = new() { Orientation = Orientation.Horizontal, Visibility = Visibility.Collapsed };
    private readonly ColumnDefinition _panelColumn = new(), _sideColumn = new() { Width = new GridLength(0) };
    private readonly RowDefinition _notesRow = new();
    private readonly Grid _middle = new();
    private readonly SlidesViewServices _services;
    private readonly ThumbnailStore _thumbnails;
    private readonly RibbonLabels _ribbonLabels;
    private SlidesViewOptions _options;
    private bool _disposed, _released;

    public SlidesView(PresentationEditor editor, SlidesViewServices services, SlidesViewOptions? options = null)
    {
        Editor = editor;
        _services = services;
        _options = options ?? new SlidesViewOptions();
        _thumbnails = new ThumbnailStore(services.Renderer, Dispatcher);
        Skin.Follow(this);
        _ribbonLabels = new RibbonLabels { Text = RibbonText, Keys = services.Labels.Keys, Culture = Labels.Culture };
        _menu = new MenuHost(_surface, Commands, _ribbonLabels, services.Memory);
        Build();
        editor.Changed += OnPresentationChanged;
        editor.SelectionChanged += OnSelectionChanged;
        _surface.PaintOver = PaintOver;
        _surface.PaintTop = PaintTop;
        _surface.Resized += OnResized;
        Loaded += (_, _) => OnShown();
        IsVisibleChanged += (_, _) =>
        {
            if (IsVisible) OnShown();
            else UpdateCaret();
        };
        ApplyParts();
        ShowFront();
        ShowLists();
    }

    public PresentationEditor Editor { get; }

    private Presentation Document => Editor.Presentation;

    internal SlidesViewLabels Labels => _services.Labels;

    SlidesViewLabels IStripHost.Labels => Labels;

    /// <summary>The formatting at the caret or what is selected may be another one: the ribbon asks again. At most once per frame.</summary>
    public event Action? StateChanged;

    /// <summary><see cref="Status"/> is another one.</summary>
    public event Action? StatusChanged;

    /// <summary>A slide cannot be drawn (an error of this program, not of the file).</summary>
    public event Action<Exception>? Failed;

    /// <summary>Options changed by the user inside the view (panes, their sizes, guides…): the app may keep them.</summary>
    public event Action<SlidesViewOptions>? OptionsChanged;

    internal string AccessibleName => Labels["name"];

    internal SlideSurface Surface => _surface;

    /// <summary>The ribbon's own texts, and those only this view has.</summary>
    private string? RibbonText(string key) =>
        (_services.RibbonText ?? (k => RibbonTexts.All.TryGetValue(k, out var t) ? Labels.Polish ? t.Pl : t.En : null))(key)
        ?? (key.StartsWith(RibbonTexts.Prefix, StringComparison.Ordinal) ? Labels.Text(SlidesViewTexts.Prefix + key[RibbonTexts.Prefix.Length..]) : null);

    // ───────────── building ─────────────

    private void Build()
    {
        ColumnDefinitions.Add(_panelColumn);
        ColumnDefinitions.Add(new ColumnDefinition { MinWidth = 120 });
        ColumnDefinitions.Add(_sideColumn);
        SetResourceReference(BackgroundProperty, "Brush.BgAlt");

        _middle.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        _middle.ColumnDefinitions.Add(new ColumnDefinition());
        _middle.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        _middle.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        _middle.RowDefinitions.Add(new RowDefinition { MinHeight = 60 });
        _middle.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        _middle.RowDefinitions.Add(_notesRow);
        InMiddle(_surface, 1, 1);
        InMiddle(_overlay, 1, 1);
        InMiddle(_vertical, 1, 2);
        InMiddle(_horizontal, 2, 1);
        Put(_middle, 1);
        ConnectScrolling();
        ConnectInput();
    }

    private void Put(UIElement el, int column)
    {
        SetColumn(el, column);
        Children.Add(el);
    }

    private void InMiddle(UIElement el, int row, int column)
    {
        SetRow(el, row);
        SetColumn(el, column);
        _middle.Children.Add(el);
    }

    // ───────────── options ─────────────

    public SlidesViewOptions Options
    {
        get => _options;
        set
        {
            if (value == _options) return;
            var old = _options;
            _options = value;
            ApplyParts();
            // prompts of empty placeholders only show where something can be written
            if (old.ReadOnly != value.ReadOnly) _wanted = null;
            ShowFront();
            if (old.Spelling != value.Spelling) StartSpelling();
            UpdateCaret();
            _surface.RedrawOver();
            _surface.RedrawTop();
            RaiseState();
        }
    }

    /// <summary>Changed from inside (a check box of the ribbon, a divider): the app hears of it.</summary>
    private void Change(SlidesViewOptions options)
    {
        if (options == _options) return;
        Options = options;
        OptionsChanged?.Invoke(options);
    }

    private bool CanEdit => !_options.ReadOnly;

    bool IStripHost.CanEdit => CanEdit;

    /// <summary>False (with a hint) when the presentation is locked or the page cannot be read.</summary>
    private bool Writable()
    {
        if (!CanEdit)
        {
            _services.Notify(Labels["readonly"], false);
            return false;
        }
        if (Front?.Problem is null) return true;
        _services.Notify(Labels["page.damaged"], true);
        return false;
    }

    protected override void OnPropertyChanged(DependencyPropertyChangedEventArgs e)
    {
        base.OnPropertyChanged(e);
        // another theme: the inherited skin is a new one
        if (e.Property != Skin.Property || _surface is null) return;
        _surface.Place(_surface.Geometry);
        _surface.RedrawOver();
        _notes?.Refresh();
        UpdateCaret();
    }

    // ───────────── changes ─────────────

    private void OnShown()
    {
        if (!IsVisible || _disposed) return;
        if (_released)
        {
            _released = false;
            _wanted = null;
            ShowFront();
            ShowLists();
        }
        UpdateCaret();
    }

    private void OnPresentationChanged(PresentationChange change)
    {
        if (_disposed || _released) return;
        _tried = null;
        ShowFront();
        ShowLists();
        AfterEdit(change);
        RaiseState();
        RaiseStatus();
    }

    private void OnSelectionChanged()
    {
        if (_disposed || _released) return;
        FollowMedia();
        ShowFront();
        ShowLists();
        UpdateNotes();
        UpdateCaret();
        PlaceParts();
        _surface.RedrawOver();
        _surface.RedrawTop();
        RaiseState();
        RaiseStatus();
    }

    private bool _statePending;

    private void RaiseState()
    {
        if (_statePending) return;
        _statePending = true;
        Dispatcher.BeginInvoke(DispatcherPriority.Input, () =>
        {
            _statePending = false;
            if (_disposed) return;
            UpdateSide();
            PlaceRulers();
            RefreshMiniBar();
            StateChanged?.Invoke();
        });
    }

    /// <summary>Hidden for a while: drops scenes, pictures and thumbnails. Everything comes back when the view is visible again.</summary>
    public void ReleaseHeavyContent()
    {
        if (_released) return;
        CancelDrag();
        StopGlide();
        StopSpelling();
        StopPlaying();
        StopMedia();
        CloseParts();
        _released = true;
        _scene = null;
        _surface.Release();
        _thumbnails.Release();
        _services.Renderer.Release();
    }

    public void Dispose()
    {
        if (_disposed) return;
        CancelDrag();
        StopGlide();
        StopSpelling();
        StopPlaying();
        StopMedia();
        CloseParts();
        _disposed = true;
        Editor.Changed -= OnPresentationChanged;
        Editor.SelectionChanged -= OnSelectionChanged;
        _panel?.Detach();
        _sorter?.Detach();
        _surface.Release();
        _thumbnails.Dispose();
    }

    protected override AutomationPeer OnCreateAutomationPeer() => new SlidesViewPeer(this);
}
