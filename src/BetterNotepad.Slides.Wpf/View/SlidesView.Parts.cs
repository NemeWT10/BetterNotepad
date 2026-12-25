using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Wpf.View.Panels;

namespace BetterNotepad.Slides.Wpf.View;

// What stands around the slide: panel, sorter, notes, dividers; and the arrangements of the window.
public sealed partial class SlidesView
{
    private SlideStrip? _panel, _sorter;
    private NotesPane? _notes;
    private Divider? _panelEdge, _notesEdge;
    private SlidesViewMode _mode;
    private string? _slideBeforeMaster;
    private Border? _deckTip;
    private TextBlock? _deckTipText;
    private bool _slidesFirst;

    // ───────────── arrangements ─────────────

    /// <summary>Normal, all slides as a grid, the notes page, or the masters with their layouts.</summary>
    public SlidesViewMode Mode
    {
        get => _mode;
        set
        {
            if (_mode == value) return;
            // the layout of the slide in front is what one mostly wants to change
            var master = value != SlidesViewMode.Master ? null : FrontSlide is { } front && Document.LayoutOf(front) is { } layout ? layout.Part : Document.Masters.FirstOrDefault()?.Part;
            if (value == SlidesViewMode.Master && master is null) return;
            CancelDrag();
            StopPlaying();
            StopMedia();
            CloseFloating();
            EndTool();
            CloseMath(true);
            var was = _mode;
            if (value == SlidesViewMode.Notes && FrontSlide is { Notes: null } bare && CanEdit) Editor.EnsureNotes(bare.Part);
            _mode = value;
            if (master is not null)
            {
                _slideBeforeMaster = FrontSlide?.Part;
                Editor.SelectPage(master);
            }
            else if (was == SlidesViewMode.Master) Editor.SelectPage(_slideBeforeMaster is { } before && Document.IndexOf(before) >= 0 ? before : Document.Slides.FirstOrDefault()?.Part ?? "");
            ApplyParts();
            ShowFront();
            RaiseState();
            RaiseStatus();
            FocusDocument();
        }
    }

    private void ApplyParts()
    {
        var bare = _options.Compact;
        Toggle(ref _panel, _options.Panel && !bare && _mode != SlidesViewMode.Sorter, () => new SlideStrip(this, _thumbnails), p => Put(p, 0), static p => p.Detach());
        Toggle(ref _panelEdge, _panel is not null, () => new Divider(true)
        {
            HorizontalAlignment = HorizontalAlignment.Right, Size = () => _panelColumn.ActualWidth, Resize = w => _panelColumn.Width = new GridLength(Math.Clamp(w, 96, Math.Max(120, ActualWidth * 0.5))),
            Done = () => Change(_options with { PanelWidth = _panelColumn.Width.Value }), Reset = () => _panelColumn.Width = new GridLength(new SlidesViewOptions().PanelWidth),
        }, d => Put(d, 0));
        _panelColumn.Width = new GridLength(_panel is null ? 0 : Math.Clamp(_options.PanelWidth, 96, 900));

        Toggle(ref _sorter, _mode == SlidesViewMode.Sorter, () => new SlideStrip(this, _thumbnails) { PictureWidth = 210 }, s =>
        {
            SetColumnSpan(s, 2);
            Put(s, 0);
        }, static s => s.Detach());
        _middle.Visibility = _sorter is null ? Visibility.Visible : Visibility.Hidden;

        Toggle(ref _notes, _options.Notes && !bare && _mode == SlidesViewMode.Normal, () => new NotesPane(this), n =>
        {
            SetColumnSpan(n, 3);
            InMiddle(n, 3, 0);
        }, static n => n.Stop());
        Toggle(ref _notesEdge, _notes is not null, () => new Divider(false)
        {
            VerticalAlignment = VerticalAlignment.Top, Direction = -1, Size = () => _notesRow.ActualHeight, Resize = h => _notesRow.Height = new GridLength(Math.Clamp(h, 28, Math.Max(40, _middle.ActualHeight - 160))),
            Done = () => Change(_options with { NotesHeight = _notesRow.Height.Value }), Reset = () => _notesRow.Height = new GridLength(new SlidesViewOptions().NotesHeight),
        }, d =>
        {
            SetColumnSpan(d, 3);
            InMiddle(d, 3, 0);
        });
        _notesRow.Height = new GridLength(_notes is null ? 0 : Math.Clamp(_options.NotesHeight, 28, 900));

        ApplyRulers();
        ApplySide();
        UpdateNotes();
        ShowLists();
        PlaceParts();
    }

    private static void Toggle<T>(ref T? part, bool on, Func<T> make, Action<T> put, Action<T>? gone = null) where T : FrameworkElement
    {
        if (on == part is not null) return;
        if (on)
        {
            part = make();
            put(part);
            return;
        }
        gone?.Invoke(part!);
        (part!.Parent as Panel)?.Children.Remove(part);
        part = null;
    }

    private void ShowLists()
    {
        _panel?.Show(Document, Editor.Selection, _mode == SlidesViewMode.Master);
        _sorter?.Show(Document, Editor.Selection);
    }

    private void UpdateNotes() => _notes?.Refresh();

    /// <summary>For the notes: the caret with the end of the line it is on.</summary>
    internal TextPoint CaretPoint(TextPosition at) => PointOf(at, _lineEnd);

    internal ITextFlow LayOut(TextBody text, TextStyles styles, BodyLook look, Size room, string part) =>
        _services.Layouter.Layout(new TextRequest(text, styles, look, room) { Package = Editor.Package, Part = part, SlideNumber = FrontIndex >= 0 ? Document.NumberOf(FrontIndex) : null, Now = _services.Now() });

    // ───────────── what the lists ask for ─────────────

    void IStripHost.SelectPages(IReadOnlyList<string> parts)
    {
        if (_mode == SlidesViewMode.Master) Editor.SelectPage(parts[^1]);
        else Editor.SelectSlides(parts);
    }

    void IStripHost.PlaceBetween(int index) => Editor.Select(Editor.Selection with { InsertAt = index, Shapes = [], Text = null, Cells = null });

    void IStripHost.MovePages(int index, bool copy)
    {
        if (!Writable()) return;
        if (!copy)
        {
            Do(() => Editor.MoveSlides(index));
            return;
        }
        // the copies come behind the last selected slide and then to their place: behind the slide that was in front of it
        var before = index > 0 ? Document.Slides[index - 1].Part : null;
        Do(() => Editor.Group(SlideEditKind.DuplicateSlide, () =>
        {
            Editor.SelectSlides(Editor.DuplicateSlides());
            Editor.MoveSlides(before is null ? 0 : Document.IndexOf(before) + 1);
        }));
    }

    void IStripHost.OpenPage(string part)
    {
        if (_mode == SlidesViewMode.Sorter)
        {
            Editor.SelectPage(part);
            Mode = SlidesViewMode.Normal;
        }
        else FocusDocument();
    }

    void IStripHost.MoveSectionTo(string id, int index)
    {
        if (!Writable()) return;
        // in front of the section in whose first half the place lies
        int at = 0, to = 0;
        while (to < Document.Sections.Length && index > at + Document.Sections[to].Slides.Length / 2) at += Document.Sections[to++].Slides.Length;
        Do(() => Editor.MoveSection(id, to));
    }

    bool IStripHost.PanelKey(Key key, ModifierKeys mods)
    {
        bool ctrl = mods == ModifierKeys.Control, none = mods == ModifierKeys.None, both = mods == (ModifierKeys.Control | ModifierKeys.Shift);
        if (_mode == SlidesViewMode.Master)
        {
            if (!none || key != Key.Delete) return OtherKey(key, mods);
            RunCommand("slides.master.delete");
            return true;
        }
        switch (key)
        {
            case Key.Delete or Key.Back when none: RunCommand("slides.slide.delete"); return true;
            case Key.Enter when none: RunCommand("slides.new"); return true;
            case Key.A when ctrl: Editor.SelectSlides([.. Document.Slides.Select(static s => s.Part)]); return true;
            case Key.Up or Key.Down when ctrl || both: MoveSlides(key == Key.Up, toEnd: both); return true;
            case Key.F2 when none && Document.Sections.Length > 0: RunCommand("slides.section.rename"); return true;
        }
        return OtherKey(key, mods);
    }

    private bool OtherKey(Key key, ModifierKeys mods)
    {
        if (mods.HasFlag(ModifierKeys.Control) && mods.HasFlag(ModifierKeys.Alt) || _services.AppKey?.Invoke(key, mods) == true || ShortcutOf(key, mods) is not { } command) return false;
        RunCommand(command.Id, command.Value);
        return true;
    }

    private void MoveSlides(bool up, bool toEnd)
    {
        var places = Editor.Selection.Slides.Select(Document.IndexOf).Where(static i => i >= 0).Order().ToList();
        if (places.Count == 0 || !Writable()) return;
        var to = toEnd ? up ? 0 : Document.Slides.Length : up ? places[0] - 1 : places[^1] + 2;
        if (to >= 0 && to <= Document.Slides.Length) Do(() => Editor.MoveSlides(to));
    }

    /// <summary>The panel or sorter has the keyboard: copy, delete, duplicate mean slides.</summary>
    private bool SlidesHaveFocus => _panel?.IsKeyboardFocused == true || _sorter is not null || _slidesFirst;

    /// <summary>Tests have no keyboard focus: true = as if the panel had it.</summary>
    internal void FocusPanelForTest(bool on) => _slidesFirst = on;

    internal SlideStrip? SlidePanel => _panel;
    internal SlideStrip? Sorter => _sorter;
    internal NotesPane? NotesPane => _notes;

    /// <summary>All small pictures asked for are drawn (tests).</summary>
    internal Task WhenThumbnailsReady() => _thumbnails.WhenIdle();

    internal int ThumbnailsWaiting => _thumbnails.Waiting;

    // ───────────── over the slide ─────────────

    /// <summary>Everything that belongs to a place of the slide follows it.</summary>
    private void PlaceParts()
    {
        PlaceMath();
        PlaceFind();
        PlacePasteChip();
        PlaceMiniBar();
        PlaceFitChip();
        PlacePlayer();
        PlaceFilms();
        UpdateMediaBar();
    }

    /// <summary>Small cards that go with the next click or key.</summary>
    private void CloseFloating()
    {
        HideMiniBar();
        HideDeckTip();
    }

    /// <summary>Puts a card of the overlay somewhere, always wholly in sight.</summary>
    private void PlaceCard(FrameworkElement card, double x, double y)
    {
        card.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
        System.Windows.Controls.Canvas.SetLeft(card, Math.Round(Math.Clamp(x, 6, Math.Max(6, _surface.ActualWidth - card.DesiredSize.Width - 6))));
        System.Windows.Controls.Canvas.SetTop(card, Math.Round(Math.Clamp(y, 6, Math.Max(6, _surface.ActualHeight - card.DesiredSize.Height - 6))));
    }

    /// <summary>Esc closes what lies on top; false = there is nothing.</summary>
    private bool CloseTopPart()
    {
        if (_math is not null) CloseMath(true);
        else if (_chartData is not null) CloseChartData();
        else if (_find is not null) CloseFind();
        else return false;
        FocusDocument();
        return true;
    }

    private void ShowDeckTip(int index)
    {
        if (_deckTip is null)
        {
            _deckTipText = Look.Text("");
            _deckTipText.MaxWidth = 280;
            _deckTipText.TextTrimming = TextTrimming.CharacterEllipsis;
            _deckTip = Look.Panel(_deckTipText, 9, 9);
            _deckTip.IsHitTestVisible = false;
            _overlay.Children.Add(_deckTip);
        }
        var title = Document.Slides[index] is { IsLoaded: true } s ? s.TitleText : "";
        _deckTipText!.Text = Labels.Format("deck.tip", index + 1, Document.Slides.Length) + (title.Length > 0 ? ":  " + title : "");
        PlaceCard(_deckTip, double.MaxValue, _vertical.Value / Math.Max(1, _vertical.Maximum) * (_surface.ActualHeight - 50));
    }

    private void HideDeckTip()
    {
        if (_deckTip is null) return;
        _overlay.Children.Remove(_deckTip);
        _deckTip = null;
    }

    private void CloseParts()
    {
        CloseFind();
        CloseChartData();
        CloseFloating();
        CloseMath(true);
        ForgetPaste();
        _menu.Popups.CloseAll();
        _notes?.Stop();
    }

    // ───────────── forms ─────────────

    /// <summary>The form opened last; tests fill it in without a window.</summary>
    internal FormSpec? LastForm { get; private set; }

    /// <summary>A small form at what is selected.</summary>
    private void OpenForm(FormSpec form, FrameworkElement? anchor = null, Rect? area = null)
    {
        // the other half of a split tab may have changed the presentation meanwhile: what the form was made from is gone then
        var made = Document;
        var done = form.Done;
        LastForm = form = form with { Done = v => { if (ReferenceEquals(made, Document)) done(v); } };
        // without a window (tests) there is nothing to open it in
        if (PresentationSource.FromVisual(this) is null) return;
        if (anchor is null && SlidesHaveFocus && (_panel ?? _sorter) is { } list) (anchor, area) = (list, new Rect(Math.Min(60, list.ActualWidth / 2), 40, 0, 0));
        anchor ??= _surface;
        if (area is null)
        {
            var r = _surface.Geometry.ToView(SelectionBounds);
            area = r.IsEmpty || !new Rect(_surface.RenderSize).IntersectsWith(r) ? new Rect(_surface.ActualWidth / 2 - 150, _surface.ActualHeight * 0.2, 0, 0)
                : new Rect(Math.Clamp(r.X + r.Width / 2 - 140, 8, Math.Max(8, _surface.ActualWidth - 300)), Math.Clamp(r.Bottom + 6, 8, Math.Max(8, _surface.ActualHeight * 0.45)), 0, 0);
        }
        _menu.OpenForm(form, anchor, area);
    }

    /// <summary>Carries out an operation of the editor; what it cannot do is said in words.</summary>
    internal bool Do(Action operation)
    {
        var before = Document;
        try
        {
            operation();
            return true;
        }
        catch (SlideEditException ex)
        {
            _services.Notify(Labels["problem." + char.ToLowerInvariant(ex.Problem.ToString()[0]) + ex.Problem.ToString()[1..]], true);
            return false;
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            // an error of this program: the presentation is as it was, the rest goes on
            Editor.GoBackTo(before);
            OperationFailed?.Invoke(ex);
            _services.Notify(Labels[ex is NotImplementedException ? "problem.pending" : "problem.unexpected"], true);
            return false;
        }
    }

    /// <summary>An operation ended in an error nobody expected; it was taken back and the user knows. For the app's log.</summary>
    public event Action<Exception>? OperationFailed;
}
