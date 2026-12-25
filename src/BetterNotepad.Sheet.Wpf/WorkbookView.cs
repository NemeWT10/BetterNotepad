using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Wpf.Controls;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.Selecting;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>What the app gives a <see cref="WorkbookView"/>.</summary>
public sealed class WorkbookViewOptions
{
    public SheetLabels Labels { get; init; } = new();

    /// <summary>Texts pictures and charts may need ("Chart title", placeholders).</summary>
    public DrawingLabels? DrawingLabels { get; init; }

    /// <summary>Texts of the ribbon library (forms, color palette) by key, null = its own ones in the language of <see cref="Labels"/>.</summary>
    public Func<string, string?>? RibbonText { get; init; }

    /// <summary>Colors used last, shared with the ribbon.</summary>
    public RibbonMemory? Memory { get; init; }

    /// <summary>The shortcut of an app command may have been changed: true = the view leaves this key to the app. Asked for keys with Ctrl or Alt and for F1…F12.</summary>
    public Func<System.Windows.Input.Key, System.Windows.Input.ModifierKeys, bool>? AppKey { get; init; }

    /// <summary>The app's Animations switch.</summary>
    public Func<bool> Animated { get; init; } = static () => SystemParameters.ClientAreaAnimation;

    public Action<IDataObject> SetClipboard { get; init; } = static d => Clipboard.SetDataObject(d, false);

    public Func<IDataObject?> GetClipboard { get; init; } = static () => Clipboard.GetDataObject();

    /// <summary>Where copied cells wait for another workbook.</summary>
    internal Exchange.SheetClips Clips { get; init; } = Exchange.SheetClips.Shared;

    /// <summary>A yes / no question (text, name of the yes button); the default answers yes without asking.</summary>
    public Func<string, string, Task<bool>> Ask { get; init; } = static (_, _) => Task.FromResult(true);

    /// <summary>Spell checking (F7); without one the command is off.</summary>
    public ISheetSpelling? Spelling { get; init; }

    /// <summary>Awaited before the form of a new note opens: the app asks once how notes are to be signed. false = the user gave up, no form opens.</summary>
    public Func<Task<bool>> Sign { get; init; } = static () => Task.FromResult(true);

    /// <summary>Who new notes are from; empty = unsigned. Notes that are there keep their author.</summary>
    public Func<string> Author { get; init; } = static () => "";

    /// <summary>How the pane of pivot tables is arranged, shared by all workbooks; null = remembered by the view alone.</summary>
    public PivotMemory? Pivots { get; set; }
}

/// <summary>What the ribbon and the status bar show about the selection.</summary>
/// <param name="Style">Format of the active cell.</param>
/// <param name="Table">The table the active cell is in.</param>
/// <param name="Drawing">The selected picture, shape or chart; null = cells are selected.</param>
public sealed record SheetSelectionInfo(Worksheet Sheet, CellRef Active, IReadOnlyList<CellRange> Ranges, CellStyle Style, SheetTable? Table, SheetDrawing? Drawing, bool IsEditing)
{
    /// <summary>The pivot table the active cell is in, or the one behind the selected pivot chart.</summary>
    public Pivots.PivotTable? Pivot { get; init; }
}

/// <summary>Count, sum and so on of the selected cells; numbers already in the format of the active cell. null = nothing to say.</summary>
public sealed record SheetSummary(long Count, long Numbers, double Sum, double Min, double Max, string? AverageText, string? SumText, string? MinText, string? MaxText);

/// <summary>
/// An Excel workbook to look at and to edit: formula bar with name box, the sheet, sheet tabs and scroll bars. Everything the user
/// can do is also a public method, so ribbon, menus and shortcuts of the app work through the same code. For the UI thread only.
/// </summary>
public sealed partial class WorkbookView : UserControl, IDisposable
{
    /// <summary>What is remembered about a sheet while another one is shown.</summary>
    private sealed class SheetState(SheetContent content, SelectionModel selection)
    {
        public SheetContent Content { get; } = content;
        public SelectionModel Selection { get; } = selection;
        public double Zoom { get; set; } = 1;
        public (int Row, int Column)[] Scroll { get; set; } = [];
    }

    private readonly WorkbookViewOptions _options;
    private readonly SheetLabels _l;
    private readonly Dictionary<Worksheet, SheetState> _states = [];
    private readonly SheetSurface _surface = new();
    private readonly Canvas _overlay = new() { ClipToBounds = true };
    private readonly Grid _area = new();
    private readonly ScrollBar _vbar = new() { Orientation = Orientation.Vertical };
    private readonly ScrollBar _hbar = new() { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
    private readonly ScrollBar _vbarTop = new() { Orientation = Orientation.Vertical, Visibility = Visibility.Collapsed };
    private readonly FormulaBar _bar;
    private readonly SheetTabStrip _tabs;
    private readonly Grid _bottom = new() { Height = 30 };
    private Workbook? _book;
    private SheetState? _state;
    private CellRange? _used;
    private bool _usedKnown;
    private bool _readOnly, _disposed, _syncing;

    public WorkbookView(WorkbookViewOptions? options = null)
    {
        _options = options ?? new WorkbookViewOptions();
        _l = _options.Labels;
        Focusable = true;
        FocusVisualStyle = null;
        FontFamily = Kit.Ui;
        FontSize = 12.5;
        SnapsToDevicePixels = true;
        SetResourceReference(BackgroundProperty, "Brush.Bg");
        SetResourceReference(ForegroundProperty, "Brush.Text");
        Skin.Follow(this);
        _surface.Animated = _options.Animated;
        _bar = new FormulaBar(_l);
        _tabs = new SheetTabStrip(_l, _options.Animated);

        var root = _outer = new Grid();
        root.ColumnDefinitions.Add(new ColumnDefinition());
        root.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto }); // the fields of a pivot table
        root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        root.RowDefinitions.Add(new RowDefinition());
        root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        Grid.SetColumnSpan(_bar, 2);
        root.Children.Add(_bar);

        var middle = new Grid();
        middle.ColumnDefinitions.Add(new ColumnDefinition());
        middle.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        _area.Children.Add(_surface);
        _area.Children.Add(_overlay);
        middle.Children.Add(_area);
        var bars = new Grid();
        bars.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        bars.RowDefinitions.Add(new RowDefinition());
        bars.Children.Add(_vbarTop);
        Grid.SetRow(_vbar, 1);
        bars.Children.Add(_vbar);
        Grid.SetColumn(bars, 1);
        middle.Children.Add(bars);
        Grid.SetRow(middle, 1);
        root.Children.Add(middle);

        _bottom.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(3, GridUnitType.Star), MinWidth = 120 });
        _bottom.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        _bottom.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(2, GridUnitType.Star), MinWidth = 60 });
        _bottom.Children.Add(_tabs);
        var grip = new GridSplitter { Width = 9, HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Stretch, Focusable = false, ShowsPreview = false,
            Template = Kit.Template("""
            <ControlTemplate TargetType="GridSplitter">
                <Grid Background="Transparent"><Border Width="1" Margin="4,8" Background="{DynamicResource Brush.BorderStrong}"/></Grid>
            </ControlTemplate>
            """) };
        Grid.SetColumn(grip, 1);
        _bottom.Children.Add(grip);
        Grid.SetColumn(_hbar, 2);
        _hbar.Margin = new Thickness(4, 0, 4, 0);
        _bottom.Children.Add(_hbar);
        Grid.SetRow(_bottom, 2);
        root.Children.Add(_bottom);
        Content = root;

        _vbar.Scroll += (_, e) => OnBar(vertical: true, main: true, e);
        _hbar.Scroll += (_, e) => OnBar(vertical: false, main: true, e);
        _vbarTop.Scroll += (_, e) => OnBar(vertical: true, main: false, e);
        _surface.ViewChanged += OnViewChanged;
        _surface.SizeChanged += (_, _) => UpdateBars();
        IsVisibleChanged += OnVisibleChanged;
        IsKeyboardFocusWithinChanged += (_, _) =>
        {
            _surface.IsActive = IsKeyboardFocusWithin;
            _surface.InvalidateOver();
        };
        SetUpMouse();
        (_surface.SlicerPieces, _surface.ChartStrips) = (SlicerPieceOf, StripsOf);
        SetUpEditing();
        _surface.ObjectSelected += OnObjectSelected;
        SetUpBar();
        SetUpTabs();
    }

    // ───────────── events for the app ─────────────

    /// <summary>Another selection, another sheet, or the format of what is selected changed: the ribbon asks again.</summary>
    public event Action? SelectionChanged;

    /// <summary><see cref="Summary"/> is new.</summary>
    public event Action? SummaryChanged;

    public event Action? ZoomChanged;

    /// <summary>Another sheet is in front.</summary>
    public event Action? SheetShown;

    /// <summary>Something to tell the user (already translated); true = a warning.</summary>
    public event Action<string, bool>? Message;

    /// <summary>A link of a cell should be opened outside.</summary>
    public event Action<string>? LinkRequested;

    /// <summary>The view was asked for something only the app can show: "picture" and "replacePicture" (choose a file), "editObject" (a double click on a picture or shape).</summary>
    public event Action<string>? DialogRequested;

    // ───────────── state ─────────────

    public SheetLabels Labels => _l;

    /// <summary>The workbook shown. The view listens to its changes; it does not own it.</summary>
    public Workbook? Book
    {
        get => _book;
        set
        {
            if (ReferenceEquals(_book, value)) return;
            CancelEdit();
            DropText();
            CloseWindows();
            ForgetPivots();
            _slicers.Clear();
            if (_book is not null) _book.Changed -= OnBookChanged;
            _book = value;
            _states.Clear();
            _state = null;
            _surface.Content = null;
            _surface.Selection = null;
            if (value is null)
            {
                _tabs.Update(null, null);
                return;
            }
            value.DigitWidth = CellMetrics.DigitWidth(value.Styles.NormalFont);
            value.Measurer ??= new SheetMeasurer();
            Locale = value.FormulaLocale;
            value.Editor.ExcelLikeInput = _excelLike;
            _surface.DrawingFactory = MakeDrawings(value, _options.DrawingLabels);
            value.Changed += OnBookChanged;
            ShowSheet(value.Active);
        }
    }

    /// <summary>Language and separators of formulas as they are typed and shown.</summary>
    public FormulaLocale Locale { get; private set; } = FormulaLocale.English;

    public Worksheet? Sheet => _state?.Content.Sheet;

    /// <summary>What is selected on the sheet in front.</summary>
    public SelectionModel? Selection => _state?.Selection;

    public bool IsReadOnly
    {
        get => _readOnly;
        set
        {
            if (_readOnly == value) return;
            if (value) LeaveText();
            _readOnly = value;
            if (value) CancelEdit();
            if (value) CloseGoal(keep: true);
            _bar.IsReadOnly = value;
            _tabs.IsReadOnly = value || Overlay is not null;
            _surface.ShowsHandle = !value;
            _surface.InvalidateOver();
        }
    }

    /// <summary>
    /// Something drawn over the sheet that gets the mouse first (the print view). While it is there nothing is selected or edited by
    /// hand; taking it away brings everything back as it was.
    /// </summary>
    public SheetOverlay? Overlay
    {
        get => _surface.Overlay;
        set
        {
            if (ReferenceEquals(_surface.Overlay, value)) return;
            if (value is not null)
            {
                LeaveText();
                if (IsEditing && !CommitEdit()) CancelEdit();
                CloseFind();
                CloseGoal(keep: true);
                CloseHover();
                CloseChip();
                CloseColumnChip();
            }
            EndDrag(commit: false);
            _surface.Overlay = value;
            UpdatePane();
            _bar.IsEnabled = value is null;
            _tabs.IsReadOnly = _readOnly || value is not null;
            _surface.Cursor = null;
            SelectionChanged?.Invoke(); // most commands of the ribbon mean nothing now
        }
    }

    public bool ShowsFormulaBar
    {
        get => _bar.Visibility == Visibility.Visible;
        set => _bar.Visibility = value ? Visibility.Visible : Visibility.Collapsed;
    }

    /// <summary>Sheet tabs and the horizontal scroll bar (off in a small pinned window).</summary>
    public bool ShowsTabs
    {
        get => _bottom.Visibility == Visibility.Visible;
        set => _bottom.Visibility = value ? Visibility.Visible : Visibility.Collapsed;
    }

    /// <summary>In a dark theme the sheet takes the theme's colors instead of staying white paper.</summary>
    public bool DarkSheet
    {
        get => _surface.DarkSheet;
        set => _surface.DarkSheet = value;
    }

    /// <summary>1 = 100 %, 0.1…4. Every sheet has its own.</summary>
    public double Zoom
    {
        get => _surface.Zoom;
        set => SetZoom(value, null);
    }

    private void SetZoom(double zoom, Point? around)
    {
        zoom = Math.Clamp(Math.Round(zoom, 2), 0.1, 4);
        if (zoom == _surface.Zoom) return;
        StopScrolling();
        _surface.SetZoom(zoom, around);
        if (_state is not null) _state.Zoom = zoom;
        _surface.UpdateLayout();
        PlaceEditor();
        UpdateBars();
        ZoomChanged?.Invoke();
    }

    /// <summary>The steps of the zoom keys.</summary>
    public void ZoomStep(int direction)
    {
        double[] steps = [0.1, 0.25, 0.5, 0.67, 0.75, 0.8, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2, 2.5, 3, 4];
        Zoom = direction > 0 ? steps.FirstOrDefault(s => s > Zoom + 0.005, 4) : steps.LastOrDefault(s => s < Zoom - 0.005, 0.1);
    }

    /// <summary>As large as the selection fits into the view.</summary>
    public void ZoomToSelection()
    {
        if (_state is not null) ZoomTo(Selection!.Current);
    }

    /// <summary>The zoom at which a range just fits, with the range in the corner.</summary>
    public void ZoomTo(CellRange r)
    {
        if (_state is null) return;
        double w = _state.Content.Columns.Span(r.Left, r.Right) / _surface.Scale, h = _state.Content.Rows.Span(r.Top, r.Bottom) / _surface.Scale;
        Zoom = Math.Clamp(Math.Min((_surface.ActualWidth - 60) / Math.Max(1, w), (_surface.ActualHeight - 40) / Math.Max(1, h)), 0.1, 4);
        ScrollTo(r.TopLeft);
    }

    /// <summary>For the ribbon: what is selected and how it is formatted.</summary>
    public SheetSelectionInfo? Info
    {
        get
        {
            if (_state is not { } s) return null;
            var a = s.Selection.Active;
            return new SheetSelectionInfo(s.Content.Sheet, a, s.Selection.Ranges, s.Content.Sheet.Style(a.Row, a.Column), s.Content.Sheet.TableAt(a.Row, a.Column), _surface.SelectedObject, IsEditing) { Pivot = ActivePivot };
        }
    }

    /// <summary>The drawing factory of a workbook: charts show the cells as they are now, their numbers written like in cells.</summary>
    internal static DrawingFactory MakeDrawings(Workbook book, DrawingLabels? labels = null) => new(labels)
    {
        NumberFormat = (value, code) => NumberFormats.Get(string.IsNullOrEmpty(code) ? "General" : code).Format(value, book.Culture, book.Date1904).Text,
        ChartValues = reference => CellsOfChart(book, reference),
    };

    private static ChartCells? CellsOfChart(Workbook book, string reference)
    {
        if (!Tokenizer.TryReference(reference, 0, out var end, out var r) || end != reference.Length || r is not { Book: null, LastSheet: null, Sheet: { } name }
            || book.Sheet(name) is not { } sheet) return null;
        if (sheet.State != LoadState.Ready || new Editing.TypedReference(0, end, r, 0).Range is not { } range || (long)range.Rows * range.Columns > 100_000) return null;
        var values = new List<object?>(range.Rows * range.Columns);
        for (var row = range.Top; row <= range.Bottom; row++)
        {
            if (sheet.IsRowHidden(row)) continue; // charts leave out what is hidden
            for (var column = range.Left; column <= range.Right; column++)
                if (!sheet.IsColumnHidden(column)) values.Add(sheet.Value(row, column) switch { { Kind: ValueKind.Number } v => v.Number, { Kind: ValueKind.Text } v => v.Text,
                    { Kind: ValueKind.Bool } v => v.Bool ? 1.0 : 0.0, _ => null });
        }
        return new ChartCells(values, book.Styles.CodeOf(sheet.Style(range.Top, range.Left)));
    }

    // ───────────── sheets ─────────────

    /// <summary>Brings a sheet to the front with the selection, scroll position and zoom it had.</summary>
    public void ShowSheet(Worksheet sheet)
    {
        if (_book is null || sheet.Index < 0) return;
        if (_state is not null && ReferenceEquals(_state.Content.Sheet, sheet)) return;
        LeaveText();
        StopScrolling();
        CloseHover();
        KeepScroll();
        if (!_states.TryGetValue(sheet, out var next))
        {
            var zoom = Math.Clamp(sheet.View.Zoom / 100.0, 0.1, 4);
            var content = new SheetContent(sheet, zoom * _surface.PixelsPerDip);
            var selection = new SelectionModel(content, content.Rows, content.Columns);
            var saved = sheet.View.Selection;
            selection.Select([.. saved.Ranges], saved.Active);
            selection.Changed += OnSelectionChanged;
            _states[sheet] = next = new SheetState(content, selection) { Zoom = zoom };
            _rowsShown = 0;
            if (sheet.State == LoadState.NotLoaded) _ = _book.LoadAsync(sheet, OnLoading);
        }
        _state = next;
        _slicers.Clear();
        _book.Active = sheet;
        _usedKnown = false;
        _surface.SelectedObject = null;
        _surface.SetZoomQuietly(next.Zoom);
        _surface.Content = next.Content;
        _surface.Selection = next.Selection;
        RestoreScroll(next);
        ShowCopied();
        _tabs.Update(_book, sheet);
        _autoBreaks = ([], []);
        ShowPrintArea();
        UpdateEmptyReports();
        UpdateMarks();
        PlaceEditor();
        _surface.InvalidateOver();
        _surface.InvalidateHeadings();
        UpdateBars();
        ZoomChanged?.Invoke();
        SheetShown?.Invoke();
        AfterSelection();
        CloseChip();
        CloseColumnChip();
        _surface.Circles = [];
        FindTextNumbers(TopLeft.Column, _surface.Layout.MainColumns.LastVisible);
    }

    /// <summary>Ctrl + Page Up / Down: the sheet before or after, hidden ones left out.</summary>
    public void ShowNextSheet(int step)
    {
        if (_book is null || Sheet is null) return;
        for (var i = Sheet.Index + step; i >= 0 && i < _book.Sheets.Count; i += step)
            if (_book.Sheets[i].Visibility == SheetVisibility.Visible)
            {
                ShowSheet(_book.Sheets[i]);
                return;
            }
    }

    private void KeepScroll()
    {
        if (_state is null) return;
        var l = _surface.Layout;
        _state.Scroll = [.. l.RowTracks.Zip(l.ColumnTracks.Concat([l.MainColumns]), (r, c) => (r.FirstVisible, c.FirstVisible))];
        if (l.RowTracks.Length < l.ColumnTracks.Length) _state.Scroll = [(l.MainRows.FirstVisible, l.ColumnTracks[0].FirstVisible), (l.MainRows.FirstVisible, l.MainColumns.FirstVisible)];
    }

    private void RestoreScroll(SheetState s)
    {
        var l = _surface.Layout;
        var view = s.Content.Sheet.View;
        var (row, column) = s.Scroll.Length > 0 ? s.Scroll[^1] : view.Pane is { } p ? (p.TopLeft.Row, p.TopLeft.Column) : (view.TopLeft.Row, view.TopLeft.Column);
        l.MainRows.ScrollTo(l.Rows.Offset(row));
        l.MainColumns.ScrollTo(l.Columns.Offset(column));
        if (l.RowTracks.Length == 2 && !l.RowTracks[0].Fixed) l.RowTracks[0].ScrollTo(l.Rows.Offset(s.Scroll.Length > 1 ? s.Scroll[0].Row : view.TopLeft.Row));
        if (l.ColumnTracks.Length == 2 && !l.ColumnTracks[0].Fixed) l.ColumnTracks[0].ScrollTo(l.Columns.Offset(s.Scroll.Length > 1 ? s.Scroll[0].Column : view.TopLeft.Column));
        _surface.ScrollMoved();
    }

    // ───────────── the workbook changed ─────────────

    /// <summary>How far the sheet being read is, written by the reading thread; -1 = finished.</summary>
    private readonly System.Collections.Concurrent.ConcurrentDictionary<Worksheet, int> _reading = [];
    private int _readingQueued, _rowsShown;
    private long _readingShown;

    private void OnLoading(LoadProgress p)
    {
        // the first screen at once, the rest in a few steps: every step reads the row heights again
        _reading[p.Sheet] = p.Finished ? -1 : p.RowsReady;
        var screen = _rowsShown < 200 && !p.Finished;
        if (!p.Finished && !screen && System.Diagnostics.Stopwatch.GetElapsedTime(Volatile.Read(ref _readingShown)).TotalMilliseconds < 120) return;
        if (Interlocked.Exchange(ref _readingQueued, 1) == 0) Dispatcher.BeginInvoke(DispatcherPriority.Background, ShowLoaded);
    }

    private void ShowLoaded()
    {
        Volatile.Write(ref _readingQueued, 0);
        if (_disposed || _state is not { } s || !_reading.TryGetValue(s.Content.Sheet, out var ready)) return;
        var finished = ready < 0;
        if (finished) _reading.TryRemove(s.Content.Sheet, out _);
        _usedKnown = false;
        _surface.MoreRows(_rowsShown);
        s.Selection.SetSheet(s.Content, s.Content.Rows, s.Content.Columns);
        _rowsShown = finished ? CellRef.MaxRows : ready;
        if (finished)
        {
            // merged cells, tables, rules and drawings stand behind the cells in the file
            s.Content.Forget();
            if (s.Scroll.Length == 0)
            {
                _surface.PanesChanged();
                RestoreScroll(s);
            }
            _surface.InvalidateCells();
            _surface.InvalidateObjects();
            ShowPrintArea();
            UpdateEmptyReports();
        }
        UpdateBars();
        if (finished)
        {
            AfterSelection();
            FindTextNumbers(TopLeft.Column, _surface.Layout.MainColumns.LastVisible);
        }
        Volatile.Write(ref _readingShown, System.Diagnostics.Stopwatch.GetTimestamp());
    }

    private void OnBookChanged(object? sender, WorkbookChangedEventArgs e)
    {
        if (!Dispatcher.CheckAccess())
        {
            Dispatcher.BeginInvoke(() => OnBookChanged(sender, e));
            return;
        }
        if (_disposed || _book is null || !ReferenceEquals(sender, _book)) return;
        if (e.Kinds == ChangeKind.Loaded && Sheet is { } front && _reading.ContainsKey(front)) return; // comes through the reading's own reports
        GoalAfter();
        ChipsAfter(e);
        CirclesAfter(e);
        const ChangeKind sizes = ChangeKind.Rows | ChangeKind.Columns | ChangeKind.Structure | ChangeKind.Loaded | ChangeKind.Filter;
        const ChangeKind looks = ChangeKind.Tables | ChangeKind.Notes | ChangeKind.Rules | ChangeKind.Sparklines | ChangeKind.Merges | ChangeKind.Filter | ChangeKind.Structure
            | ChangeKind.Loaded | ChangeKind.Hyperlinks | ChangeKind.Pivots;
        if ((e.Kinds & ChangeKind.Sheets) != 0)
        {
            foreach (var gone in _states.Keys.Where(s => s.Index < 0).ToArray()) _states.Remove(gone);
            if (Sheet is not { Index: >= 0, Visibility: SheetVisibility.Visible }) ShowSheet(_book.Active is { Index: >= 0, Visibility: SheetVisibility.Visible } a ? a
                : _book.Sheets.First(s => s.Visibility == SheetVisibility.Visible));
            else if (e.IsUndo is false && !ReferenceEquals(_book.Active, Sheet) && _book.Active.Index >= 0) ShowSheet(_book.Active);
        }
        if ((e.Kinds & ChangeKind.Styles) != 0)
        {
            // the same formats look different now, and the normal font gives columns their width
            _book.DigitWidth = CellMetrics.DigitWidth(_book.Styles.NormalFont);
            foreach (var state in _states.Values)
            {
                state.Content.Forget();
                state.Content.ReadSizes(state.Zoom * _surface.PixelsPerDip);
            }
            _surface.SizesChanged();
            AfterSelection();
        }
        // undo shows what it brought back
        if (e.IsUndo || e.Action.Length > 0 && _redoing)
            if (e.Changes.FirstOrDefault(c => (c.Kind & (ChangeKind.Values | ChangeKind.Formats | ChangeKind.Structure)) != 0) is { Sheet: { Index: >= 0, Visibility: SheetVisibility.Visible } where })
                ShowSheet(where);

        foreach (var (sheet, state) in _states)
        {
            var kinds = ChangeKind.None;
            foreach (var c in e.Changes)
                if (ReferenceEquals(c.Sheet, sheet)) kinds |= c.Kind;
            if ((kinds & looks) != 0) state.Content.Forget();
            if (!ReferenceEquals(state, _state))
            {
                // sizes of sheets in the back are read again when they come to the front
                if ((kinds & sizes) != 0) state.Content.ReadSizes(state.Zoom * _surface.PixelsPerDip);
                state.Selection.SetSheet(state.Content, state.Content.Rows, state.Content.Columns);
                continue;
            }
            if (kinds == ChangeKind.None)
            {
                if ((e.Kinds & (ChangeKind.Pivots | ChangeKind.Slicers)) != 0) SlicersChanged(); // of a report on another sheet
                continue;
            }
            if ((kinds & (ChangeKind.Values | sizes)) != 0) _usedKnown = false;
            if ((kinds & sizes) != 0)
            {
                _surface.SizesChanged();
                state.Selection.SetSheet(state.Content, state.Content.Rows, state.Content.Columns);
            }
            else if ((kinds & looks) != 0 || sheet.Rules.Count > 0 || sheet.Sparklines.Count > 0) _surface.InvalidateCells();
            else
                foreach (var c in e.Changes)
                    if (ReferenceEquals(c.Sheet, sheet) && (c.Kind & (ChangeKind.Values | ChangeKind.Formats)) != 0) _surface.InvalidateRows(c.Range.Top, c.Range.Bottom);
            if ((kinds & ChangeKind.View) != 0)
            {
                _surface.PanesChanged();
                _surface.InvalidateCells();
            }
            if ((e.Kinds & (ChangeKind.Pivots | ChangeKind.Slicers)) != 0) SlicersChanged();
            if ((kinds & (ChangeKind.Drawings | ChangeKind.Structure | ChangeKind.Slicers)) != 0) DrawingsChanged();
            if ((e.Kinds & (ChangeKind.Values | ChangeKind.Structure)) != 0 && sheet.Drawings.Count > 0) _surface.RefreshCharts();
            if ((kinds & (ChangeKind.Page | ChangeKind.Structure)) != 0 || (e.Kinds & ChangeKind.Names) != 0) ShowPrintArea();
        }
        PivotsAfter(e);
        _tabs.Update(_book, Sheet);
        if (e.IsUndo || _redoing) ShowUndone(e);
        ChangedUnderCopy(e);
        UpdateBars();
        AfterSelection();
    }

    private bool _redoing;

    /// <summary>After undo the cells that changed are selected, like in Excel.</summary>
    private void ShowUndone(WorkbookChangedEventArgs e)
    {
        CellRange? all = null;
        foreach (var c in e.Changes)
            if (ReferenceEquals(c.Sheet, Sheet) && (c.Kind & (ChangeKind.Values | ChangeKind.Formats)) != 0 && c.Range.Rows < CellRef.MaxRows) all = all?.Union(c.Range) ?? c.Range;
        if (all is not { } r) return;
        Selection!.Select(r);
        Reveal(r.TopLeft);
    }

    // ───────────── selection ─────────────

    private void OnSelectionChanged()
    {
        if (_surface.SelectedObject is not null) _surface.SelectedObject = null;
        _surface.SelectionMoved();
        AfterSelection();
    }

    /// <summary>Formula bar, name box, ribbon, sums: everything that follows the active cell.</summary>
    private void AfterSelection()
    {
        if (_state is null) return;
        if (!IsEditing) _bar.Show(_state.Content.IsChart ? "" : NameOfSelection(), _state.Content.IsChart || _surface.SelectedObject is not null ? "" : EditTextOf(Selection!.Active));
        UpdateDropDown();
        UpdatePane();
        TellPick();
        QueueSummary();
        if (UIElementAutomationPeer.FromElement(this) is WorkbookPeer peer) peer.ActiveCellChanged();
        SelectionChanged?.Invoke();
    }

    private string EditTextOf(CellRef c)
    {
        var sheet = Sheet!;
        if (sheet.State is LoadState.NotLoaded) return "";
        if (sheet.Protection is { Enabled: true } && sheet.Style(c.Row, c.Column).FormulaHidden) return "";
        var text = sheet.EditText(c.Row, c.Column);
        return text;
    }

    /// <summary>The name of the selected range when it has one, else the address of the active cell.</summary>
    private string NameOfSelection()
    {
        if (_surface.SelectedObject is { } d) return d.Name;
        var s = Selection!;
        var range = _state!.Content.MergeAt(s.Active.Row, s.Active.Column) ?? s.Current;
        foreach (var n in _book!.Names)
            if (!n.IsBuiltIn && !n.Hidden && RangeOf(n.Formula) is { } at && ReferenceEquals(at.Sheet, Sheet) && at.Range == s.Current) return n.Name;
        foreach (var t in Sheet!.Tables)
            if (t.Body == s.Current) return t.Name;
        _ = range;
        return s.Active.ToString();
    }

    /// <summary>The cells a plain reference names ("Sheet1!$A$1:$B$5").</summary>
    internal (Worksheet Sheet, CellRange Range)? RangeOf(string formula)
    {
        if (_book is null || !Tokenizer.TryReference(formula, 0, out var end, out var r) || end != formula.Length || r is null || r.Book is not null) return null;
        var sheet = r.Sheet is null ? Sheet : _book.Sheet(r.Sheet);
        return sheet is null || new Editing.TypedReference(0, end, r, 0).Range is not { } range ? null : (sheet, range);
    }

    // ───────────── hidden and shown ─────────────

    private void OnVisibleChanged(object sender, DependencyPropertyChangedEventArgs e)
    {
        if (IsVisible)
        {
            _surface.InvalidateOver();
            _surface.InvalidateHeadings();
            return;
        }
        StopScrolling();
        CloseHover();
        ClosePopups();
    }

    /// <summary>Drops colors, icons and measures all sheets share (no sheet is on screen any more).</summary>
    public static void TrimShared()
    {
        CellMetrics.Trim();
        Ink.Trim();
        RuleIcons.Trim();
    }

    /// <summary>Lets go of everything drawn (hidden tab, window in the tray); it is drawn again when the view is shown.</summary>
    public void ReleaseRendering()
    {
        StopScrolling();
        _surface.Release();
        foreach (var (name, k) in _slicers.ToArray()) _slicers[name] = (k.State, null, k.Size, null);
        foreach (var s in _states.Values) s.Content.Forget();
    }

    public void Dispose()
    {
        if (_disposed) return;
        CancelEdit();
        CloseWindows();
        ReleaseRendering();
        _summaryCancel?.Cancel();
        Book = null;
        _disposed = true;
    }

    private void Say(string id, params object[] args) => Message?.Invoke(args.Length == 0 ? _l[id] : _l.Format(id, args), true);

    /// <summary>Runs an edit; what is not possible becomes a message instead of an exception.</summary>
    private bool Try(Action edit, bool cells = true)
    {
        if (_book is null || Sheet is null || cells && _state!.Content.IsChart) return false;
        if (_readOnly)
        {
            Say("error.readOnly");
            return false;
        }
        try
        {
            edit();
            return true;
        }
        catch (SheetEditException ex)
        {
            Say("error." + ex.Error);
            return false;
        }
    }

    protected override AutomationPeer OnCreateAutomationPeer() => new WorkbookPeer(this);
}

/// <summary>Tells screen readers the active cell: its address as the name, its shown text as the value.</summary>
internal sealed class WorkbookPeer(WorkbookView view) : FrameworkElementAutomationPeer(view), System.Windows.Automation.Provider.IValueProvider
{
    private string _name = "", _value = "";

    protected override AutomationControlType GetAutomationControlTypeCore() => AutomationControlType.DataGrid;

    protected override string GetClassNameCore() => nameof(WorkbookView);

    protected override string GetNameCore() => view.SpokenSlicer is { } slicer ? slicer : view.Info is { } i ? $"{i.Active}, {(Value.Length > 0 ? Value : view.Labels["cell.empty"])}, {view.Labels.Format("grid", i.Sheet.Name)}" : "";

    public override object? GetPattern(PatternInterface pattern) => pattern == PatternInterface.Value ? this : base.GetPattern(pattern);

    public string Value => view.Info is { } i ? i.Sheet.Text(i.Active.Row, i.Active.Column).Text : "";

    public bool IsReadOnly => view.IsReadOnly;

    public void SetValue(string value) => view.TypeInto(value);

    internal void ActiveCellChanged()
    {
        var (oldName, oldValue) = (_name, _value);
        (_name, _value) = (GetNameCore(), Value);
        if (_name != oldName) RaisePropertyChangedEvent(System.Windows.Automation.AutomationElementIdentifiers.NameProperty, oldName, _name);
        if (_value != oldValue) RaisePropertyChangedEvent(System.Windows.Automation.ValuePatternIdentifiers.ValueProperty, oldValue, _value);
    }
}
