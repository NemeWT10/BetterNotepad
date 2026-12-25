using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf.Controls;
using BetterNotepad.Sheet.Wpf.Pivoting;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>
/// Pivot tables in the view: which one the active cell is in, the pane with its fields, and the one way every change takes (questions
/// before cells are covered, refusals as sentences, the selection stays in the report). A workbook without pivot tables makes nothing of this.
/// </summary>
public sealed partial class WorkbookView
{
    private FieldPane? _pane;
    private bool _holdsPane;
    private Border? _paneFrame;
    private Grid _outer = null!;

    private PivotMemory PivotMemory => _options.Pivots ??= new PivotMemory();

    // ───────────── the table of the active cell ─────────────

    /// <summary>The pivot table the active cell is in (or the one of the selected pivot chart), null = none.</summary>
    public PivotTable? ActivePivot => _surface.SelectedObject is { } d ? PivotOfDrawing(d) : _state is not { } s ? null : PivotAt(s.Content.Sheet, s.Selection.Active);

    /// <summary>The table the pane shows: that of the active cell, or the one a selected slicer filters.</summary>
    internal PivotTable? PanePivot => ActivePivot ?? FilteredPivot;

    /// <summary>What the active cell is in its report.</summary>
    internal PivotCell? ActivePivotCell => _state is { } s && _surface.SelectedObject is null && s.Content.Sheet.Pivots.Count > 0 ? s.Content.Sheet.PivotCellAt(s.Selection.Active.Row, s.Selection.Active.Column) : null;

    private static PivotTable? PivotAt(Worksheet sheet, CellRef c) => sheet.Pivots.Count == 0 || sheet.State != LoadState.Ready ? null : sheet.PivotAt(c.Row, c.Column);

    /// <summary>The field that commands without a choice of their own are for: the one of the active cell; over all fields of an axis its outermost.</summary>
    internal int ActivePivotField
    {
        get
        {
            if (ActivePivot is not { } t || ActivePivotCell is not { } c) return -1;
            if (c.Kind == PivotCellKind.Value) return Innermost(c)?.Field ?? -1;
            if (c.Field >= 0) return c.Field;
            if (c.Field == PivotTable.Values || c.Kind == PivotCellKind.ValueHeader) return -1;
            var axis = c.Axis == PivotAxis.Column ? t.ColumnFields : t.RowFields;
            return axis.FirstOrDefault(static f => f != PivotTable.Values, -1);
        }
    }

    /// <summary>The value field of the active cell when it is a number or the name of a value field; -1 = it is something else.</summary>
    internal int ActivePivotValue => ActivePivot is not { } t || ActivePivotCell is not { } c || t.ValueFields.Count == 0 ? -1 : c.Kind is PivotCellKind.Value or PivotCellKind.ValueHeader ? c.Value >= 0 ? c.Value : c.Field == PivotTable.Values && c.Item >= 0 ? c.Item : t.ValueFields.Count == 1 ? 0 : -1
        : c.Field == PivotTable.Values && c.Item >= 0 ? c.Item : -1;

    /// <summary>The item furthest in of the line a cell stands in.</summary>
    private static PivotCoordinate? Innermost(PivotCell c) => c.Row is { Items.Count: > 0 } r ? r.Items[r.Items.Count - 1] : c.Column is { Items.Count: > 0 } k ? k.Items[k.Items.Count - 1] : null;

    // ───────────── changing ─────────────

    /// <summary>Changes the pivot table of the active cell: one undo step. False = it was refused, and the reason was said.</summary>
    public bool ChangePivot(Func<PivotTable, PivotTable> change, string action = "Edit.Pivot") => ActivePivot is { } t && ChangePivot(t, change, action);

    internal bool ChangePivot(PivotTable table, Func<PivotTable, PivotTable> change, string action = "Edit.Pivot") => EditPivot(table, () =>
    {
        var next = change(table);
        if (!ReferenceEquals(next, table)) Editor.SetPivot(next, action);
    }) is null;

    /// <summary>
    /// Runs an edit of pivot tables. Reports that would cover cells with content ask first; everything else that is not possible is said
    /// (or given back, when <paramref name="silent"/>), and nothing was changed then.
    /// </summary>
    internal string? EditPivot(PivotTable? table, Action edit, bool silent = false, bool typing = false)
    {
        if (_book is null || Sheet is null) return "";
        if (_readOnly) return Refused(_l["error.readOnly"]);
        FlushText();
        if (!typing && IsEditing && !CommitEdit()) return "";
        var inside = table is not null && ActivePivot?.Key == table.Key;
        // between the change and the step back into a smaller report the pane neither goes nor comes again
        _holdsPane = inside;
        try
        {
            edit();
            if (inside) StayInPivot(table!);
        }
        catch (PivotException ex) when (ex.Reason == PivotRefusal.CoversCells && !Editor.PivotsMayCover)
        {
            _ = CoverAsync(table, edit, ex);
            return null;
        }
        catch (PivotException ex)
        {
            return Refused(Explain(ex));
        }
        catch (SheetEditException ex)
        {
            return Refused(_l["error." + ex.Error]);
        }
        finally
        {
            if (_holdsPane)
            {
                _holdsPane = false;
                UpdatePane();
            }
        }
        return null;

        string Refused(string why)
        {
            if (!silent) Message?.Invoke(why, true);
            return why;
        }
    }

    private async Task CoverAsync(PivotTable? table, Action edit, PivotException ex)
    {
        var yes = await _options.Ask(_l.Format("pivot.covers", ex.Range?.ToString() ?? ""), _l["replaceData.yes"]);
        if (_disposed || _book is null) return;
        if (!yes)
        {
            _pane?.Again(); // the check mark that asked for it goes back
            return;
        }
        Editor.PivotsMayCover = true;
        try
        {
            EditPivot(table, edit);
        }
        finally
        {
            if (_book is not null) Editor.PivotsMayCover = false;
        }
    }

    /// <summary>Why something cannot be done with a pivot table, as a sentence.</summary>
    internal string Explain(PivotException ex) => _l.Format("pivot.no." + ex.Reason, ex.Name ?? ex.Range?.ToString() ?? "");

    /// <summary>A report that became smaller may leave the active cell behind: it goes to the nearest cell of the report.</summary>
    private void StayInPivot(PivotTable table)
    {
        if (_surface.SelectedObject is not null || _book!.Pivot(table.Key) is not { } now || !ReferenceEquals(now.Sheet, Sheet)) return;
        var a = Selection!.Active;
        if (now.Range.Contains(a.Row, a.Column)) return;
        Selection.Select(new CellRef(Math.Clamp(a.Row, now.Range.Top, now.Range.Bottom), Math.Clamp(a.Column, now.Range.Left, now.Range.Right)));
    }

    // ───────────── refreshing ─────────────

    /// <summary>Reads the source of the active pivot table again.</summary>
    public void RefreshPivot()
    {
        if (PanePivot is { } t) RefreshPivot(t);
    }

    internal void RefreshPivot(PivotTable table)
    {
        if (EditPivot(table, () => KeepingWidths(() => Editor.RefreshPivot(table))) is null) _staleSources.Remove(table.Cache.Id);
        PivotChanged();
    }

    public void RefreshAllPivots()
    {
        IReadOnlyList<(string Table, PivotRefusal Reason)> left = [];
        if (EditPivot(ActivePivot, () => KeepingWidths(() => left = Editor.RefreshPivots())) is not null) return;
        _staleSources.Clear();
        if (left.Count > 0) Message?.Invoke(_l.Format("pivot.notRefreshed", string.Join("; ", left.Take(4).Select(x => $"{x.Table} — {_l.Format("pivot.no." + x.Reason, x.Table)}")) + (left.Count > 4 ? "…" : "")), true);
        PivotChanged();
    }

    /// <summary>
    /// A refresh fits the columns to the new numbers, but never makes one narrower than it was: the report does not jump about, and
    /// nothing turns into ###.
    /// </summary>
    private void KeepingWidths(Action refresh)
    {
        var book = _book!;
        var before = book.PivotTables.Where(static p => p.Table.Options.FitColumns).SelectMany(p => Enumerable.Range(p.Range.Left, p.Range.Columns).Select(c => (p.Sheet, Column: c))).Distinct()
            .Select(static x => (x.Sheet, x.Column, Width: x.Sheet.ColumnPixels(x.Column))).ToArray();
        using var _ = book.Editor.Group("Edit.PivotRefresh");
        refresh();
        foreach (var (sheet, column, width) in before)
            if (sheet.Index >= 0 && sheet.ColumnPixels(column) is var now && now < width && now > 0) book.Editor.SetColumnPixels(sheet, column, column, width);
    }

    /// <summary>Caches whose source range was edited since their last refresh, with the rows they had then.</summary>
    private readonly Dictionary<int, object?> _staleSources = [];

    internal bool IsStale(PivotTable t) => _staleSources.TryGetValue(t.Cache.Id, out var rows) && ReferenceEquals(rows, t.Cache.Rows);

    /// <summary>After an edit: did it touch what a pivot table reads?</summary>
    private void LookAtSources(WorkbookChangedEventArgs e)
    {
        if ((e.Kinds & (ChangeKind.Values | ChangeKind.Structure)) == 0 || (e.Kinds & ChangeKind.Loaded) != 0) return;
        var found = false;
        foreach (var p in _book!.PivotTables)
        {
            if (IsStale(p.Table) || SourceOf(p.Table) is not { } source) continue;
            foreach (var c in e.Changes)
                if (ReferenceEquals(c.Sheet, source.Sheet) && (c.Kind & (ChangeKind.Values | ChangeKind.Structure)) != 0 && c.Range.Intersects(source.Range))
                {
                    _staleSources[p.Table.Cache.Id] = p.Table.Cache.Rows;
                    found = true;
                    break;
                }
        }
        if (found) ShowStaleHint();
    }

    /// <summary>The cells a pivot table reads, null when they are not in this workbook.</summary>
    internal (Worksheet Sheet, CellRange Range)? SourceOf(PivotTable t) => SourceOf(t.Cache.Source);

    private (Worksheet Sheet, CellRange Range)? SourceOf(PivotSource source)
    {
        switch (source)
        {
            case PivotRangeSource r: return _book!.Sheet(r.Sheet) is { } sheet ? (sheet, r.Range) : null;
            case PivotNamedSource n:
                foreach (var s in _book!.Sheets)
                    if (((IEnumerable<SheetTable>)s.Tables).FirstOrDefault(x => string.Equals(x.Name, n.Name, StringComparison.OrdinalIgnoreCase)) is { } table) return (s, table.Range);
                return _book.Name(n.Name, n.Sheet is { } own ? _book.Sheet(own) : null) is { } name ? RangeOf(name.Formula) : null;
            default: return null;
        }
    }

    /// <summary>On a sheet with a report whose source changed: a quiet note with a button, once for each change.</summary>
    private void ShowStaleHint()
    {
        if (_state is not { } s || s.Content.Sheet.Pivots.Count == 0 || _readOnly || IsEditing || _pane is not null && _paneFrame!.Visibility == Visibility.Visible) return;
        if (_book!.PivotTables.FirstOrDefault(p => ReferenceEquals(p.Sheet, s.Content.Sheet) && IsStale(p.Table)) is not { } place || !_hinted.Add((place.Table.Key, place.Table.Cache.Rows))) return;
        ShowChip(new CellRef(place.Range.Bottom, place.Range.Left), _l["pivot.pane.stale"], (_l["pivot.refresh"], () => RefreshPivot(_book.Pivot(place.Table.Key)?.Table ?? place.Table)));
    }

    private readonly HashSet<(int, object?)> _hinted = [];

    // ───────────── the pane ─────────────

    /// <summary>The list of fields is shown while the active cell is in a report.</summary>
    public bool ShowsPivotPane
    {
        get => PivotMemory.ShowsPane;
        set
        {
            if (PivotMemory.ShowsPane == value) return;
            PivotMemory.ShowsPane = value;
            PivotMemory.Raise();
            UpdatePane();
            SelectionChanged?.Invoke();
        }
    }

    /// <summary>A small pinned window has no room for it.</summary>
    public bool AllowsPivotPane
    {
        get;
        set
        {
            field = value;
            UpdatePane();
        }
    } = true;

    internal FieldPane? Pane => _paneFrame?.Visibility == Visibility.Visible ? _pane : null;

    /// <summary>After every step of the selection and every change of a report.</summary>
    private void UpdatePane()
    {
        if (_holdsPane) return;
        var table = AllowsPivotPane && PivotMemory.ShowsPane && _overlayFree && _book is not null ? PanePivot : null;
        if (table is null)
        {
            if (_paneFrame is not { Visibility: Visibility.Visible }) return;
            if (_pane!.IsKeyboardFocusWithin) Focus();
            _pane.EndDrag(false);
            _paneFrame.Visibility = Visibility.Collapsed;
            return;
        }
        if (_pane is null) MakePane();
        _pane!.Show(table, _readOnly, IsStale(table));
        if (_paneFrame!.Visibility == Visibility.Visible) return;
        _paneFrame.Visibility = Visibility.Visible;
        OfficeMotion.Glide(_pane, 24, 180);
    }

    private bool _overlayFree => _surface.Overlay is null;

    private void MakePane()
    {
        _pane = new FieldPane(new PaneHost(this));
        var grip = new GridSplitter { Width = 7, HorizontalAlignment = HorizontalAlignment.Left, VerticalAlignment = VerticalAlignment.Stretch, Margin = new Thickness(-3, 0, 0, 0), Focusable = false, ResizeBehavior = GridResizeBehavior.PreviousAndCurrent,
            Template = Kit.Template("""<ControlTemplate TargetType="GridSplitter"><Grid Background="Transparent"/></ControlTemplate>""") };
        var inside = new Grid();
        inside.Children.Add(_pane);
        _paneFrame = new Border { BorderThickness = new Thickness(1, 0, 0, 0), Child = inside, Width = Math.Clamp(PivotMemory.PaneWidth, 220, 560), Visibility = Visibility.Collapsed };
        _paneFrame.SetResourceReference(Border.BorderBrushProperty, "Brush.Border");
        // the splitter lies in the border it sizes
        grip.DragDelta += (_, e) => _paneFrame.Width = Math.Clamp(_paneFrame.Width - e.HorizontalChange, 220, Math.Max(220, Math.Min(560, ActualWidth - 240)));
        grip.DragCompleted += (_, _) =>
        {
            PivotMemory.PaneWidth = Math.Round(_paneFrame.Width);
            PivotMemory.Raise();
        };
        inside.Children.Add(grip);
        Grid.SetRow(_paneFrame, 1);
        Grid.SetRowSpan(_paneFrame, 2);
        Grid.SetColumn(_paneFrame, 1);
        _outer.Children.Add(_paneFrame);
    }

    /// <summary>The keyboard goes to the list of fields.</summary>
    internal bool EnterPane()
    {
        if (Pane is not { } p) return false;
        p.TakeFocus();
        return true;
    }

    /// <summary>Something about the reports is new: pane, funnels, ribbon.</summary>
    private void PivotChanged()
    {
        UpdatePane();
        SelectionChanged?.Invoke();
    }

    /// <summary>Another workbook, or none: nothing of the old one is kept.</summary>
    private void ForgetPivots()
    {
        _pivotFilter?.Close();
        _pivotFilter = null;
        _staleSources.Clear();
        _hinted.Clear();
        if (_paneFrame is null) return;
        _pane!.Clear();
        _outer.Children.Remove(_paneFrame);
        (_pane, _paneFrame) = (null, null);
    }

    private sealed class PaneHost(WorkbookView view) : IFieldPaneHost
    {
        public SheetLabels Labels => view._l;
        public PivotMemory Memory => view.PivotMemory;

        public string? Apply(PivotTable changed, string action) => view.EditPivot(changed, () => view.Editor.SetPivot(changed, action), silent: true);

        public string Explain(PivotException refusal) => view.Explain(refusal);

        public string? PlaceDates(int field, PivotAxis area, int position) => view.PanePivot is not { } t ? null : view.EditPivot(t, () => view.Editor.PlacePivotField(t, field, area, position), silent: true);

        public void FieldSettings(int field) => view.OpenPivotField(field);
        public void ValueSettings(int index) => view.OpenPivotValue(index);
        public void OpenFilter(int field, FrameworkElement anchor) => view.OpenPivotFilter([field], anchor, new Rect(anchor.RenderSize));
        public void AddSlicer(int field, bool timeline) => view.AddSlicers([field], timeline);
        public void Refresh() => view.RefreshPivot();
        public void ClosePane() => view.ShowsPivotPane = false;
        public void FocusSheet() => view.Focus();
        public void Open(ContextMenu menu) => view.Open(menu);
    }
}
