using System.Windows;
using System.Windows.Input;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.Pivoting;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>Reports under the mouse: arrows of the fields, "+" and "-", double clicks, dragging items to another place; and what typing in a report means.</summary>
public sealed partial class WorkbookView
{
    private enum PivotButton { None, Filter, Fold }

    private PivotFilterPopup? _pivotFilter;

    internal PivotFilterPopup? PivotFilterWindow => _pivotFilter;

    /// <summary>The button of a report at a point of a cell.</summary>
    private PivotButton PivotButtonAt(CellRef cell, Point pixels)
    {
        if (Sheet is not { Pivots.Count: > 0 } sheet || PivotAt(sheet, cell) is null || sheet.PivotCellAt(cell.Row, cell.Column) is not { } c || !c.HasFilterButton && c.Expanded is null) return PivotButton.None;
        var inner = InnerRect(cell);
        if (c.HasFilterButton && CellMarks.FilterButtonRect(inner, _surface.Scale).Contains(pixels)) return PivotButton.Filter;
        return c.Expanded is not null && _state!.Content.Look(cell.Row, cell.Column) is { } look
            && Rect.Inflate(CellMarks.FoldButtonRect(inner, look.Style.Alignment, CellMetrics.IndentStep(_book!.Styles.NormalFont), _surface.Scale), 3, 3).Contains(pixels) ? PivotButton.Fold : PivotButton.None;
    }

    /// <summary>A cell on the surface without its grid lines, in pixels.</summary>
    private Rect InnerRect(CellRef cell)
    {
        var r = _surface.CellRect(_state!.Content.MergeAt(cell.Row, cell.Column) ?? new CellRange(cell));
        var unit = BandPainter.LineUnit(_surface.Scale);
        return new Rect(r.X, r.Y, Math.Max(0, r.Width - unit), Math.Max(0, r.Height - unit));
    }

    /// <summary>A press on a cell of a report; false = the sheet deals with it.</summary>
    private bool PressPivot(CellRef cell, Point p, int clicks, bool selecting)
    {
        var sheet = Sheet!;
        if (PivotAt(sheet, cell) is not { } t || sheet.PivotCellAt(cell.Row, cell.Column) is not { } c) return false;
        switch (PivotButtonAt(cell, p))
        {
            case PivotButton.Filter:
                Selection!.Select(cell);
                OpenPivotFilterAt(cell, t, c);
                return true;
            case PivotButton.Fold:
                Selection!.Select(cell);
                if (!_readOnly) ChangePivot(t, x => x.Expand(c.Field, c.Item, c.Expanded == false), "Edit.PivotExpand");
                return true;
        }
        if (clicks != 2 || selecting || _surface.IsOnFrame(p) && !Selection!.Current.IsSingle) return false;
        if (Selection!.Active != cell) Selection.Select(cell);
        switch (c.Kind)
        {
            case PivotCellKind.Value: ShowPivotDetails(); return true;
            case PivotCellKind.PageValue: OpenPivotFilterAt(cell, t, c); return true;
            case PivotCellKind.ValueHeader or PivotCellKind.RowItem or PivotCellKind.ColumnItem when c.Field == PivotTable.Values && c.Item >= 0: OpenPivotValue(c.Item); return true;
            case PivotCellKind.RowHeader or PivotCellKind.ColumnHeader or PivotCellKind.PageLabel when c.Field >= 0: OpenPivotField(c.Field); return true;
            case PivotCellKind.RowItem or PivotCellKind.ColumnItem when c.Field >= 0 && c.Item >= 0 && !c.IsTotal && !_readOnly:
                if (c.Expanded is { } on) ChangePivot(t, x => x.Expand(c.Field, c.Item, !on), "Edit.PivotExpand");
                else OpenPivotDetail(t, c.Axis);
                return true;
        }
        return false;
    }

    // ───────────── filters ─────────────

    private void OpenPivotFilterAt(CellRef cell, PivotTable t, PivotCell c)
    {
        // one arrow over all fields of an axis (the compact form) offers all of them, the innermost of the active item first… as they stand
        int[] fields = c.Field >= 0 ? [c.Field] : [.. ((IEnumerable<int>)(c.Axis == PivotAxis.Column ? t.ColumnFields : t.RowFields)).Where(static f => f != PivotTable.Values)];
        if (fields.Length > 0) OpenPivotFilter(fields, _surface, _surface.ToDips(CellMarks.FilterButtonRect(InnerRect(cell), _surface.Scale)));
    }

    /// <summary>Alt+Down on a cell with an arrow.</summary>
    private bool OpenPivotFilterHere()
    {
        if (ActivePivot is not { } t || ActivePivotCell is not { HasFilterButton: true } c) return false;
        OpenPivotFilterAt(Selection!.Active, t, c);
        return true;
    }

    internal void OpenPivotFilter(IReadOnlyList<int> fields, FrameworkElement target, Rect place)
    {
        if (PanePivot is not { } t) return;
        _pivotFilter?.Close();
        PivotFilterPopup? made = null;
        if (EditPivotOrLook(() => made = new PivotFilterPopup(_l, t, fields, target, place)
        {
            IsReadOnly = _readOnly, Apply = (change, action) => ChangePivot(t, change, action), Ask = OpenPivotCondition, MoreSorting = OpenPivotSort,
        }) is not null || made is null) return;
        _pivotFilter = made;
        made.Window.Closed += (_, _) =>
        {
            if (ReferenceEquals(_pivotFilter, made)) _pivotFilter = null; // its lists can be long
            if (!_disposed && (Keyboard.FocusedElement is null or Window || made.Window.Child.IsKeyboardFocusWithin))
                if (target is SheetSurface) Focus();
                else target.Focus();
        };
        if (PresentationSource.FromVisual(this) is not null) made.Open();
    }

    /// <summary>Reading a report may fail like changing one (the file came without its data), but is allowed in a locked file too.</summary>
    private string? EditPivotOrLook(Action look)
    {
        try
        {
            look();
            return null;
        }
        catch (PivotException ex)
        {
            var why = Explain(ex);
            Message?.Invoke(why, true);
            return why;
        }
    }

    // ───────────── details ─────────────

    /// <summary>The rows behind the active value on a new sheet.</summary>
    public void ShowPivotDetails()
    {
        if (ActivePivot is not { } t || ActivePivotCell is not { Kind: PivotCellKind.Value }) return;
        if (!t.Options.AllowDetails)
        {
            Say("pivot.noDetails");
            return;
        }
        var (sheet, a) = (Sheet!, Selection!.Active);
        Worksheet? made = null;
        if (EditPivot(null, () => made = Editor.ShowPivotDetails(sheet, a.Row, a.Column)) is null && made is not null) ShowSheet(made);
    }

    // ───────────── dragging items ─────────────

    /// <summary>An item (or the name of a value field) held by the edge of its cell.</summary>
    private sealed record PivotDrag(PivotTable Table, PivotReport Report, bool Rows, int Field, int Item)
    {
        /// <summary>Where it would go, among the items of its field without itself; -1 = nowhere.</summary>
        public int To = -1;
    }

    private PivotDrag? _pivotDrag;

    /// <summary>The frame of a selected label was grabbed: the item goes along, not the cells.</summary>
    private bool BeginPivotDrag()
    {
        if (ActivePivot is not { } t || ActivePivotCell is not { Kind: PivotCellKind.RowItem or PivotCellKind.ColumnItem, Item: >= 0 } c || c.IsTotal && c.Field != PivotTable.Values || !Selection!.Current.IsSingle) return false;
        if (_book!.PivotReport(t.Key) is not { } report) return false;
        _pivotDrag = new PivotDrag(t, report, c.Axis == PivotAxis.Row, c.Field, c.Item);
        Begin(Drag.PivotItem);
        return true;
    }

    private void DragPivotItem(Point p, CellRef over)
    {
        if (_pivotDrag is not { } d) return;
        var lines = d.Rows ? d.Report.Rows : d.Report.Columns;
        var first = d.Rows ? d.Report.Body.Top : d.Report.Body.Left;
        var at = (d.Rows ? over.Row : over.Column) - first;
        d.To = -1;
        InsertMark? mark = null;
        if (at >= 0 && at < lines.Count && d.Report.Table is var table && (d.Rows ? over.Column >= table.Left && over.Column <= table.Right : over.Row >= table.Top && over.Row <= table.Bottom) && ItemIn(lines[at]) is >= 0 and var target)
        {
            // the whole group of the item under the mouse: before it or behind it
            int from = at, to = at;
            while (from > 0 && ItemIn(lines[from - 1]) == target && SameParent(lines[from - 1], lines[at])) from--;
            while (to + 1 < lines.Count && ItemIn(lines[to + 1]) == target && SameParent(lines[to + 1], lines[at])) to++;
            double low = d.Rows ? _surface.CellRect(new CellRange(first + from, over.Column, first + from, over.Column)).Top : _surface.CellRect(new CellRange(over.Row, first + from, over.Row, first + from)).Left;
            double high = d.Rows ? _surface.CellRect(new CellRange(first + to, over.Column, first + to, over.Column)).Bottom : _surface.CellRect(new CellRange(over.Row, first + to, over.Row, first + to)).Right;
            var behind = (d.Rows ? p.Y : p.X) > (low + high) / 2;
            var order = d.Field == PivotTable.Values ? Enumerable.Range(0, d.Table.ValueFields.Count).ToList() : d.Table.Fields[d.Field].Items.Select(static i => i.Item).ToList();
            order.Remove(d.Item);
            var place = order.IndexOf(target);
            if (place >= 0)
            {
                d.To = place + (behind ? 1 : 0);
                mark = new InsertMark(d.Rows, first + (behind ? to + 1 : from), d.Rows ? table with { Top = Math.Max(0, first - 1) } : table with { Left = Math.Max(0, first - 1) });
            }
        }
        _surface.InsertAt = mark;
        _surface.Cursor = mark is null ? Cursors.No : d.Rows ? Cursors.SizeNS : Cursors.SizeWE;

        int ItemIn(PivotLine line)
        {
            if (d.Field == PivotTable.Values) return line.Value;
            foreach (var i in line.Items)
                if (i.Field == d.Field) return i.Item;
            return -1;
        }
        bool SameParent(PivotLine a, PivotLine b)
        {
            for (var i = 0; i < Math.Min(a.Items.Count, b.Items.Count); i++)
            {
                if (a.Items[i].Field == d.Field) return true;
                if (a.Items[i] != b.Items[i]) return false;
            }
            return d.Field == PivotTable.Values;
        }
    }

    private void EndPivotDrag(bool commit)
    {
        var d = _pivotDrag;
        _pivotDrag = null;
        _surface.InsertAt = null;
        _surface.Cursor = null;
        if (d is null || !commit || !_dragMoved || d.To < 0) return;
        ChangePivot(d.Table, t => d.Field == PivotTable.Values ? t.MoveValue(d.Item, d.To) : t.MoveItem(d.Field, d.Item, d.To), "Edit.PivotMove");
        SelectPivotLabel(d.Table.Key, d.Rows, d.Field, d.Item, d.To);
    }

    /// <summary>The label that was dragged is still the active cell at its new place.</summary>
    private void SelectPivotLabel(int key, bool rows, int field, int item, int to)
    {
        if (field == PivotTable.Values || _book!.PivotReport(key) is not { } r) return;
        _ = to;
        var a = Selection!.Active;
        for (var i = rows ? r.Body.Top : r.Body.Left; i <= (rows ? r.Body.Bottom : r.Body.Right); i++)
        {
            var c = rows ? new CellRef(i, a.Column) : new CellRef(a.Row, i);
            if (Sheet!.PivotCellAt(c.Row, c.Column) is not { Kind: PivotCellKind.RowItem or PivotCellKind.ColumnItem, IsTotal: false } x || x.Field != field || x.Item != item) continue;
            Selection.Select(c);
            return;
        }
    }

    // ───────────── typing ─────────────

    /// <summary>Numbers of a report cannot be typed over: said before anybody types a whole number.</summary>
    private bool RefusesPivotEdit(Worksheet sheet, CellRef cell)
    {
        if (PivotAt(sheet, cell) is null || sheet.PivotCellAt(cell.Row, cell.Column) is not { Kind: PivotCellKind.Value or PivotCellKind.Empty }) return false;
        Say("pivot.no.CellNotEditable");
        return true;
    }

    /// <summary>A cell of a report clicked while a formula is typed: GETPIVOTDATA, which finds the value wherever the report puts it later.</summary>
    private string? PivotReference(Worksheet sheet, CellRange range, Worksheet from) =>
        !range.IsSingle || !PivotMemory.WritesPivotFormulas || PivotAt(sheet, range.TopLeft) is null ? null : _book!.PivotFormula(sheet, range.Top, range.Left, from);

    /// <summary>Empty reports get a frame that says what to do; after every change of a report and every other sheet.</summary>
    private void UpdateEmptyReports()
    {
        List<(CellRange, string, string)> found = [];
        if (Sheet is { Pivots.Count: > 0, State: LoadState.Ready } sheet)
            foreach (var area in sheet.Pivots)
                if (sheet.PivotAt(area.Range.Top, area.Range.Left) is { RowFields.Count: 0, ColumnFields.Count: 0, PageFields.Count: 0, ValueFields.Count: 0 } t) found.Add((area.Range, t.Name, _l["pivot.empty"]));
        if (found.Count == 0 && _surface.EmptyReports.Count == 0) return;
        _surface.EmptyReports = found;
        _surface.InvalidateOver();
    }

    private void PivotsAfter(WorkbookChangedEventArgs e)
    {
        if (!_book!.Sheets.Any(static s => s.Pivots.Count > 0) && _surface.EmptyReports.Count == 0) return;
        UpdateEmptyReports();
        LookAtSources(e);
    }
}
