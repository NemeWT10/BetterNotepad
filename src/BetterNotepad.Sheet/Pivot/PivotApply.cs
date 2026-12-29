using BetterNotepad.Sheet.Editing;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Sheet;

/// <summary>The list of a sheet's pivot tables was exchanged; formulas asking for their data are computed again.</summary>
internal sealed class PivotsChange(Worksheet sheet, Seq<PivotArea> other, CellRange range, long bytes) : Change(sheet, ChangeKind.Pivots | ChangeKind.Tables)
{
    private Seq<PivotArea> _other = other;

    public override CellRange Range => range;

    /// <summary>With the data only this step still holds.</summary>
    public override long Bytes => 200 + bytes;

    public override void Swap(bool undo) => (_other, Sheet!.Pivots) = (Sheet!.Pivots, _other);
}

/// <summary>Puts reports on their sheets: computes them, looks for room, writes the cells and keeps what the user formatted.</summary>
public sealed partial class WorkbookEditor
{
    private void ChangePivots(Worksheet s, Seq<PivotArea> next, CellRange range, long bytes = 0)
    {
        // slicers of the file name their tables by sheet and name: they are read while these are still true
        _ = _book.SlicerFilters.Count + _book.TimelineFilters.Count;
        _open!.Changes.Add(new PivotsChange(s, s.Pivots, range, bytes));
        s.Pivots = next;
    }

    /// <summary>The place of a pivot table in its sheet's list. Its definition has to be readable, and the sheet has to allow it.</summary>
    private (Worksheet Sheet, int Index, PivotState State) Find(PivotTable table)
    {
        foreach (var s in _book.Sheets)
            for (var i = 0; i < s.Pivots.Count; i++)
                if (s.Pivots[i].State?.Value is { } state && state.Table.Key == table.Key)
                {
                    Allow(s);
                    return (s, i, state);
                }
        throw new PivotException(PivotRefusal.Damaged, name: table.Name);
    }

    private static void Allow(Worksheet s)
    {
        if (s.Protection is { Enabled: true, PivotTables: false }) throw new PivotException(PivotRefusal.SheetProtected, name: s.Name);
    }

    /// <summary>Sheets that may hold pivot tables are read, for operations that go through all of them.</summary>
    internal void LoadPivotSheets()
    {
        foreach (var s in _book.Sheets)
            if (s.State != LoadState.Ready && s.Part is { } part && _book.Package.RelsOf(part).Any(r => r.Kind is "pivotTable" or "slicer" or "timeline")) s.WaitLoaded();
    }

    /// <summary>
    /// Computes a pivot table and writes it at its place (or at <paramref name="corner"/>, the corner of the table below its page filters).
    /// Part of an open step. Gives the table with its items as they are now.
    /// </summary>
    private PivotTable Write(Worksheet s, int index, PivotTable table, CellRef? corner = null, long bytes = 0)
    {
        s.WaitLoaded();
        _book.SlicersTouched = true;
        var old = s.Pivots[index];
        var before = old.State?.Value;
        CheckCalculatedItems(table, [.. ((IEnumerable<PivotCalculatedItem>)table.Cache.CalculatedItems).Select(c => c.Field).Distinct()]);
        var result = PivotEngine.Compute(table, PivotsToday);
        var grid = PivotGrid.Of(result);
        var lines = result.Lines;
        var oldTable = old.Range with { Top = old.Range.Top + old.PageRows };
        var at = corner ?? oldTable.TopLeft;
        // the page filters and an empty row need room above
        var above = lines.PageRows > 0 ? lines.PageRows + 1 : 0;
        if (at.Row < above) at = at with { Row = above };
        var range = new CellRange(at.Row - above, at.Column, at.Row + grid.Height - 1, at.Column + grid.Width - 1);
        if (range.Bottom >= CellRef.MaxRows || Math.Max(range.Right, at.Column + lines.PageColumns * 3 - 2) >= CellRef.MaxColumns) throw new PivotException(PivotRefusal.OutOfSheet, name: table.Name);
        var pages = lines.PageRows == 0 ? (CellRange?)null : new CellRange(range.Top, at.Column, range.Top + lines.PageRows - 1, at.Column + Math.Max(1, lines.PageColumns) * 3 - 2);
        var empty = grid.Cells.Length == PivotGrid.EmptyRows * PivotGrid.EmptyColumns && table.RowFields.Count + table.ColumnFields.Count + table.ValueFields.Count == 0;
        CheckRoom(s, index, new CellRange(at.Row, at.Column, range.Bottom, range.Right), pages, old, before, empty);

        var own = before is null || !table.Options.KeepFormats ? null : PivotFormats.Of(s, oldTable, old.Range, before);
        if (before is not null) ClearReport(s, old, before);
        Vacate(s, new CellRange(at.Row, at.Column, range.Bottom, range.Right));
        if (pages is { } head) Vacate(s, head);
        var styles = new Dictionary<(string?, int?, CellAlignment, bool), int>();
        for (var r = 0; r < grid.Height; r++)
            for (var c = 0; c < grid.Width; c++)
                if (grid.Cells[r, c] is { Exists: true } or { Center: true } or { Left: true }) Fill(at.Row + r, at.Column + c, grid.Cells[r, c]);
        foreach (var (r, c, cell) in grid.Pages) Fill(range.Top + r, at.Column + c, cell);
        if (grid.Merges.Count > 0) SetMerges(s, Join(s.Merges, grid.Merges.Select(m => new CellRange(m.Top + at.Row, m.Left + at.Column, m.Bottom + at.Row, m.Right + at.Column))));
        // a new instance even when nothing in it changed: the data may be new, and the writer looks at the instance
        var next = WithRules(s, result.Table with { }, lines, new CellRef(at.Row + lines.HeaderRows, at.Column + lines.LabelColumns));
        var state = new PivotState(next, lines);
        own?.Restore(this, s, new CellRange(at.Row, at.Column, range.Bottom, range.Right), range, state);
        var area = old with { Name = next.Name, Range = range, PageRows = above, Layout = PivotLines.Look(next, lines), State = new Lazy<PivotState?>(state) };
        _ = area.State!.Value;
        ChangePivots(s, s.Pivots.SetAt(index, area), old.Range.Union(range), bytes);
        if (table.Options.FitColumns && !empty) FitPivotColumns(s, range);
        UpdatePivotCharts(s.Name, old.Name, s, area, state);
        return next;

        void Fill(int row, int column, in PivotGridCell c)
        {
            var key = (c.Format, c.FormatId, c.Alignment, c.Button);
            if (!styles.TryGetValue(key, out var style)) styles[key] = style = _book.Styles.Add(PivotStyleOf(c));
            Put(s, row, CellOf(s, column, style, c.Value));
        }
    }

    /// <summary>Conditional formats that belong to a part of the report go where that part is now; without any cell they are gone, as their part is.</summary>
    private PivotTable WithRules(Worksheet s, PivotTable t, PivotLines lines, CellRef body)
    {
        foreach (var m in ((IEnumerable<PivotMark>)t.Marks).Where(m => m.List == "x:conditionalFormats").ToArray())
        {
            var i = s.Rules.IndexOf(r => r.Pivot && r.Priority == m.Priority);
            if (i >= 0)
            {
                var cells = t.ValueFields.Count == 0 || m.Write(t) is null ? default : m.Cells(t, lines, body);
                if (cells.Count > 0)
                {
                    if (cells != s.Rules[i].Ranges) SetRules(s, s.Rules.SetAt(i, s.Rules[i] with { Ranges = cells }));
                    continue;
                }
                SetRules(s, s.Rules.RemoveAt(i));
            }
            t = t with { Marks = t.Marks.Where(x => !ReferenceEquals(x, m)) };
        }
        return t;
    }

    /// <summary>For the parts of a report that are filled in after the cells.</summary>
    internal void PutCell(Worksheet s, int row, in Cell cell) => Put(s, row, cell);

    private CellStyle PivotStyleOf(in PivotGridCell c)
    {
        var plain = _book.Styles[0];
        var style = plain with { Alignment = c.Alignment, PivotButton = c.Button };
        return c.Format is null ? style : PivotFormats.With(style, c.Format, c.FormatId);
    }

    /// <summary>Takes the cells of a report away, with their formats and merged labels.</summary>
    private void ClearReport(Worksheet s, PivotArea area, PivotState? state)
    {
        var range = area.Range;
        // page filters next to each other reach over the table's right edge
        if (state is { Lines.PageColumns: > 1 }) range = range with { Right = Math.Max(range.Right, range.Left + state.Lines.PageColumns * 3 - 2) };
        var places = new List<(int Row, int Column)>();
        for (var row = s.Store.NextRow(range.Top); row >= 0 && row <= range.Bottom; row = s.Store.NextRow(row + 1))
            foreach (var c in s.Store.Row(row))
                if (c.Column >= range.Left && c.Column <= range.Right && (area.Range.Contains(row, c.Column) || row < area.Range.Top + area.PageRows - 1)) places.Add((row, c.Column));
        foreach (var (row, column) in places) Remove(s, row, column);
        if (s.Merges.IndexOf(m => m.Intersects(area.Range)) >= 0) SetMerges(s, s.Merges.Where(m => !m.Intersects(area.Range)));
    }

    private void Vacate(Worksheet s, CellRange range)
    {
        var places = new List<(int Row, int Column)>();
        s.ForEachCell(range, (in SheetCell c) => places.Add((c.Row, c.Column)));
        foreach (var (row, column) in places) Remove(s, row, column);
    }

    /// <summary>What a report must not lie over; its own cells do not count.</summary>
    private void CheckRoom(Worksheet s, int index, CellRange table, CellRange? pages, PivotArea old, PivotState? before, bool empty)
    {
        var areas = pages is { } p ? (CellRange[])[table, p] : [table];
        for (var i = 0; i < s.Pivots.Count; i++)
            if (i != index && Array.Exists(areas, a => a.Intersects(s.Pivots[i].Range))) throw new PivotException(PivotRefusal.CoversPivot, s.Pivots[i].Range, s.Pivots[i].Name);
        foreach (var t in s.Tables)
            if (Array.Exists(areas, a => a.Intersects(t.Range))) throw new PivotException(PivotRefusal.CoversTable, t.Range, t.Name);
        foreach (var m in s.Merges)
            if (!(before is not null && Covers(old.Range, m)) && Array.Exists(areas, a => a.Intersects(m))) throw new PivotException(PivotRefusal.CoversMerged, m);
        if (empty) return;
        foreach (var a in s.Arrays)
            if (Array.Exists(areas, x => x.Intersects(a) && !Covers(x, a))) throw new PivotException(PivotRefusal.CoversArray, a);
        if (PivotsMayCover) return;
        CellRange? found = null;
        foreach (var a in areas)
            s.ForEachCell(a, (in SheetCell c) =>
            {
                if ((before is not null && old.Range.Contains(c.Row, c.Column)) || (c.Value.IsEmpty && !c.HasFormula)) return;
                var one = new CellRange(c.Row, c.Column, c.Row, c.Column);
                found = found is { } f ? f.Union(one) : one;
            });
        if (found is not null) throw new PivotException(PivotRefusal.CoversCells, found);
    }

    /// <summary>"Autofit column widths on update": every column of the report as wide as its texts.</summary>
    private void FitPivotColumns(Worksheet s, CellRange range)
    {
        if (_book.Measurer is not { } measurer) return;
        s.ResetLook(); // buttons and indents of the new report count
        for (var c = range.Left; c <= range.Right; c++)
        {
            if (s.Column(c) is { Hidden: true }) continue;
            var pixels = measurer.ColumnWidth(s, c, range.Top, range.Bottom);
            if (pixels <= 0) continue;
            var width = WidthFor(pixels);
            SetColumns(s, EachColumn(s.Columns, c, c, i => i with { Width = width, CustomWidth = true, BestFit = true }));
        }
    }
}
