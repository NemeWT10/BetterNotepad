using BetterNotepad.Sheet.Editing;
using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Sheet;

/// <summary>Sizes, visibility and grouping of rows and columns; merging.</summary>
public sealed partial class WorkbookEditor
{
    /// <summary>Width in pixels at 100 %.</summary>
    public void SetColumnPixels(Worksheet s, int first, int last, int pixels) => Edit("Edit.ColumnWidth", s, () =>
    {
        var width = ColumnWidths.ToWidth(Math.Clamp(pixels, 0, ColumnWidths.ToPixels(255.99, _book.DigitWidth)), _book.DigitWidth);
        SetColumns(s, EachColumn(s.Columns, first, last, c => pixels <= 0 ? c with { Hidden = true } : c with { Width = width, CustomWidth = true, BestFit = false, Hidden = false }));
    });

    /// <summary>Width as Excel shows it: characters of the normal font, 0…255.</summary>
    public void SetColumnWidth(Worksheet s, int first, int last, double characters) => SetColumnPixels(s, first, last, ColumnWidths.FromCharacters(characters, _book.DigitWidth));

    /// <summary>The width of all columns without one of their own.</summary>
    public void SetDefaultColumnWidth(Worksheet s, double characters) => Edit("Edit.ColumnWidth", s, () =>
        SetDefaults(s, s.Defaults with { ColumnWidth = ColumnWidths.ToWidth(ColumnWidths.FromCharacters(characters, _book.DigitWidth), _book.DigitWidth) }));

    private void SetDefaults(Worksheet s, SheetDefaults v) => Set(s, ChangeKind.Columns | ChangeKind.Rows, () => s.Defaults, x => { s.Defaults = x; s.ResetGeometry(); }, v);

    /// <summary>Points, 0…409; 0 hides.</summary>
    public void SetRowHeight(Worksheet s, int first, int last, double points) => Edit("Edit.RowHeight", s, () =>
    {
        points = Math.Clamp(points, 0, 409.5);
        for (var row = first; row <= Math.Min(last, LastRow(s, first, last)); row++)
            SetRow(s, row, (ref RowData r) =>
            {
                if (points == 0) r.Flags |= RowFlags.Hidden;
                else
                {
                    r.Height = (float)points;
                    r.Flags = (r.Flags | RowFlags.CustomHeight) & ~(RowFlags.Hidden | RowFlags.Filtered);
                }
            });
        VisibilityChanged();
        if (last == CellRef.MaxRows - 1 && points > 0) SetDefaults(s, s.Defaults with { RowHeight = points, CustomHeight = true });
    });

    /// <summary>For whole columns only rows that exist get an entry.</summary>
    private static int LastRow(Worksheet s, int first, int last) => last < CellRef.MaxRows - 1 ? last : Math.Max(first, s.FormattedRange?.Bottom ?? 0);

    /// <summary>Double click on a header border: as wide as the content needs. Needs <see cref="Workbook.Measurer"/>.</summary>
    public void FitColumns(Worksheet s, int first, int last) => Edit("Edit.FitColumns", s, () =>
    {
        if (_book.Measurer is not { } m || s.UsedRange is not { } used) return;
        for (var c = first; c <= Math.Min(last, used.Right); c++)
        {
            var need = m.ColumnWidth(s, c, 0, used.Bottom);
            if (need <= 0) continue;
            var width = WidthFor(need);
            SetColumns(s, EachColumn(s.Columns, c, c, i => i with { Width = width, CustomWidth = true, BestFit = true, Hidden = false }));
        }
    });

    /// <summary>Rows go back to following their content.</summary>
    public void FitRows(Worksheet s, int first, int last) => Edit("Edit.FitRows", s, () =>
    {
        for (var row = first; row <= LastRow(s, first, last); row++)
        {
            var h = _book.Measurer?.RowHeight(s, row) ?? 0;
            SetRow(s, row, (ref RowData r) =>
            {
                r.Height = (float)h;
                r.Flags &= ~RowFlags.CustomHeight;
            });
        }
    });

    public void SetColumnsHidden(Worksheet s, int first, int last, bool hidden) => Edit(hidden ? "Edit.HideColumns" : "Edit.ShowColumns", s, () =>
        SetColumns(s, EachColumn(s.Columns, first, last, c => c with { Hidden = hidden, Width = !hidden && c.Width == 0 ? null : c.Width })));

    public void SetRowsHidden(Worksheet s, int first, int last, bool hidden) => Edit(hidden ? "Edit.HideRows" : "Edit.ShowRows", s, () =>
    {
        for (var row = first; row <= LastRow(s, first, last); row++)
            if (hidden || s.IsRowHidden(row)) SetRow(s, row, (ref RowData r) => r.Flags = hidden ? r.Flags | RowFlags.Hidden : r.Flags & ~(RowFlags.Hidden | RowFlags.Filtered));
        VisibilityChanged();
    });

    // ───────────── outline ─────────────

    /// <summary>Puts rows one level deeper into the outline, or takes them out (<paramref name="by"/> -1).</summary>
    public void GroupRows(Worksheet s, int first, int last, int by = 1) => Edit(by > 0 ? "Edit.Group" : "Edit.Ungroup", s, () =>
    {
        for (var row = first; row <= last; row++) SetRow(s, row, (ref RowData r) => r.Outline = (byte)Math.Clamp(r.Outline + by, 0, 7));
        OutlineLevels(s);
    });

    public void GroupColumns(Worksheet s, int first, int last, int by = 1) => Edit(by > 0 ? "Edit.Group" : "Edit.Ungroup", s, () =>
    {
        SetColumns(s, EachColumn(s.Columns, first, last, c => c with { Outline = Math.Clamp(c.Outline + by, 0, 7) }));
        OutlineLevels(s);
    });

    private void OutlineLevels(Worksheet s)
    {
        int rows = 0, columns = 0;
        for (var row = s.Store.NextRow(0); row >= 0; row = s.Store.NextRow(row + 1)) rows = Math.Max(rows, s.Store.Properties(row).Outline);
        foreach (var c in s.Columns) columns = Math.Max(columns, c.Outline);
        SetDefaults(s, s.Defaults with { OutlineRows = rows, OutlineColumns = columns });
    }

    /// <summary>Folds or unfolds the group of rows around (or, for its summary row, next to) a row.</summary>
    public void SetRowsCollapsed(Worksheet s, int first, int last, bool collapsed) => Edit(collapsed ? "Edit.Collapse" : "Edit.Expand", s, () =>
    {
        var level = s.RowOutline(first);
        var hiddenBelow = 0; // inside a folded inner group rows stay hidden
        for (var row = first; row <= last; row++)
        {
            var outline = s.RowOutline(row);
            if (hiddenBelow > 0 && outline < hiddenBelow) hiddenBelow = 0;
            var hide = collapsed || hiddenBelow > 0;
            SetRow(s, row, (ref RowData r) => r.Flags = hide ? r.Flags | RowFlags.Hidden : r.Flags & ~RowFlags.Hidden);
            if (!collapsed && s.IsRowCollapsed(s.SummaryBelow ? NextOutside(s, row, outline) : row) && outline > level) hiddenBelow = outline;
        }
        var summary = s.SummaryBelow ? last + 1 : first - 1;
        if (summary is >= 0 and < CellRef.MaxRows) SetRow(s, summary, (ref RowData r) => r.Flags = collapsed ? r.Flags | RowFlags.Collapsed : r.Flags & ~RowFlags.Collapsed);
        VisibilityChanged();
    });

    private static int NextOutside(Worksheet s, int row, int level)
    {
        while (row < CellRef.MaxRows - 1 && s.RowOutline(row) >= level) row++;
        return row;
    }

    public void SetColumnsCollapsed(Worksheet s, int first, int last, bool collapsed) => Edit(collapsed ? "Edit.Collapse" : "Edit.Expand", s, () =>
    {
        SetColumns(s, EachColumn(s.Columns, first, last, c => c with { Hidden = collapsed }));
        var summary = s.SummaryRight ? last + 1 : first - 1;
        if (summary is >= 0 and < CellRef.MaxColumns) SetColumns(s, EachColumn(s.Columns, summary, summary, c => c with { Collapsed = collapsed }));
    });

    // ───────────── merging ─────────────

    /// <summary>
    /// Makes one cell of a range; the first content found stays, the rest is dropped. <paramref name="across"/>: every row on its own.
    /// </summary>
    public void Merge(Worksheet s, CellRange range, bool center = false, bool across = false) => Edit(center ? "Edit.MergeCenter" : "Edit.Merge", s, () =>
    {
        range = Limit(s, range);
        KeepPivots(s, range);
        foreach (var t in s.Tables)
            if (t.Range.Intersects(range)) throw new SheetEditException(EditError.Table);
        foreach (var a in s.Arrays)
            if (a.Intersects(range) && !a.IsSingle) throw new SheetEditException(EditError.ArrayPart);
        // merged cells touched by the range are taken in whole
        for (var grown = true; grown;)
        {
            grown = false;
            foreach (var m in s.Merges)
                if (m.Intersects(range) && range.Union(m) is var u && u != range)
                {
                    range = u;
                    grown = true;
                }
        }
        var merges = ((IEnumerable<CellRange>)s.Merges.Where(m => !m.Intersects(range))).ToList();
        if (across && range.Rows > 1)
            for (var row = range.Top; row <= range.Bottom; row++) One(range with { Top = row, Bottom = row });
        else One(range);
        SetMerges(s, Seq<CellRange>.Of(merges));

        void One(CellRange r)
        {
            if (r.IsSingle) return;
            merges.Add(r);
            (int Row, Cell Cell)? first = null;
            var rest = new List<(int Row, int Column)>();
            for (var row = s.Store.NextRow(r.Top); row >= 0 && row <= r.Bottom; row = s.Store.NextRow(row + 1))
                foreach (var c in s.Store.Row(row))
                {
                    if (c.Column < r.Left || c.Column > r.Right || c.IsPlainBlank) continue;
                    if (first is null) first = (row, c);
                    else rest.Add((row, c.Column));
                }
            foreach (var (row, column) in rest) Empty(s, row, column);
            if (first is { } f && (f.Row != r.Top || f.Cell.Column != r.Left))
            {
                CopyCell(s, f.Cell, f.Row, s, r.Top, r.Left, PasteParts.Formulas | PasteParts.Formats);
                Empty(s, f.Row, f.Cell.Column);
            }
            // all cells take the format of the first one, each keeping the outer borders it has
            var style = s.Style(r.Top, r.Left);
            if (center) style = style with { Alignment = style.Alignment with { Horizontal = HorizontalAlign.Center } };
            for (var row = r.Top; row <= r.Bottom; row++)
                for (var c = r.Left; c <= r.Right; c++) Restyle(s, row, c, x => style with { Border = x.Border });
        }
    });

    /// <summary>
    /// Takes merged cells apart and puts their content into every cell of them, so the range can be sorted and filtered. A formula comes
    /// into all cells as it is (not moved): they all show the same.
    /// </summary>
    public void UnmergeAndFill(Worksheet s, CellRange range) => Edit("Edit.UnmergeAndFill", s, () =>
    {
        var merged = ((IEnumerable<CellRange>)s.Merges).Where(m => m.Intersects(range)).ToArray();
        SetMerges(s, s.Merges.Where(m => !m.Intersects(range)));
        foreach (var m in merged)
        {
            if (!s.Store.TryGet(m.Top, m.Left, out var first)) continue;
            var formula = first.Extra != 0 ? s.FormulaOf(first, m.Top, m.Left) : null;
            for (var row = m.Top; row <= m.Bottom; row++)
                for (var column = m.Left; column <= m.Right; column++)
                {
                    if (row == m.Top && column == m.Left) continue;
                    var cell = first;
                    cell.Column = column;
                    if (formula is not null) cell.Extra = s.Extras.Add(new CellExtra { Formula = formula, Text = s.Extras[first.Extra].Text });
                    Put(s, row, cell);
                }
        }
    });

    /// <summary>Centers the first text of every row over the whole range without merging anything: rows and columns stay free to sort, filter and select.</summary>
    public void CenterAcross(Worksheet s, CellRange range) => Edit("Edit.CenterAcross", s, () =>
    {
        range = Limit(s, range);
        SetMerges(s, s.Merges.Where(m => !m.Intersects(range)));
        for (var row = range.Top; row <= range.Bottom; row++)
            for (var column = range.Left; column <= range.Right; column++) Restyle(s, row, column, x => x with { Alignment = x.Alignment with { Horizontal = HorizontalAlign.CenterContinuous, Indent = 0 } });
    });

    public void Unmerge(Worksheet s, CellRange range) => Edit("Edit.Unmerge", s, () => SetMerges(s, s.Merges.Where(m => !m.Intersects(range))));

    /// <summary>The button: takes merged cells apart when the selection has some, else merges and centers.</summary>
    public void ToggleMergeCenter(Worksheet s, CellRange range)
    {
        if (s.Merges.IndexOf(m => m.Intersects(range)) >= 0) Unmerge(s, range);
        else Merge(s, range, center: true);
    }
}
