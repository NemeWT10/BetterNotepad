using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using BetterNotepad.Office;
using BetterNotepad.Sheet.Wpf.Editing;
using BetterNotepad.Sheet.Wpf.Selecting;

namespace BetterNotepad.Sheet.Wpf;

public enum FillDirection { Down, Right, Up, Left }

/// <summary>What the user can do with the selection: every method is one step of undo and says why when something is not possible.</summary>
public sealed partial class WorkbookView
{
    private (Worksheet Sheet, CellRange Range)? _painter;
    private bool _painterStays;

    private WorkbookEditor Editor => _book!.Editor;

    /// <summary>The selected ranges as edits take them.</summary>
    private Seq<CellRange> Selected => SelectionModel.Disjoint(Selection!.Ranges).ToArray();

    /// <summary>The same without rows a filter hides: they are not meant when something is typed, cleared or formatted. Whole columns stay whole.</summary>
    private Seq<CellRange> SelectedShown => SelectionModel.Disjoint(Selection!.Ranges).SelectMany(r => SelectionModel.IsWholeColumns(r) ? [r] : WorkbookEditor.Shown(Sheet!, r)).ToArray();

    // ───────────── undo ─────────────

    public bool CanUndo => (_book?.Editor.CanUndo == true || _text is { Waits: true }) && !_readOnly;
    public bool CanRedo => _book?.Editor.CanRedo == true && !_readOnly;

    public void Undo()
    {
        if (IsEditing)
        {
            ActiveBox.Undo();
            return;
        }
        FlushText();
        if (CanUndo) Try(() => Editor.Undo(), cells: false);
    }

    public void Redo()
    {
        if (IsEditing)
        {
            ActiveBox.Redo();
            return;
        }
        FlushText();
        if (!CanRedo) return;
        _redoing = true;
        try
        {
            Try(() => Editor.Redo(), cells: false);
        }
        finally
        {
            _redoing = false;
        }
    }

    /// <summary>Formulas are computed after every change, or only when asked for (F9).</summary>
    public void SetManualCalculation(bool on)
    {
        if (_book is not null && _book.ManualCalculation != on) Try(() => Editor.SetManualCalculation(on));
    }

    public void Recalculate()
    {
        if (_book is not null) Try(() => Editor.RecalculateAll(), cells: false);
    }

    // ───────────── content ─────────────

    public void ClearSelected(ClearParts parts) => Try(() => Editor.Clear(Sheet!, SelectionModel.Disjoint(Selection!.Ranges).SelectMany(r => WorkbookEditor.Shown(Sheet!, r)).ToArray(), parts));

    /// <summary>Fills the selection from its first row or column (one row or column: from the neighbour).</summary>
    /// <summary>Goes on in the active column the way its filled cells were made from the cells beside them.</summary>
    public void FillByExample()
    {
        IReadOnlyList<CellRef> filled = [];
        if (!Try(() => filled = Editor.FillByExample(Sheet!, Selection!.Active))) return;
        if (filled.Count == 0) Say("error.flash");
        else Message?.Invoke(_l.Count("flash.done", filled.Count), false);
    }

    public void Fill(FillDirection to) => Try(() =>
    {
        using var _ = Editor.Group("Edit.Fill");
        foreach (var r in Selection!.Ranges)
            switch (to)
            {
                case FillDirection.Down: Editor.FillDown(Sheet!, r); break;
                case FillDirection.Right: Editor.FillRight(Sheet!, r); break;
                case FillDirection.Up:
                    var last = r.Rows == 1 ? r.Bottom + 1 : r.Bottom;
                    if (last < CellRef.MaxRows) Editor.Fill(Sheet!, r with { Top = last, Bottom = last }, r with { Bottom = last }, FillMode.Copy);
                    break;
                default:
                    var right = r.Columns == 1 ? r.Right + 1 : r.Right;
                    if (right < CellRef.MaxColumns) Editor.Fill(Sheet!, r with { Left = right, Right = right }, r with { Right = right }, FillMode.Copy);
                    break;
            }
    });

    /// <summary>Goes on with the series in the selection's first cells through the whole selection.</summary>
    public void FillSeries() => Try(() =>
    {
        var r = Selection!.Current;
        var vertical = r.Rows >= r.Columns;
        var filled = 0;
        if (vertical) while (filled < r.Rows && !Sheet!.Value(r.Top + filled, r.Left).IsEmpty) filled++;
        else while (filled < r.Columns && !Sheet!.Value(r.Top, r.Left + filled).IsEmpty) filled++;
        if (filled == 0) return;
        Editor.Fill(Sheet!, vertical ? r with { Bottom = r.Top + filled - 1 } : r with { Right = r.Left + filled - 1 }, r, FillMode.Series);
    });

    /// <summary>Where the fill handle reaches: along the axis the mouse went farther.</summary>
    internal static CellRange FillTarget(CellRange source, CellRef to)
    {
        int down = to.Row > source.Bottom ? to.Row - source.Bottom : to.Row < source.Top ? to.Row - source.Top : 0, right = to.Column > source.Right ? to.Column - source.Right
            : to.Column < source.Left ? to.Column - source.Left : 0;
        if (SelectionModel.IsWholeColumns(source)) down = 0;
        if (SelectionModel.IsWholeRows(source)) right = 0;
        if (Math.Abs(down) >= Math.Abs(right)) return down > 0 ? source with { Bottom = to.Row } : down < 0 ? source with { Top = to.Row } : Inside();
        return right > 0 ? source with { Right = to.Column } : source with { Left = to.Column };

        // dragged back into the source: what is left behind is cleared
        CellRange Inside() => to.Row < source.Bottom && source.Contains(to.Row, to.Column) && source.Rows > 1 ? source with { Bottom = to.Row } : source;
    }

    private void FillRange(CellRange source, CellRange target, bool other)
    {
        var sheet = Sheet!;
        if (source.Contains(target.Bottom, target.Right) && source.Contains(target.Top, target.Left))
        {
            Try(() => Editor.Clear(sheet, new[] { source with { Top = target.Bottom + 1 } }));
            Selection!.Select(target);
            return;
        }
        if (!Try(() => Editor.Fill(sheet, source, target, other ? FillMode.Copy : FillMode.Auto))) return;
        Selection!.Select(target);
        OfferFillChoice(sheet, source, target);
    }

    /// <summary>A double click on the fill handle: down as far as the column beside goes.</summary>
    private void FillDownToNeighbours()
    {
        var r = Selection!.Current;
        var c = _state!.Content;
        var last = -1;
        foreach (var column in new[] { r.Left - 1, r.Right + 1 })
        {
            if (column < 0 || column >= CellRef.MaxColumns || !c.HasContent(r.Bottom + 1, column) || last >= 0) continue;
            for (last = r.Bottom + 1; c.HasContent(last + 1, column); last++) { }
        }
        // or as far as this column is filled already
        if (last < 0 && c.HasContent(r.Bottom + 1, r.Left)) for (last = r.Bottom + 1; c.HasContent(last + 1, r.Left); last++) { }
        if (last > r.Bottom) FillRange(r, r with { Bottom = last }, other: false);
    }

    /// <summary>The small button beside filled cells: copy instead, series, only formats, no formats.</summary>
    private void OfferFillChoice(Worksheet sheet, CellRange source, CellRange target)
    {
        CloseOffer();
        var button = Controls.Kit.Flat(new Controls.IconView("fill.down", 14), null, () => { }, 24, 22);
        button.SetResourceReference(BackgroundProperty, "Brush.Surface");
        var plate = new Border { Child = button, CornerRadius = new CornerRadius(6), BorderThickness = new Thickness(1) };
        plate.SetResourceReference(Border.BackgroundProperty, "Brush.Surface");
        plate.SetResourceReference(Border.BorderBrushProperty, "Brush.BorderStrong");
        var place = _surface.ToDips(_surface.CellRect(new CellRange(target.Bottom, target.Right, target.Bottom, target.Right)));
        Canvas.SetLeft(plate, Math.Min(place.Right + 6, _surface.ActualWidth - 30));
        Canvas.SetTop(plate, Math.Min(place.Bottom + 4, _surface.ActualHeight - 28));
        _overlay.Children.Add(plate);
        _offer = plate;
        var step = Editor.UndoAction;
        button.Click += (_, _) =>
        {
            var menu = new ContextMenu { PlacementTarget = plate, Placement = PlacementMode.Bottom };
            foreach (var (id, mode) in new[] { ("fill.copy", FillMode.Copy), ("fill.series", FillMode.Series), ("fill.formats", FillMode.FormatsOnly), ("fill.noformats", FillMode.WithoutFormats) })
                menu.Items.Add(Item(id, () =>
                {
                    CloseOffer();
                    if (Editor.UndoAction != step) return;
                    Editor.Undo();
                    if (Try(() => Editor.Fill(sheet, source, target, mode))) Selection!.Select(target);
                }));
            Open(menu);
        };
    }

    private Border? _offer;

    private void CloseOffer()
    {
        if (_offer is null) return;
        _overlay.Children.Remove(_offer);
        _offer = null;
    }

    /// <summary>Dragged cells arrive: moved, or copied with Ctrl. Content in the way is only replaced after a question.</summary>
    private async Task DropCells(Worksheet sheet, CellRange from, CellRange to, bool copy)
    {
        if (WholePivot(sheet, from) is { } report)
        {
            PutPivot(report, sheet, to.TopLeft, copy);
            return;
        }
        var busy = false;
        sheet.ForEachCell(to, (in SheetCell c) => busy |= !c.Value.IsEmpty && !from.Contains(c.Row, c.Column));
        if (busy && !await _options.Ask(_l["replaceData"], _l["replaceData.yes"])) return;
        if (Try(() =>
            {
                if (copy) Editor.Copy(sheet, from, sheet, to);
                else Editor.Move(sheet, from, sheet, to.TopLeft);
            })) Selection!.Select(to);
    }

    /// <summary>Today's date or the time as a fixed value.</summary>
    public void InsertNow(bool time)
    {
        var now = DateTime.Now;
        var c = _book!.Culture;
        var value = time ? new TimeSpan(now.Hour, now.Minute, 0).TotalDays : (now.Date - new DateTime(1899, 12, 30)).TotalDays - (_book.Date1904 ? 1462 : 0);
        InsertText(NumberFormats.Get(time ? c.ShortTime : c.ShortDate).Format(value, c, _book.Date1904).Text);
    }

    // ───────────── rows, columns, cells ─────────────

    /// <summary>The selection as whole rows / columns, or null when it is neither.</summary>
    private bool? WholeRows => Selection!.Ranges.All(SelectionModel.IsWholeRows) ? true : Selection.Ranges.All(SelectionModel.IsWholeColumns) ? false : null;

    /// <summary>Ctrl + +: rows, columns, or asks where the cells should go.</summary>
    public void InsertSelected()
    {
        if (_copied is { } && PasteInserting()) return;
        if (WholeRows is { } rows) InsertLines(rows);
        else AskWhere("insert", ("insert.right", () => ShiftCells(insert: true, vertical: false)), ("insert.down", () => ShiftCells(insert: true, vertical: true)),
            ("insert.row", () => InsertLines(true)), ("insert.column", () => InsertLines(false)));
    }

    public void DeleteSelected()
    {
        if (WholeRows is { } rows) DeleteLines(rows);
        else AskWhere("delete", ("delete.left", () => ShiftCells(insert: false, vertical: false)), ("delete.up", () => ShiftCells(insert: false, vertical: true)),
            ("insert.row", () => DeleteLines(true)), ("insert.column", () => DeleteLines(false)));
    }

    /// <summary>As many rows (columns) as are selected, before them.</summary>
    public void InsertLines(bool rows) => Try(() =>
    {
        using var _ = Editor.Group(rows ? "Edit.InsertRows" : "Edit.InsertColumns");
        foreach (var (first, last) in Enumerable.Reverse(Lines(rows)))
            if (rows) Editor.InsertRows(Sheet!, first, last - first + 1);
            else Editor.InsertColumns(Sheet!, first, last - first + 1);
    });

    public void DeleteLines(bool rows)
    {
        if (!Try(() =>
            {
                using var _ = Editor.Group(rows ? "Edit.DeleteRows" : "Edit.DeleteColumns");
                foreach (var (first, last) in Enumerable.Reverse(Lines(rows, shown: rows)))
                    if (rows) Editor.DeleteRows(Sheet!, first, last - first + 1);
                    else Editor.DeleteColumns(Sheet!, first, last - first + 1);
            })) return;
        Selection!.Select(Selection.Current, Selection.Active);
    }

    public void ShiftCells(bool insert, bool vertical)
    {
        if (Selection!.Ranges.Count > 1)
        {
            Say("error.multi");
            return;
        }
        var (sheet, range) = (Sheet!, Selection.Current);
        var torn = _readOnly ? default : WorkbookEditor.TornMerges(sheet, range, insert, vertical);
        if (torn.Count == 0) Try(Shift);
        else _ = UnmergeFirstAsync();

        void Shift()
        {
            if (insert) Editor.InsertCells(sheet, range, vertical);
            else Editor.DeleteCells(sheet, range, vertical);
        }

        async Task UnmergeFirstAsync()
        {
            if (!await _options.Ask(_l.Format("unmergeFirst", torn[0]), _l["unmergeFirst.yes"]) || !ReferenceEquals(Sheet, sheet)) return;
            Try(() =>
            {
                using var _ = Editor.Group(insert ? "Edit.InsertCells" : "Edit.DeleteCells");
                foreach (var m in torn) Editor.Unmerge(sheet, m);
                Shift();
            });
        }
    }

    /// <summary>The rows (columns) the selection touches, without gaps doubled, in order.</summary>
    private List<(int First, int Last)> Lines(bool rows, bool shown = false)
    {
        List<(int First, int Last)> lines = [];
        foreach (var r in Selection!.Ranges.SelectMany(r => shown ? WorkbookEditor.Shown(Sheet!, r) : [r]).OrderBy(r => rows ? r.Top : r.Left))
        {
            var (a, b) = rows ? (r.Top, r.Bottom) : (r.Left, r.Right);
            if (lines.Count > 0 && a <= lines[^1].Last + 1) lines[^1] = lines[^1] with { Last = Math.Max(lines[^1].Last, b) };
            else lines.Add((a, b));
        }
        return lines;
    }

    private void AskWhere(string title, params (string Id, Action Do)[] choices)
    {
        var place = _surface.ToDips(_surface.CellRect(new CellRange(Selection!.Active)));
        var menu = new ContextMenu { PlacementTarget = _surface, Placement = PlacementMode.Bottom, PlacementRectangle = place };
        System.Windows.Automation.AutomationProperties.SetName(menu, _l[title]);
        foreach (var (id, act) in choices) menu.Items.Add(Item(id, act));
        Open(menu);
        if (menu.Items[0] is MenuItem first) first.Focus();
    }

    public void HideSelected(bool rows, bool hide) => Try(() =>
    {
        using var _ = Editor.Group(rows ? hide ? "Edit.HideRows" : "Edit.ShowRows" : hide ? "Edit.HideColumns" : "Edit.ShowColumns");
        foreach (var (first, last) in Lines(rows))
            if (rows) Editor.SetRowsHidden(Sheet!, first, last, hide);
            else Editor.SetColumnsHidden(Sheet!, first, last, hide);
    });

    /// <summary>One level deeper (1) or up (-1) in the outline.</summary>
    public void GroupSelected(int by)
    {
        var rows = WholeRows ?? Selection!.Current.Rows <= Selection.Current.Columns || Selection!.Current.Columns == 1;
        Try(() =>
        {
            using var _ = Editor.Group(by > 0 ? "Edit.Group" : "Edit.Ungroup");
            foreach (var (first, last) in Lines(rows))
                if (rows) Editor.GroupRows(Sheet!, first, last, by);
                else Editor.GroupColumns(Sheet!, first, last, by);
        });
    }

    /// <summary>Points; null = back to following the content.</summary>
    public void SetRowHeight(double? points) => Try(() =>
    {
        using var _ = Editor.Group("Edit.RowHeight");
        foreach (var (first, last) in Lines(true))
            if (points is { } p) Editor.SetRowHeight(Sheet!, first, last, p);
            else Editor.FitRows(Sheet!, first, last);
    });

    /// <summary>Characters, as Excel counts; null = as wide as the content.</summary>
    public void SetColumnWidth(double? characters) => Try(() =>
    {
        using var _ = Editor.Group("Edit.ColumnWidth");
        foreach (var (first, last) in Lines(false))
            if (characters is { } c) Editor.SetColumnWidth(Sheet!, first, last, c);
            else Editor.FitColumns(Sheet!, first, last);
    });

    // ───────────── formats ─────────────

    /// <summary>Changes the format of all selected cells.</summary>
    public void SetFormat(Func<CellStyle, CellStyle> change, string action = "Edit.Format") => Try(() => Editor.SetFormat(Sheet!, SelectedShown, change, action));

    /// <summary>The simple switches: "bold", "italic", "underline", "strike", "wrap", "outline" (a line around).</summary>
    public void Format(string what) => Try(() =>
    {
        var (s, r, a) = (Sheet!, SelectedShown, Selection!.Active);
        switch (what)
        {
            case "bold": Editor.ToggleBold(s, r, a); break;
            case "italic": Editor.ToggleItalic(s, r, a); break;
            case "underline": Editor.ToggleUnderline(s, r, a); break;
            case "strike": Editor.ToggleStrike(s, r, a); break;
            case "wrap": Editor.ToggleWrap(s, r, a); break;
            case "outline": Editor.SetBorders(s, r, BorderEdges.Outline, new BorderLine(LineKind.Thin, SheetColor.Auto)); break;
        }
    });

    public void SetBorders(BorderEdges edges, BorderLine line) => Try(() => Editor.SetBorders(Sheet!, SelectedShown, edges, line));

    public void SetNumberFormat(string code) => Try(() => Editor.SetNumberFormat(Sheet!, SelectedShown, code));

    /// <summary>Ctrl + Shift + ` 1 2 3 4 5 6: general, number, time, date, money, percent, scientific.</summary>
    private void NumberFormatKey(int key) => Try(() =>
    {
        var (s, r) = (Sheet!, SelectedShown);
        var c = _book!.Culture;
        switch (key)
        {
            case 0: Editor.SetNumberFormat(s, r, "General"); break;
            case 1: Editor.SetNumberFormat(s, r, "#,##0.00"); break;
            case 2: Editor.SetNumberFormat(s, r, 20); break;
            case 3: Editor.SetNumberFormat(s, r, 14); break;
            case 4: Editor.SetNumberFormat(s, r, c.CurrencyBehind ? $"#,##0.00\\ \"{c.Currency}\"" : $"\"{c.Currency}\"#,##0.00"); break;
            case 5: Editor.SetNumberFormat(s, r, "0%"); break;
            default: Editor.SetNumberFormat(s, r, "0.00E+00"); break;
        }
    });

    public void ChangeDecimals(int by) => Try(() => Editor.ChangeDecimals(Sheet!, SelectedShown, Selection!.Active, by));

    public void Merge(bool center, bool across = false) => _ = MergeAsync(center, across);

    private async Task MergeAsync(bool center, bool across)
    {
        if (_state is null) return;
        var r = Selection!.Current;
        if (center && !across && _state.Content.MergesIn(r).Any())
        {
            Try(() => Editor.Unmerge(Sheet!, r));
            return;
        }
        var filled = 0;
        Sheet!.ForEachCell(r, (in SheetCell c) => filled += c.Value.IsEmpty ? 0 : 1);
        if (!across && filled > 1 && !await _options.Ask(_l["mergeLoses"], _l["ok"])) return;
        if (Try(() => Editor.Merge(Sheet!, r, center, across))) Selection!.Select(r);
    }

    public void Unmerge() => Try(() =>
    {
        using var _ = Editor.Group("Edit.Unmerge");
        foreach (var r in Selection!.Ranges) Editor.Unmerge(Sheet!, r);
    });

    /// <summary>The format painter waits for the cells to paint; pressed again it stops. <paramref name="stays"/>: until Esc.</summary>
    public bool IsPainting => _painter is not null;

    public void StartPainter(bool stays = false)
    {
        if (_painter is not null)
        {
            StopPainter();
            return;
        }
        if (_state is null || _readOnly) return;
        _painter = (Sheet!, Selection!.Current);
        _painterStays = stays;
        _surface.Copied = [Selection.Current];
        SelectionChanged?.Invoke();
    }

    public void StopPainter()
    {
        _painter = null;
        ShowCopied();
        SelectionChanged?.Invoke();
    }

    private void PaintFormat()
    {
        if (_painter is not { } p) return;
        var target = Selection!.Current;
        if (target.IsSingle || target == _state!.Content.MergeAt(target.Top, target.Left)) target = new CellRange(target.Top, target.Left,
            Math.Min(CellRef.MaxRows - 1, target.Top + p.Range.Rows - 1), Math.Min(CellRef.MaxColumns - 1, target.Left + p.Range.Columns - 1));
        Try(() => Editor.Copy(p.Sheet, p.Range, Sheet!, target, PasteParts.Formats | PasteParts.Merges | PasteParts.Rules));
        if (!_painterStays) StopPainter();
    }

    // ───────────── sums ─────────────

    /// <summary>
    /// Alt + =. One cell: a formula over the numbers above (or on the left) to confirm. A range: results in the empty row below or the
    /// empty column beside it, at once.
    /// </summary>
    /// <param name="function">English name: SUM, AVERAGE, COUNT, MAX, MIN.</param>
    public void AutoSum(string function = "SUM")
    {
        if (_state is not { } s || IsEditing) return;
        var name = Formulas.FunctionCatalog.Find(function)?.NameIn(Locale.Polish) ?? function;
        var sel = s.Selection;
        if (sel.IsSingleCell)
        {
            var at = sel.Active;
            var range = NumbersBeside(s.Content.Sheet, at);
            var address = range is { } r ? FormulaAssist.Write(r, null) : "";
            if (!BeginEdit("=" + name + "(" + address + ")")) return;
            var start = name.Length + 2;
            ActiveBox.Select(start, address.Length);
            if (range is { } p) _edit!.Point = (start, address.Length, s.Content.Sheet, p.TopLeft, new CellRef(p.Bottom, p.Right), false, false);
            UpdateMarks();
            return;
        }
        Try(() =>
        {
            using var _ = Editor.Group("Edit.AutoSum");
            var sheet = s.Content.Sheet;
            foreach (var r in sel.Ranges)
            {
                var used = r with { Bottom = Math.Min(r.Bottom, (UsedArea?.Bottom ?? r.Top) + 1), Right = Math.Min(r.Right, (UsedArea?.Right ?? r.Left) + 1) };
                bool RowEmpty(int row) => Enumerable.Range(used.Left, used.Columns).All(c => sheet.Value(row, c).IsEmpty);
                bool ColumnEmpty(int column) => Enumerable.Range(used.Top, used.Rows).All(x => sheet.Value(x, column).IsEmpty);
                bool lastRow = used.Rows > 1 && RowEmpty(used.Bottom), lastColumn = used.Columns > 1 && ColumnEmpty(used.Right);
                if (used.Rows == 1 && !lastColumn) { Put(used.Top, used.Right + 1, used); continue; }
                if (lastColumn)
                    for (var row = used.Top; row <= used.Bottom - (lastRow ? 1 : 0); row++) Put(row, used.Right, new CellRange(row, used.Left, row, used.Right - 1));
                if (!lastColumn || lastRow)
                {
                    var into = lastRow ? used.Bottom : used.Bottom + 1;
                    for (var c = used.Left; c <= used.Right; c++) Put(into, c, new CellRange(used.Top, c, into - 1, c));
                }
            }

            void Put(int row, int column, CellRange over)
            {
                if (row < CellRef.MaxRows && column < CellRef.MaxColumns) Editor.SetFormula(sheet, row, column, $"{function}({over})");
            }
        });
    }

    /// <summary>The unbroken numbers above a cell, or else on its left.</summary>
    internal static CellRange? NumbersBeside(Worksheet s, CellRef c)
    {
        bool Number(int row, int column) => s.Value(row, column).Kind == ValueKind.Number;
        var skip = c.Row > 1 && s.Value(c.Row - 1, c.Column).IsEmpty ? 1 : 0; // one empty row between is fine
        var bottom = c.Row - 1 - skip;
        if (bottom >= 0 && Number(bottom, c.Column))
        {
            var top = bottom;
            while (top > 0 && Number(top - 1, c.Column)) top--;
            return new CellRange(top, c.Column, c.Row - 1, c.Column);
        }
        if (c.Column == 0 || !Number(c.Row, c.Column - 1)) return null;
        var left = c.Column - 1;
        while (left > 0 && Number(c.Row, left - 1)) left--;
        return new CellRange(c.Row, left, c.Row, c.Column - 1);
    }

    // ───────────── sorting and filters ─────────────

    /// <summary>Sorts the block around the active cell (or the selected cells) by the active cell's column.</summary>
    public void Sort(bool descending)
    {
        if (_state is null) return;
        var a = Selection!.Active;
        var range = Selection.IsSingleCell ? Sheet!.TableAt(a.Row, a.Column)?.Range ?? WorkbookEditor.CurrentRegion(Sheet!, a.Row, a.Column) : Selection.Current;
        SortCells(range, [new SortKey(a.Column, descending)]);
    }

    public void ToggleFilter()
    {
        if (Try(() => Editor.ToggleFilter(Sheet!, Selection!.Current))) WarnOfMergedFilter();
    }

    public void ClearFilter()
    {
        var a = Selection!.Active;
        Try(() => Editor.ClearFilter(Sheet!, Sheet!.TableAt(a.Row, a.Column) is { Filter: not null } t ? t : null));
    }

    public void ReapplyFilter()
    {
        var a = Selection!.Active;
        Try(() => Editor.ReapplyFilter(Sheet!, Sheet!.TableAt(a.Row, a.Column) is { Filter: not null } t ? t : null));
    }

    // ───────────── view of the sheet ─────────────

    /// <summary>Formulas instead of their results (Ctrl + `).</summary>
    public bool ShowsFormulas
    {
        get => Sheet?.View.Formulas == true;
        set => ChangeView(v => v with { Formulas = value });
    }

    public bool ShowsGridLines
    {
        get => Sheet?.View.GridLines != false;
        set => ChangeView(v => v with { GridLines = value });
    }

    public bool ShowsHeadings
    {
        get => Sheet?.View.Headings != false;
        set => ChangeView(v => v with { Headings = value });
    }

    private void ChangeView(Func<SheetView, SheetView> change) => Try(() => Editor.SetView(Sheet!, change(Sheet!.View)));

    /// <summary>Keeps everything above and left of the active cell in place.</summary>
    public void FreezePanes()
    {
        var l = _surface.Layout;
        var a = Selection!.Active;
        var top = new CellRef(l.MainRows.FirstVisible, l.MainColumns.FirstVisible);
        int rows = a.Row > top.Row && a.Row <= l.MainRows.LastVisible ? a.Row - top.Row : 0, columns = a.Column > top.Column && a.Column <= l.MainColumns.LastVisible ? a.Column - top.Column : 0;
        if (rows == 0 && columns == 0) (rows, columns) = (Math.Max(1, l.Rows.VisibleCount(l.MainRows.FirstVisible, l.MainRows.LastVisible) / 2),
            Math.Max(1, l.Columns.VisibleCount(l.MainColumns.FirstVisible, l.MainColumns.LastVisible) / 2));
        Freeze(rows, columns, top);
    }

    public void FreezeFirst(bool row) => Freeze(row ? 1 : 0, row ? 0 : 1, row ? new CellRef(_surface.Layout.MainRows.FirstVisible, 0) : new CellRef(0, _surface.Layout.MainColumns.FirstVisible));

    public void Unfreeze() => Freeze(0, 0, default);

    public bool IsFrozen => Sheet?.View.Pane is { State: PaneState.Frozen };

    private void Freeze(int rows, int columns, CellRef top)
    {
        if (rows == 0 && columns == 0 && Sheet!.View.Pane is null) return;
        Try(() => Editor.Freeze(Sheet!, rows, columns, top));
    }

    private void MoveSplit(bool vertical)
    {
        var l = _surface.Layout;
        var px = (vertical ? _dragAt.X - l.HeadingWidth : _dragAt.Y - l.HeadingHeight) / _surface.Scale;
        if (Sheet!.View.Pane is not { State: PaneState.Split } p) return;
        var twips = px < 20 ? 0 : px * 72 / 96 * 20;
        var next = vertical ? p with { SplitX = twips } : p with { SplitY = twips };
        ChangeView(v => v with { Pane = next is { SplitX: <= 0, SplitY: <= 0 } ? null : next });
    }

    // ───────────── drawings ─────────────

    public void DeleteObject(SheetDrawing item)
    {
        if (_text is not null)
        {
            LeaveText();
            item = _surface.SelectedObject ?? item;
        }
        if (Refuses(item) || !Try(() =>
        {
            if (Pivoting.SlicerArt.Is(item)) Editor.DeleteSlicer(Sheet!, item.Name);
            else Editor.DeleteDrawing(Sheet!, item);
        })) return;
        _surface.SelectedObject = null;
        AfterSelection();
    }

    public void SelectDrawing(SheetDrawing d) => SelectObject(d);

    /// <summary>Puts a picture beside the active cell, in its own size but no larger than the view; it is selected then.</summary>
    /// <param name="pixelWidth">Size in pixels at 96 dpi.</param>
    public void InsertPicture(byte[] data, string extension, double pixelWidth, double pixelHeight)
    {
        if (_state is null || Refuses()) return;
        var k = Math.Min(1, Math.Min(_surface.ActualWidth * 0.8 / Math.Max(1, pixelWidth * Zoom), _surface.ActualHeight * 0.8 / Math.Max(1, pixelHeight * Zoom)));
        var a = Selection!.Active;
        SheetDrawing? made = null;
        if (Try(() => made = Editor.AddPicture(Sheet!, data, extension, new AnchorPoint(a.Column, 0, a.Row, 0), (long)(pixelWidth * k * Units.EmuPerPixel),
            (long)(pixelHeight * k * Units.EmuPerPixel))) && made is not null) SelectObject(made);
    }
}
