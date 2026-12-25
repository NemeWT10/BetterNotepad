using BetterNotepad.Sheet.Editing;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Sheet;

/// <summary>Inserting and deleting rows, columns and cells: everything on all sheets that knows places follows.</summary>
public sealed partial class WorkbookEditor
{
    /// <summary>Empty rows before <paramref name="at"/>; they look like the row above.</summary>
    public void InsertRows(Worksheet s, int at, int count = 1) => Edit("Edit.InsertRows", s, () =>
    {
        _guarded = null;
        if (s.UsedRange is { } used && used.Bottom >= at && used.Bottom + count >= CellRef.MaxRows) throw new SheetEditException(EditError.OutOfSheet);
        Shift(s, StructureShift.OfRows(at, count), new InsertRows(s.Name, at, count));
        if (at == 0) return;
        var above = s.Store.Row(at - 1).ToArray();
        var props = s.Store.Properties(at - 1);
        for (var row = at; row < at + count; row++)
        {
            if (props.StyleId > 0 || props.Has(RowFlags.CustomHeight) || props.Outline > 0)
                SetRow(s, row, (ref RowData r) =>
                {
                    r.StyleId = props.StyleId;
                    r.Outline = props.Outline;
                    if (props.Has(RowFlags.CustomHeight)) (r.Height, r.Flags) = (props.Height, r.Flags | RowFlags.CustomHeight);
                });
            foreach (var c in above)
                if (c.Style != DefaultStyle(s, row, c.Column)) Look(row, c.Column, c.Style);
        }
        FillNewRows(s, new CellRange(at, 0, at + count - 1, CellRef.MaxColumns - 1));

        // only the format: a table has put the headings of new columns there already
        void Look(int row, int column, int style)
        {
            var cell = CellAt(s, row, column);
            cell.Style = style;
            Put(s, row, cell);
        }
    });

    public void DeleteRows(Worksheet s, int at, int count = 1) => Edit("Edit.DeleteRows", s, () =>
    {
        WatchArea(s, new CellRange(at, 0, at + count - 1, CellRef.MaxColumns - 1));
        _guarded = null;
        // a table keeps at least one row under its header: it is only emptied
        foreach (var t in s.Tables)
        {
            var body = t.Body;
            if (body.Top < at || body.Bottom >= at + count || (t.HasHeader && t.Range.Top >= at) || count < 1) continue;
            if (body.Top != at) throw new SheetEditException(EditError.Table);
            Clear(s, [new CellRange(at, 0, at, CellRef.MaxColumns - 1)]);
            at++;
            count--;
        }
        if (count > 0) Shift(s, StructureShift.OfRows(at, -count), new DeleteRows(s.Name, at, count));
    });

    /// <summary>Empty columns before <paramref name="at"/>; they look like the column on the left.</summary>
    public void InsertColumns(Worksheet s, int at, int count = 1) => Edit("Edit.InsertColumns", s, () =>
    {
        _guarded = null;
        if (s.UsedRange is { } used && used.Right >= at && used.Right + count >= CellRef.MaxColumns) throw new SheetEditException(EditError.OutOfSheet);
        Shift(s, StructureShift.OfColumns(at, count), new InsertColumns(s.Name, at, count));
        if (at == 0) return;
        for (var row = s.Store.NextRow(0); row >= 0; row = s.Store.NextRow(row + 1))
            if (s.Store.TryGet(row, at - 1, out var left))
                for (var c = at; c < at + count; c++)
                    if (left.Style != DefaultStyle(s, row, c)) Look(row, c, left.Style);

        // only the format: a table has put the headings of new columns there already
        void Look(int row, int column, int style)
        {
            var cell = CellAt(s, row, column);
            cell.Style = style;
            Put(s, row, cell);
        }
    });

    public void DeleteColumns(Worksheet s, int at, int count = 1) => Edit("Edit.DeleteColumns", s, () =>
    {
        if (_guarded == s) WatchArea(s, new CellRange(0, at, Math.Max(0, s.UsedRange?.Bottom ?? 0), at + count - 1));
        _guarded = null;
        Shift(s, StructureShift.OfColumns(at, -count), new DeleteColumns(s.Name, at, count));
    });

    /// <summary>Empty cells in place of a range; what is there goes down or to the right.</summary>
    public void InsertCells(Worksheet s, CellRange range, bool down) => Edit("Edit.InsertCells", s, () =>
    {
        range = Limit(s, range);
        var shift = down ? new StructureShift(true, range.Top, range.Rows, range.Left, range.Right) : new StructureShift(false, range.Left, range.Columns, range.Top, range.Bottom);
        if (s.UsedRange is { } used && (down ? used.Bottom + range.Rows >= CellRef.MaxRows : used.Right + range.Columns >= CellRef.MaxColumns)) throw new SheetEditException(EditError.OutOfSheet);
        Shift(s, shift, new InsertCells(s.Name, range, down));
        // like the neighbour above / on the left
        for (var row = range.Top; row <= range.Bottom; row++)
            for (var c = range.Left; c <= range.Right; c++)
            {
                var from = down ? new CellRef(range.Top - 1, c) : new CellRef(row, range.Left - 1);
                if (from.Row < 0 || from.Column < 0 || !s.Store.TryGet(from.Row, from.Column, out var n) || n.Style == DefaultStyle(s, row, c)) continue;
                Look(row, c, n.Style);
            }
        if (down) FillNewRows(s, range);

        // only the format: a table has put the headings of new columns there already
        void Look(int row, int column, int style)
        {
            var cell = CellAt(s, row, column);
            cell.Style = style;
            Put(s, row, cell);
        }
    });

    /// <summary>Takes cells out; what is below or on the right closes the gap.</summary>
    public void DeleteCells(Worksheet s, CellRange range, bool up) => Edit("Edit.DeleteCells", s, () =>
    {
        range = Limit(s, range);
        var shift = up ? new StructureShift(true, range.Top, -range.Rows, range.Left, range.Right) : new StructureShift(false, range.Left, -range.Columns, range.Top, range.Bottom);
        Shift(s, shift, new DeleteCells(s.Name, range, up));
    });

    /// <summary>Merged cells that would be torn by putting cells in or taking them out here: only after unmerging them it is possible.</summary>
    public static Seq<CellRange> TornMerges(Worksheet s, CellRange range, bool insert, bool vertical)
    {
        range = Limit(s, range);
        var by = insert ? 1 : -1;
        var shift = vertical ? new StructureShift(true, range.Top, by * range.Rows, range.Left, range.Right) : new StructureShift(false, range.Left, by * range.Columns, range.Top, range.Bottom);
        return shift.IsWhole ? default : s.Merges.Where(m => (Moves(shift, m) || Cuts(shift, m)) && !InBand(shift, m));
    }

    // ───────────── the shift ─────────────

    private void Shift(Worksheet s, StructureShift shift, StructureChange change)
    {
        foreach (var x in _book.Sheets) x.WaitLoaded(); // their formulas may point here
        Check(s, shift);
        var step = _open!;
        step.Structure = true;
        step.Shifts.Add((s, shift));
        foreach (var a in s.Arrays)
            if (!a.IsSingle && Cuts(shift, a)) // it is spread again wherever its formula is afterwards, also when that comes back
            {
                step.Before.Add((s, new CellRange(a.TopLeft)));
                if (shift.Map(a.TopLeft) is { } at) step.After.Add((s, new CellRange(at)));
            }
        FreeSpills(s, shift);
        var rewritten = RewrittenFormulas(s, shift, change);
        if (shift.IsWhole)
        {
            var insert = shift.Count > 0;
            step.Changes.Add(shift.Rows ? new RowShift(s, shift.At, Math.Abs(shift.Count), insert) : new ColumnShift(s, shift.At, Math.Abs(shift.Count), insert));
        }
        else
        {
            // formulas over ranges wider than the band keep their text, but see other values now
            var band = shift.Rows ? new CellRange(shift.At, shift.BandFrom, Math.Max(shift.At, s.UsedRange?.Bottom ?? 0), shift.BandTo) : new CellRange(shift.BandFrom, shift.At, shift.BandTo, Math.Max(shift.At, s.UsedRange?.Right ?? 0));
            band = shift.Count < 0 ? band : shift.Rows ? band with { Bottom = band.Bottom + shift.Count } : band with { Right = band.Right + shift.Count };
            step.Before.Add((s, band));
            step.After.Add((s, band));
            MoveBand(s, shift);
            FindArrays(s);
        }
        foreach (var (sheet, from, to, extra) in rewritten)
        {
            step.Before.Add((sheet, new CellRange(from)));
            step.After.Add((sheet, new CellRange(to)));
            if (extra == 0 || !sheet.Store.TryGet(to.Row, to.Column, out var cell)) continue;
            cell.Extra = extra;
            Put(sheet, to.Row, cell);
        }
        ShiftItems(s, shift, change);
    }

    /// <summary>What must not be cut in two.</summary>
    private void Check(Worksheet s, StructureShift shift)
    {
        foreach (var a in s.Arrays)
        {
            if (!s.Store.TryGet(a.Top, a.Left, out var c) || c.Extra == 0 || s.Extras[c.Extra].Info is not ArrayFormula { Dynamic: false }) continue;
            if (Cuts(shift, a) || (Moves(shift, a) && !InBand(shift, a))) throw new SheetEditException(EditError.ArrayPart);
        }
        foreach (var t in s.Tables)
        {
            if (shift.Rows && shift.Count < 0 && t.HasHeader && InBand(shift, t.Range) && shift.Map(t.Range.Top) < 0 && shift.Map(t.Range) is not null) throw new SheetEditException(EditError.Table);
            if (shift.Rows && shift.Count < 0 && InBand(shift, t.Range) && shift.Map(t.Body) is null && shift.Map(t.Range) is not null) throw new SheetEditException(EditError.Table);
            if (!shift.IsWhole && (Moves(shift, t.Range) || Cuts(shift, t.Range)) && !InBand(shift, t.Range)) throw new SheetEditException(EditError.Table);
        }
        foreach (var p in s.Pivots)
            if (Cuts(shift, p.Range) || (Moves(shift, p.Range) && !InBand(shift, p.Range))) throw new SheetEditException(EditError.Pivot);
        if (shift.IsWhole) return;
        foreach (var m in s.Merges)
            if ((Moves(shift, m) || Cuts(shift, m)) && !InBand(shift, m)) throw new SheetEditException(EditError.MergedCells);
    }

    private static (int From, int To) Along(StructureShift s, CellRange r) => s.Rows ? (r.Top, r.Bottom) : (r.Left, r.Right);

    private static (int From, int To) Across(StructureShift s, CellRange r) => s.Rows ? (r.Left, r.Right) : (r.Top, r.Bottom);

    private static bool InBand(StructureShift s, CellRange r) => Across(s, r) is var (a, b) && a >= s.BandFrom && b <= s.BandTo;

    private static bool TouchesBand(StructureShift s, CellRange r) => Across(s, r) is var (a, b) && a <= s.BandTo && b >= s.BandFrom;

    /// <summary>Lies behind the place and goes along as a whole.</summary>
    private static bool Moves(StructureShift s, CellRange r) => TouchesBand(s, r) && Along(s, r).From >= (s.Count > 0 ? s.At : s.At - s.Count);

    /// <summary>Would be torn or partly removed.</summary>
    private static bool Cuts(StructureShift s, CellRange r)
    {
        if (!TouchesBand(s, r)) return false;
        var (from, to) = Along(s, r);
        if (s.Count > 0) return from < s.At && to >= s.At;
        var end = s.At - s.Count;
        return from < end && to >= s.At && !(from >= s.At && to < end && InBand(s, r));
    }

    /// <summary>
    /// Spills that would be torn give up their cells first; they fill new ones when they are computed again. When cells move one by one
    /// (a band) all do: results are never moved like contents.
    /// </summary>
    private void FreeSpills(Worksheet s, StructureShift shift)
    {
        foreach (var a in s.Arrays)
        {
            if (a.IsSingle || !(Cuts(shift, a) || (Moves(shift, a) && !shift.IsWhole)) || !s.Store.TryGet(a.Top, a.Left, out var c) || s.Extras[c.Extra].Info is not ArrayFormula { Dynamic: true }) continue;
            c.Extra = s.Extras.Add(new CellExtra { Formula = s.Extras[c.Extra].Formula, Info = new ArrayFormula { Dynamic = true } });
            Put(s, a.Top, c);
        }
    }

    /// <summary>Moves cells of a band one by one (inserting cells, not whole rows).</summary>
    private void MoveBand(Worksheet s, StructureShift shift)
    {
        var moved = new List<(int Row, Cell Cell)>();
        for (var row = s.Store.NextRow(shift.Rows ? shift.At : shift.BandFrom); row >= 0 && (shift.Rows || row <= shift.BandTo); row = s.Store.NextRow(row + 1))
        {
            var cells = s.Store.Row(row);
            for (var i = CellStore.LowerBound(cells, shift.Rows ? shift.BandFrom : shift.At); i < cells.Length && (!shift.Rows || cells[i].Column <= shift.BandTo); i++) moved.Add((row, cells[i]));
        }
        // emptied quietly for the arrays: their results move as they are
        foreach (var (row, c) in moved) Take(s, row, c);
        foreach (var (row, c) in moved)
        {
            if (shift.Map(new CellRef(row, c.Column)) is not { } to) continue;
            var cell = c;
            cell.Column = to.Column;
            CellsOf(s).Add(to.Row, to.Column, s.Store.TryGet(to.Row, to.Column, out var old), old);
            CellsOf(s).TouchesValues();
            s.Store.Set(to.Row, cell);
        }

        void Take(Worksheet sheet, int row, in Cell c)
        {
            CellsOf(sheet).Add(row, c.Column, true, c);
            sheet.Store.Remove(row, c.Column);
        }
    }

    // ───────────── formulas ─────────────

    /// <summary>Gives a plain formula a template, shared with the one before when it says the same: later changes then cost no texts.</summary>
    private static FormulaTemplate? Template(Worksheet s, int extra, int row, int column, ref FormulaTemplate? last)
    {
        ref var x = ref s.Extras[extra];
        if (x.Info is FormulaTemplate t) return last = t;
        if (x.Formula is null || x.Info is not null) return null;
        if (last is null || last.Column != column && last.Row != row || last.At(row, column) != x.Formula) last = new FormulaTemplate(x.Formula, row, column);
        x.Info = last;
        x.Formula = null;
        return last;
    }

    /// <summary>
    /// Formulas that read differently after the shift, computed before it happens: where they are, where they will be, their new side
    /// entry (0 = the text stays, but the result may depend on the place: ROW()).
    /// </summary>
    private List<(Worksheet Sheet, CellRef From, CellRef To, int Extra)> RewrittenFormulas(Worksheet shifted, StructureShift shift, StructureChange change)
    {
        var result = new List<(Worksheet, CellRef, CellRef, int)>();
        var next = new Dictionary<FormulaTemplate, FormulaTemplate>();
        foreach (var s in _book.Sheets)
        {
            var own = s == shifted;
            var last = new Dictionary<int, FormulaTemplate?>(); // by column
            for (var row = s.Store.NextRow(0); row >= 0; row = s.Store.NextRow(row + 1))
                foreach (var c in s.Store.Row(row))
                {
                    if (c.Extra == 0) continue;
                    var from = new CellRef(row, c.Column);
                    if ((own ? shift.Map(from) : from) is not { } to) continue;
                    last.TryGetValue(c.Column, out var previous);
                    if (Template(s, c.Extra, row, c.Column, ref previous) is { } t)
                    {
                        last[c.Column] = previous;
                        if (Follows(t, t.Row, t.Column, from, to, own, shifted.Name, shift, t))
                        {
                            if (t.FeelsStructure) result.Add((s, from, to, 0));
                            continue;
                        }
                        if (!next.TryGetValue(t, out var n) || !Follows(t, t.Row, t.Column, from, to, own, shifted.Name, shift, n)) next[t] = n = new FormulaTemplate(References.Adjust(t.At(row, c.Column), s.Name, change), to.Row, to.Column);
                        result.Add((s, from, to, s.Extras.Add(new CellExtra { Info = n, Text = s.Extras[c.Extra].Text })));
                        continue;
                    }
                    var x = s.Extras[c.Extra];
                    if (x.Info is not ArrayFormula a) continue;
                    var text = x.Formula is null ? null : References.Adjust(x.Formula, s.Name, change);
                    var moved = a.Moved(f => References.Adjust(f, s.Name, change));
                    // its results are not part of the history: it is computed again wherever it stands
                    result.Add((s, from, to, text == x.Formula && moved.DataTable == a.DataTable ? 0 : s.Extras.Add(new CellExtra { Formula = text, Text = x.Text, Info = moved })));
                }
        }
        return result;
    }

    /// <summary>
    /// True when <paramref name="candidate"/>, read at the new place, refers to exactly the cells the formula (by its template) referred
    /// to before — after they moved themselves.
    /// </summary>
    private static bool Follows(FormulaTemplate t, int anchorRow, int anchorColumn, CellRef from, CellRef to, bool own, string shiftedSheet, StructureShift shift, FormulaTemplate candidate)
    {
        RefInfo[] old = t.Refs, now = candidate.Refs;
        if (old.Length != now.Length) return false;
        for (var i = 0; i < old.Length; i++)
        {
            RefInfo a = old[i], b = now[i];
            if (a.Kind != b.Kind) return false;
            if (a.Kind == RefKind.Invalid) continue;
            var before = At(a, from.Row - anchorRow, from.Column - anchorColumn);
            var after = At(b, to.Row - candidate.Row, to.Column - candidate.Column);
            if (a.Book is null && a.LastSheet is null && (a.Sheet is null ? own : string.Equals(a.Sheet, shiftedSheet, StringComparison.OrdinalIgnoreCase)))
            {
                if (shift.Map(before) is not { } m) return false;
                before = m;
            }
            if (before != after) return false;
        }
        return true;

        static CellRange At(RefInfo r, int rows, int columns)
        {
            int top = 0, bottom = CellRef.MaxRows - 1, left = 0, right = CellRef.MaxColumns - 1;
            if (r.Kind != RefKind.Columns) (top, bottom) = (r.A.RowAbsolute ? r.A.Row : r.A.Row + rows, r.B.RowAbsolute ? r.B.Row : r.B.Row + rows);
            if (r.Kind != RefKind.Rows) (left, right) = (r.A.ColumnAbsolute ? r.A.Column : r.A.Column + columns, r.B.ColumnAbsolute ? r.B.Column : r.B.Column + columns);
            if (r.Kind == RefKind.Cell) (bottom, right) = (top, left);
            return new CellRange(top, left, bottom, right);
        }
    }

    /// <summary>
    /// Rewrites the formulas of cells on all sheets one by one (moved cells, renamed or deleted sheets, renamed tables); the function gets the
    /// text and the name of its sheet. What it gives back unchanged costs nothing in the history.
    /// </summary>
    private void RewriteAll(Func<string, string, string> rewrite, Func<string, bool>? skip) => RewriteAll((f, sheet, _) => rewrite(f, sheet), skip);

    /// <summary>The same with the row of the cell (0 for rules, names and the like).</summary>
    private void RewriteAll(Func<string, string, int, string> rewrite, Func<string, bool>? skip)
    {
        foreach (var s in _book.Sheets) s.WaitLoaded();
        _guarded = null; // formulas follow also on a protected sheet
        var step = _open!;
        step.Rewritten = true;
        foreach (var s in _book.Sheets)
        {
            var changed = new List<(int Row, Cell Cell)>();
            FormulaTemplate? last = null;
            for (var row = s.Store.NextRow(0); row >= 0; row = s.Store.NextRow(row + 1))
                foreach (var c in s.Store.Row(row))
                {
                    if (c.Extra == 0 || s.FormulaOf(c, row, c.Column) is not { } f || skip?.Invoke(f) == true) continue;
                    var text = rewrite(f, s.Name, row);
                    if (text == f) continue;
                    var x = s.Extras[c.Extra];
                    var cell = c;
                    if (x.Info is ArrayFormula) cell.Extra = s.Extras.Add(new CellExtra { Formula = text, Text = x.Text, Info = ((ArrayFormula)x.Info).Copy() });
                    else
                    {
                        if (last is null || last.At(row, c.Column) != text) last = new FormulaTemplate(text, row, c.Column);
                        cell.Extra = s.Extras.Add(new CellExtra { Info = last, Text = x.Text });
                    }
                    changed.Add((row, cell));
                }
            foreach (var (row, cell) in changed)
            {
                Put(s, row, cell);
            }
            if (s.Rules.IndexOf(r => r.Formulas.Count > 0 || HasFormulaThreshold(r)) >= 0) SetRules(s, s.Rules.Map(r => Rule(r, f => rewrite(f, s.Name, 0))));
            SetValidations(s, s.Validations.Map(v => v with { Formula1 = One(v.Formula1), Formula2 = One(v.Formula2) } is var n && n == v ? v : n));
            SetTables(s, s.Tables.Map(t => TableFormulas(t, f => rewrite(f, s.Name, t.Body.Top))));
            SetSparklines(s, s.Sparklines.Map(g => g with { Items = g.Items.Map(i => One(i.Source) is var n && n == i.Source ? i : i with { Source = n }) } is var n && n == g ? g : n));

            string? One(string? f) => f is null ? null : rewrite(f, s.Name, 0);
        }
        SetNamesFollowing(_book.Names.Map(n => rewrite(n.Formula, n.Sheet?.Name ?? "", 0) is var f && f == n.Formula ? n : n with { Formula = f }));
    }

    /// <summary>The names after a change of the sheets; what reads those that point elsewhere now is computed again.</summary>
    private void SetNamesFollowing(Seq<DefinedName> names, bool inserted = false)
    {
        var old = _book.Names;
        if (names == old) return;
        SetNames(names);
        if (!inserted && names.Count == old.Count) RecalculateUsers(Enumerable.Range(0, names.Count).Where(i => names[i].Formula != old[i].Formula && !names[i].IsBuiltIn).Select(i => names[i].Name).Distinct());
    }

    private static bool HasFormulaThreshold(ConditionalFormat r) => r.ColorScale is not null || r.DataBar is not null || r.IconSet is not null;

    private static ConditionalFormat Rule(ConditionalFormat r, Func<string, string> rewrite)
    {
        RuleThreshold T(RuleThreshold t) => t is { Value: { } v, Kind: ThresholdKind.Formula or ThresholdKind.Number } && rewrite(v) is var n && n != v ? t with { Value = n } : t;
        var next = r with
        {
            Formulas = r.Formulas.Map(f => rewrite(f)), ColorScale = r.ColorScale is { } c ? c with { Points = c.Points.Map(T) } : null, DataBar = r.DataBar is { } b ? b with { Min = T(b.Min), Max = T(b.Max) } : null,
            IconSet = r.IconSet is { } i ? i with { Points = i.Points.Map(T) } : null,
        };
        return next == r ? r : next;
    }

    private static SheetTable TableFormulas(SheetTable t, Func<string, string> rewrite)
    {
        var columns = t.Columns.Map(c => (c.Formula is null && c.TotalsFormula is null) || c with { Formula = c.Formula is { } a ? rewrite(a) : null, TotalsFormula = c.TotalsFormula is { } b ? rewrite(b) : null } is var n && n == c ? c : c with { Formula = c.Formula is { } x ? rewrite(x) : null, TotalsFormula = c.TotalsFormula is { } y ? rewrite(y) : null });
        return columns == t.Columns ? t : t with { Columns = columns };
    }

    // ───────────── everything around the cells ─────────────

    private void ShiftItems(Worksheet s, StructureShift shift, StructureChange change)
    {
        SetMerges(s, shift.Map(s.Merges) is var m && m.IndexOf(x => x.IsSingle) >= 0 ? m.Where(x => !x.IsSingle) : m);
        if (shift is { Rows: false, IsWhole: true })
        {
            var columns = new List<ColumnInfo>();
            foreach (var c in s.Columns)
                if (shift.Map(c.First, c.Last) is { } to) columns.Add(c with { First = to.From, Last = to.To });
            var list = Seq<ColumnInfo>.Of(columns);
            if (shift.Count > 0 && shift.At > 0)
            {
                var left = list.IndexOf(c => c.First <= shift.At - 1 && c.Last >= shift.At - 1) is >= 0 and var i ? list[i] : null;
                list = EachColumn(list, shift.At, shift.At + shift.Count - 1, c => left is null ? new ColumnInfo(c.First, c.Last) : left with { First = c.First, Last = c.Last, Hidden = false });
            }
            SetColumns(s, list);
        }
        SetHyperlinks(s, s.Hyperlinks.Map(h => shift.Map(h.Range) is not { } r ? null : r == h.Range ? h : h with { Range = r }));
        SetNotes(s, s.Notes.Map(n => shift.Map(n.Cell) is not { } c ? null : c == n.Cell ? n : n with { Cell = c, Anchor = NoteAnchor(n.Anchor, c.Row - n.Cell.Row, c.Column - n.Cell.Column) }));
        SetComments(s, s.Comments.Map(n => shift.Map(n.Cell) is not { } c ? null : c == n.Cell ? n : n with { Cell = c }));
        SetTables(s, s.Tables.Map(t => ShiftTable(s, t, shift)));
        SetPivots(s, s.Pivots.Map(p => shift.Map(p.Range) is not { } r ? null : r == p.Range ? p : p with { Range = r }));
        if (s.Filter is { } filter) SetFilter(s, ShiftFilter(filter, shift));
        if (shift.IsWhole) SetDrawings(s, s.Drawings.Map(d => ShiftAnchor(d.Anchor, shift) is var a && a == d.Anchor ? d : d with { Anchor = a }));
        SetSparklines(s, s.Sparklines.Map(g => g.Items.Map(i => shift.Map(i.Cell) is not { } c ? null : c == i.Cell ? i : i with { Cell = c }) is var items && items == g.Items ? g : items.Count == 0 ? null : g with { Items = items }));
        if (shift.IsWhole)
        {
            var breaks = shift.Rows ? s.Page.RowBreaks : s.Page.ColumnBreaks;
            var moved = Seq<int>.Of(((IEnumerable<int>)breaks).Select(b => b > shift.At ? shift.Map(b) : b).Where(b => b > 0).Distinct());
            if (moved != breaks) SetPage(s, shift.Rows ? s.Page with { RowBreaks = moved } : s.Page with { ColumnBreaks = moved });
        }
        Dictionary<ConditionalFormat, (Seq<CellRange> Stays, Seq<CellRange> Moves)> torn = [];
        Dictionary<DataValidation, (Seq<CellRange> Stays, Seq<CellRange> Moves)> tornChecks = [];
        foreach (var x in _book.Sheets)
        {
            var own = x == s;
            if (own && !shift.IsWhole) (torn, tornChecks) = (Torn(x.Rules, r => r.Ranges, r => r.Formulas.Count > 0 && r.Kind == RuleKind.Expression ? r.Formulas[0] : null), Torn(x.Validations, v => v.Ranges, v => v.Formula1));
            SetRules(x, x.Rules.Map(r =>
            {
                if (torn.TryGetValue(r, out var apart)) return Part(r, apart.Stays);
                var ranges = own ? shift.Map(r.Ranges) : r.Ranges;
                if (ranges.Count == 0) return null;
                var (dr, dc) = own ? OriginMoved(r.Ranges, r.Origin, shift) : (0, 0);
                var next = Rule(r, f => Follow(f, References.Adjust(References.Offset(f, dr, dc), x.Name, change), r.Ranges));
                return ranges == r.Ranges && ReferenceEquals(next, r) ? r : next with { Ranges = ranges };
            }));
            foreach (var (r, (_, moves)) in torn)
                if (Part(r, moves) is { } moved) SetRules(x, x.Rules.Insert(x.Rules.IndexOf(o => o.Priority == r.Priority) + 1, Separate(moved)));
            SetValidations(x, x.Validations.Map(v =>
            {
                if (tornChecks.TryGetValue(v, out var apart)) return Check(v, apart.Stays);
                var ranges = own ? shift.Map(v.Ranges) : v.Ranges;
                if (ranges.Count == 0) return null;
                var (dr, dc) = own ? OriginMoved(v.Ranges, OriginOf(v.Ranges), shift) : (0, 0);
                string? F(string? f) => f is null ? null : Follow(f, References.Adjust(References.Offset(f, dr, dc), x.Name, change), v.Ranges);
                var next = v with { Ranges = ranges, Formula1 = F(v.Formula1), Formula2 = F(v.Formula2) };
                return next == v ? v : next;
            }));
            foreach (var (v, (_, moves)) in tornChecks)
                if (Check(v, moves) is { } moved) SetValidations(x, x.Validations.Add(moved));
            (torn, tornChecks) = ([], []);
            SetTables(x, x.Tables.Map(t => TableFormulas(t, f => References.Adjust(f, x.Name, change))));
            SetSparklines(x, x.Sparklines.Map(g => g.Items.Map(i => i.Source is null || References.Adjust(i.Source, x.Name, change) is var f && f == i.Source ? i : i with { Source = References.Adjust(i.Source, x.Name, change) }) is var items && items == g.Items ? g : g with { Items = items }));
        }
        SetNamesFollowing(_book.Names.Map(n => References.AdjustName(n.Formula, n.Sheet?.Name ?? "", change) is var f && f == n.Formula ? n : n with { Formula = f }), inserted: shift.Count > 0);
        Set(null, ChangeKind.None, () => _book.ChartChanges, v => _book.ChartChanges = v, _book.ChartChanges.Add(change));

        // One formula speaks for many cells: when single cells it reads are taken out beside them, only one of them loses its cell, the
        // others would find theirs moved. It goes on reading the same rows (or columns).
        string Follow(string old, string now, Seq<CellRange> ranges) => shift is { IsWhole: false, Count: < 0 } && now.Contains("#REF!") && !old.Contains("#REF!") && ranges.IndexOf(r => (shift.Rows ? r.Rows : r.Columns) > -shift.Count) >= 0 ? old : now;

        // Rules and checks whose cells are only partly in the band: the cells that move take them along, the others keep them.
        Dictionary<T, (Seq<CellRange>, Seq<CellRange>)> Torn<T>(Seq<T> items, Func<T, Seq<CellRange>> ranges, Func<T, string?> formula) where T : class
        {
            var found = new Dictionary<T, (Seq<CellRange>, Seq<CellRange>)>(ReferenceEqualityComparer.Instance);
            foreach (var item in (IEnumerable<T>)items)
            {
                List<CellRange> stays = [], moves = [];
                var cut = false;
                foreach (var r in ranges(item))
                {
                    var behind = shift.Rows ? new CellRange(shift.At, shift.BandFrom, CellRef.MaxRows - 1, shift.BandTo) : new CellRange(shift.BandFrom, shift.At, shift.BandTo, CellRef.MaxColumns - 1);
                    if (!r.Intersects(behind) || InBand(shift, r) && formula(item) is null)
                    {
                        stays.Add(r); // moves or grows as one piece below
                        continue;
                    }
                    if (InBand(shift, r) && Along(shift, r).From >= shift.At)
                    {
                        moves.Add(r);
                        continue;
                    }
                    cut |= !InBand(shift, r);
                    stays.AddRange(Without(new[] { r }, behind));
                    moves.Add(new CellRange(Math.Max(r.Top, behind.Top), Math.Max(r.Left, behind.Left), Math.Min(r.Bottom, behind.Bottom), Math.Min(r.Right, behind.Right)));
                }
                if (cut) found[item] = (Seq<CellRange>.Of(stays), Seq<CellRange>.Of(moves));
            }
            return found;
        }

        // one of the two halves: its formulas are read from its own first cell on
        ConditionalFormat? Part(ConditionalFormat r, Seq<CellRange> old) => At(r.Origin, old, out var by) is { Count: > 0 } ranges ? Rule(r, f => References.Adjust(References.Offset(f, by.Row, by.Column), s.Name, change)) with { Ranges = ranges } : null;

        DataValidation? Check(DataValidation v, Seq<CellRange> old)
        {
            if (At(OriginOf(v.Ranges), old, out var by) is not { Count: > 0 } ranges) return null;
            string? F(string? f) => f is null ? null : References.Adjust(References.Offset(f, by.Row, by.Column), s.Name, change);
            return v with { Ranges = ranges, Formula1 = F(v.Formula1), Formula2 = F(v.Formula2) };
        }

        Seq<CellRange> At(CellRef origin, Seq<CellRange> old, out (int Row, int Column) by)
        {
            by = default;
            // cells that go away do not count: the first one that stays says how the formulas read
            if (shift.Count < 0) old = Without(old, shift.Rows ? new CellRange(shift.At, shift.BandFrom, shift.At - shift.Count - 1, shift.BandTo) : new CellRange(shift.BandFrom, shift.At, shift.BandTo, shift.At - shift.Count - 1));
            if (old.Count == 0) return default;
            var first = OriginOf(old);
            by = (first.Row - origin.Row, first.Column - origin.Column);
            return shift.Map(old);
        }
    }

    internal static CellRef OriginOf(Seq<CellRange> ranges)
    {
        int row = int.MaxValue, column = int.MaxValue;
        foreach (var r in ranges) (row, column) = (Math.Min(row, r.Top), Math.Min(column, r.Left));
        return ranges.Count == 0 ? default : new CellRef(row, column);
    }

    /// <summary>When the first cell of a rule is deleted its formulas have to be read from the first one that stays.</summary>
    private static (int Rows, int Columns) OriginMoved(Seq<CellRange> ranges, CellRef origin, StructureShift shift)
    {
        _ = ranges;
        if (shift.Count > 0 || shift.Map(origin) is not null) return (0, 0);
        var first = shift.At - shift.Count;
        return shift.Rows ? (first - origin.Row, 0) : (0, first - origin.Column);
    }

    private static Seq<int> NoteAnchor(Seq<int> a, int rows, int columns) => a.Count != 8 ? a : new[] { Math.Max(0, a[0] + columns), a[1], Math.Max(0, a[2] + rows), a[3], Math.Max(0, a[4] + columns), a[5], Math.Max(0, a[6] + rows), a[7] };

    private static DrawingAnchor ShiftAnchor(DrawingAnchor a, StructureShift shift)
    {
        if (a.Kind == AnchorKind.Absolute || a.EditAs == "absolute") return a;
        var from = One(a.From);
        if (a.Kind == AnchorKind.OneCell) return from == a.From ? a : a with { From = from };
        // "move but do not size": both corners go the same way
        var to = a.EditAs == "oneCell" ? shift.Rows ? a.To with { Row = a.To.Row + from.Row - a.From.Row } : a.To with { Column = a.To.Column + from.Column - a.From.Column } : One(a.To);
        return from == a.From && to == a.To ? a : a with { From = from, To = to };

        AnchorPoint One(AnchorPoint p)
        {
            var i = shift.Rows ? p.Row : p.Column;
            var n = shift.Map(i);
            if (n < 0) return shift.Rows ? p with { Row = shift.At, Y = 0 } : p with { Column = shift.At, X = 0 };
            return shift.Rows ? p with { Row = n } : p with { Column = n };
        }
    }

    private static AutoFilter? ShiftFilter(AutoFilter f, StructureShift shift)
    {
        if (shift.Map(f.Range) is not { } range) return null;
        if (range == f.Range && (shift.Rows || shift.At > f.Range.Right || shift.At + Math.Abs(shift.Count) <= f.Range.Left)) return f;
        var columns = shift.Rows || !InBand(shift, f.Range) ? f.Columns : f.Columns.Map(c => shift.Map(f.Range.Left + c.Column) is >= 0 and var n ? n - range.Left == c.Column ? c : c with { Column = n - range.Left } : null);
        var sorted = shift.Rows || !InBand(shift, f.Range) ? f.Conditions : Seq<SortCondition>.Of(((IEnumerable<SortCondition>)f.Conditions).Select(c => c with { Column = shift.Map(f.Range.Left + c.Column) is >= 0 and var n ? n - range.Left : -1 }).Where(c => c.Column >= 0));
        return f with { Range = range, Columns = columns, Conditions = sorted };
    }

    private SheetTable? ShiftTable(Worksheet s, SheetTable t, StructureShift shift)
    {
        if (shift.Map(t.Range) is not { } range) return null;
        if (range == t.Range && (shift.Rows || !Cuts(shift, t.Range))) return t;
        // the totals went with their row
        if (shift.Rows && t.HasTotals && InBand(shift, t.Range) && shift.Map(t.Range.Bottom) < 0) t = t with { HasTotals = false };
        var columns = t.Columns;
        if (!shift.Rows && range.Columns != t.Range.Columns)
        {
            var list = ((IEnumerable<TableColumn>)columns).ToList();
            var at = shift.At - t.Range.Left;
            if (shift.Count > 0)
                for (var i = 0; i < shift.Count; i++)
                {
                    var name = FreeColumnName(list, _book.Culture.PolishTerms ? "Kolumna" : "Column");
                    list.Insert(at + i, new TableColumn(list.Count == 0 ? 1 : list.Max(c => c.Id) + 1, name));
                    if (t.HasHeader) Put(s, range.Top, CellOf(s, range.Left + at + i, CellAt(s, range.Top, Math.Max(range.Left, range.Left + at - 1)).Style, CellValue.Of(name)));
                }
            else
            {
                int from = Math.Max(0, at), to = Math.Min(list.Count, at - shift.Count);
                if (to > from) list.RemoveRange(from, to - from);
            }
            columns = Seq<TableColumn>.Of(list);
        }
        return t with { Range = range, Columns = columns, Filter = t.Filter is { } f ? ShiftFilter(f, shift) : null };
    }

    internal static string FreeColumnName(List<TableColumn> columns, string word)
    {
        for (var i = 1;; i++)
            if (!columns.Exists(c => string.Equals(c.Name, word + i, StringComparison.OrdinalIgnoreCase))) return word + i;
    }

    private void SetPage(Worksheet s, PageSetup v) => Set(s, ChangeKind.Page, () => s.Page, x => s.Page = x, v.Settled(_book.UsualPaper));
}
