using System.Runtime.InteropServices;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Sheet.Editing;

/// <summary>
/// A workbook as the formula engine sees it, with other values in some cells: results go into this layer and never into the workbook.
/// So a question "what if this cell held 7?" can be computed on another thread while the workbook is only read.
/// </summary>
internal sealed class WhatIfSource(ICellSource book) : ICellSource
{
    /// <summary>Values that differ from the workbook's, by sheet and place.</summary>
    private readonly Dictionary<long, CellValue> _values = [];
    /// <summary>Rows with such values: in all others nothing has to be looked up.</summary>
    private readonly HashSet<long> _rows = [];
    /// <summary>Those the workbook has no value for, in order: reading a range has to find them.</summary>
    private readonly SortedDictionary<long, bool> _new = [];
    private readonly Dictionary<long, CellRange> _filled = [];

    private static long Key(int sheet, int row, int column) => (long)sheet << 40 | (long)row << 16 | (uint)column;

    private static long RowKey(int sheet, int row) => (long)sheet << 32 | (uint)row;

    /// <summary>Puts another value into a cell (the engine has to be told).</summary>
    public void Set(int sheet, int row, int column, CellValue value)
    {
        ref var place = ref CollectionsMarshal.GetValueRefOrAddDefault(_values, Key(sheet, row, column), out var known);
        place = value;
        if (known) return;
        _rows.Add(RowKey(sheet, row));
        if (book.Value(sheet, row, column).IsEmpty) _new[Key(sheet, row, column)] = true;
    }

    public CellValue Value(int sheet, int row, int column) =>
        _rows.Contains(RowKey(sheet, row)) && _values.TryGetValue(Key(sheet, row, column), out var v) ? v : book.Value(sheet, row, column);

    public void ForEach(int sheet, CellRange range, CellVisitor visit)
    {
        using var more = Added(sheet, range).GetEnumerator();
        var waiting = more.MoveNext();
        book.ForEach(sheet, range, (int row, int column, in CellValue v) =>
        {
            for (; waiting && more.Current is var (r, c, own) && (r < row || (r == row && c < column)); waiting = more.MoveNext()) visit(r, c, own);
            if (!_rows.Contains(RowKey(sheet, row)) || !_values.TryGetValue(Key(sheet, row, column), out var other)) visit(row, column, v);
            else if (!other.IsEmpty) visit(row, column, other);
        });
        for (; waiting; waiting = more.MoveNext()) visit(more.Current.Row, more.Current.Column, more.Current.Value);
    }

    public bool HasReadablePivots => book.HasReadablePivots;

    public CellValue PivotValue(int sheet, int row, int column, string? value, CellValue[] pairs, string? words) => book.PivotValue(sheet, row, column, value, pairs, words);

    /// <summary>Cells with a value that are empty in the workbook. Few: the changed cell itself, and what spills farther than before.</summary>
    private List<(int Row, int Column, CellValue Value)> Added(int sheet, CellRange range)
    {
        var list = new List<(int, int, CellValue)>();
        foreach (var key in _new.Keys)
        {
            int s = (int)(key >> 40), row = (int)(key >> 16) & 0xFFFFFF, column = (int)(key & 0xFFFF);
            if (s == sheet && range.Contains(row, column) && _values[key] is { IsEmpty: false } v) list.Add((row, column, v));
        }
        return list;
    }

    public void SetResult(int sheet, int row, int column, CellValue value)
    {
        var mode = book.Mode(sheet, row, column, out var before);
        if (mode == FormulaMode.Normal)
        {
            Set(sheet, row, column, value.Kind == ValueKind.Array ? value.Array[0, 0] : value);
            return;
        }
        var key = Key(sheet, row, column);
        if (_filled.TryGetValue(key, out var last)) before = last;
        var array = value.Kind == ValueKind.Array ? value.Array : null;
        var now = mode == FormulaMode.Array ? before : new CellRange(row, column, row + (array?.GetLength(0) ?? 1) - 1, column + (array?.GetLength(1) ?? 1) - 1);
        for (var r = before.Top; r <= before.Bottom; r++)
            for (var c = before.Left; c <= before.Right; c++)
                if (!now.Contains(r, c) && !book.HasOwnContent(sheet, r, c)) Set(sheet, r, c, default);
        for (var r = now.Top; r <= now.Bottom; r++)
            for (var c = now.Left; c <= now.Right; c++)
                Set(sheet, r, c, array is null ? value : r - row < array.GetLength(0) && c - column < array.GetLength(1) ? array[r - row, c - column] : CellValue.Of(CellError.NA));
        _filled[key] = now;
    }

    public CellRange? Used(int sheet)
    {
        var used = book.Used(sheet);
        foreach (var key in _new.Keys)
            if ((int)(key >> 40) == sheet) used = new CellRange((int)(key >> 16) & 0xFFFFFF, (int)(key & 0xFFFF), (int)(key >> 16) & 0xFFFFFF, (int)(key & 0xFFFF)) is var at && used is { } u ? u.Union(at) : at;
        return used;
    }

    public bool HasOwnContent(int sheet, int row, int column) => book.HasOwnContent(sheet, row, column);

    // ───────────── everything else is the workbook's ─────────────

    public int SheetIndex(string name) => book.SheetIndex(name);

    public string SheetName(int sheet) => book.SheetName(sheet);

    public int SheetCount => book.SheetCount;

    public bool KnowsLinked(string linked, string? sheet) => book.KnowsLinked(linked, sheet);

    public CellValue[,]? ReadLinked(string linked, string? sheet, CellRange range) => book.ReadLinked(linked, sheet, range);

    public bool IsSheetName(string name, int sheet) => book.IsSheetName(name, sheet);

    public string? DefinedName(string name, int fromSheet) => book.DefinedName(name, fromSheet);

    public TableInfo? TableByName(string name) => book.TableByName(name);

    public TableInfo? TableAt(int sheet, int row, int column) => book.TableAt(sheet, row, column);

    public bool IsRowHidden(int sheet, int row, bool onlyByFilter) => book.IsRowHidden(sheet, row, onlyByFilter);

    public string? Formula(int sheet, int row, int column) => book.Formula(sheet, row, column);

    public bool Date1904 => book.Date1904;

    public string? FormatNumber(double value, string format) => book.FormatNumber(value, format);

    public FormulaMode Mode(int sheet, int row, int column, out CellRange area) => book.Mode(sheet, row, column, out area);

    public void ForEachFormula(FormulaVisitor visit) => book.ForEachFormula(visit);

    public bool ForEachTemplate(TemplateVisitor visit) => book.ForEachTemplate(visit);

    public void ForEachFormulaIn(int sheet, CellRange range, FormulaVisitor visit) => book.ForEachFormulaIn(sheet, range, visit);

    public Iteration? Iteration => book.Iteration;

    public CellAppearance Look(int sheet, int row, int column) => book.Look(sheet, row, column);

    public CellRef? ArrayAnchor(int sheet, int row, int column) => book.ArrayAnchor(sheet, row, column);
}
