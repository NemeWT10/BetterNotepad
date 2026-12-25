using System.Runtime.CompilerServices;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Sheet.Storage;

/// <summary>What the number of a stored cell means.</summary>
internal enum CellKind : byte { Blank, Number, Text, Bool, Error }

/// <summary>
/// A stored cell: 16 bytes, no object. The second word packs column (14 bits), style (17), kind (3) and the number of its side
/// entry (30, 0 = none) that holds a formula or rare attributes. The row is not stored: a cell knows only its column.
/// </summary>
internal struct Cell
{
    /// <summary>The number; for text its place in the string table (≥ 0 shared strings of the file, negative = own ones), true / false as 1 / 0, the code of an error.</summary>
    public double Number;

    private ulong _bits;

    public const int MaxStyle = (1 << 17) - 1, MaxExtra = (1 << 30) - 1;

    public Cell(int column, int style, CellKind kind, double number, int extra = 0)
    {
        Number = number;
        _bits = (uint)column | (ulong)(uint)style << 14 | (ulong)kind << 31 | (ulong)(uint)extra << 34;
    }

    public int Column
    {
        readonly get => (int)(_bits & 0x3FFF);
        set => _bits = _bits & ~0x3FFFUL | (uint)value;
    }

    public int Style
    {
        readonly get => (int)(_bits >> 14 & 0x1FFFF);
        set => _bits = _bits & ~(0x1FFFFUL << 14) | (ulong)(uint)value << 14;
    }

    public CellKind Kind
    {
        readonly get => (CellKind)(_bits >> 31 & 7);
        set => _bits = _bits & ~(7UL << 31) | (ulong)value << 31;
    }

    /// <summary>1-based number of the side entry, 0 = none.</summary>
    public int Extra
    {
        readonly get => (int)(_bits >> 34);
        set => _bits = _bits & ~(0x3FFFFFFFUL << 34) | (ulong)(uint)value << 34;
    }

    /// <summary>No value and no formula: only a format (or nothing).</summary>
    public readonly bool IsPlainBlank => Kind == CellKind.Blank && Extra == 0;

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public readonly bool Same(in Cell o) => _bits == o._bits && BitConverter.DoubleToInt64Bits(Number) == BitConverter.DoubleToInt64Bits(o.Number);
}

/// <summary>
/// A formula by its text at one place; cells that say the same relative to themselves share it (filled down columns, shared
/// formulas of the file). So inserting rows leaves most formulas as they are: a cell that moves takes its references along.
/// </summary>
internal sealed class FormulaTemplate(string text, int row, int column)
{
    private RefInfo[]? _refs;
    private bool _indirect, _visible;
    private string _text = text;

    /// <summary>The formula as it reads at <see cref="Row"/>, <see cref="Column"/>.</summary>
    public string Text
    {
        get => _text;
        set
        {
            _text = value;
            _refs = null;
        }
    }

    public int Row { get; } = row;
    public int Column { get; } = column;

    /// <summary>Its number and range when the file shares it (si, ref), else -1.</summary>
    public int FileIndex { get; set; } = -1;
    public CellRange FileRange { get; init; }
    public string? FileText { get; init; }

    public string At(int row, int column) => row == Row && column == Column ? _text : References.Offset(_text, row - Row, column - Column);

    /// <summary>The references in the text, for finding out what a change of the sheet does without writing texts.</summary>
    public RefInfo[] Refs
    {
        get
        {
            if (_refs is not null) return _refs;
            var list = new List<RefInfo>();
            _indirect = _visible = false;
            foreach (var t in Tokenizer.Tokenize(_text))
                if (t.Kind == TokenKind.Reference)
                {
                    list.Add(t.Ref!);
                    _indirect |= t.Ref!.LastSheet is not null || t.Ref.Kind is RefKind.Columns or RefKind.Rows;
                }
                else if (t.Kind is TokenKind.Name or TokenKind.Structured) _indirect = true;
                else if (t.Kind == TokenKind.Function)
                {
                    var name = t.In(_text).ToUpperInvariant();
                    _visible |= name is "SUBTOTAL" or "AGGREGATE" or "_XLFN.AGGREGATE";
                    _indirect |= name is "ROW" or "ROWS" or "COLUMN" or "COLUMNS" or "CELL" or "SHEET" or "SHEETS" or "_XLFN.SHEET" or "_XLFN.SHEETS" or "FORMULATEXT" or "_XLFN.FORMULATEXT" or "ADDRESS";
                }
            return _refs = [.. list];
        }
    }

    /// <summary>
    /// Its result can change by moving cells although its text stays: names, tables, sheets from … to, whole columns, and functions
    /// asking for places.
    /// </summary>
    public bool FeelsStructure => Refs.Length >= 0 && _indirect;

    /// <summary>Its result can change when rows are hidden or shown.</summary>
    public bool CountsVisible => Refs.Length >= 0 && _visible;
}

/// <summary>An array formula (Ctrl+Shift+Enter), a dynamic one that spills, or a data table; kept on its first cell.</summary>
internal sealed class ArrayFormula
{
    /// <summary>How many cells it fills from its own on; a dynamic one changes it with every result. Relative, so it moves along with the cell.</summary>
    public int Rows { get; set; } = 1;
    public int Columns { get; set; } = 1;
    public bool Dynamic { get; init; }
    /// <summary>Attributes of a data table (what-if) as they are in the file.</summary>
    public string? DataTable { get; init; }

    /// <summary>
    /// A data table as the engine computes it: "TABLE(kind, input, second input, formulas, values above, values beside)". Kind 2 has one formula in
    /// the corner and values along both edges, 1 puts the values above into the input cell, 0 those beside. Null when it stands at the edge of the sheet.
    /// </summary>
    public string? TableFormula(int row, int column)
    {
        if (DataTable is null || row == 0 || column == 0) return null;
        var area = At(row, column);
        CellRange above = new(row - 1, column, row - 1, area.Right), beside = new(row, column - 1, area.Bottom, column - 1);
        string first = Input("r1", "del1"), second = Input("r2", "del2");
        return Attribute("dt2D") is "1" or "true" ? $"TABLE(2,{first},{second},{new CellRef(row - 1, column - 1)},{above},{beside})"
            : Attribute("dtr") is "1" or "true" ? $"TABLE(1,{first},{first},{beside},{above},{beside})" : $"TABLE(0,{first},{first},{above},{above},{beside})";

        string Input(string name, string deleted) => Attribute(deleted) is "1" or "true" ? "#REF!" : Attribute(name) ?? "#REF!";
    }

    private string? Attribute(string name) => System.Text.RegularExpressions.Regex.Match(DataTable!, $"(?:^|\\s){name}=\"([^\"]*)\"") is { Success: true } m ? m.Groups[1].Value : null;

    /// <summary>The attributes of a data table standing at a place.</summary>
    public string TableAttributes(int row, int column) => System.Text.RegularExpressions.Regex.Replace(DataTable!, "(^|\\s)ref=\"[^\"]*\"", $"$1ref=\"{At(row, column)}\"");

    /// <summary>The same after rows or columns came or went; its input cells move along.</summary>
    public ArrayFormula Moved(Func<string, string> adjust)
    {
        if (DataTable is null) return Copy();
        var text = DataTable;
        foreach (var (name, deleted) in ((string, string)[])[("r1", "del1"), ("r2", "del2")])
        {
            if (Attribute(name) is not { } input || Attribute(deleted) is "1" or "true") continue;
            var now = adjust(input);
            text = System.Text.RegularExpressions.Regex.Replace(text, $"(^|\\s){name}=\"[^\"]*\"", now.Contains('#') ? $"$1{deleted}=\"1\" {name}=\"{input}\"" : $"$1{name}=\"{now}\"");
        }
        return new ArrayFormula { Dynamic = Dynamic, DataTable = text, Rows = Rows, Columns = Columns };
    }

    public CellRange At(int row, int column) => new(row, column, row + Rows - 1, column + Columns - 1);

    /// <summary>The same formula for another cell; <paramref name="empty"/>: without results so far.</summary>
    public ArrayFormula Copy(bool empty = false) => new() { Dynamic = Dynamic, DataTable = DataTable, Rows = empty ? 1 : Rows, Columns = empty ? 1 : Columns };
}

/// <summary>Rare attributes of a cell kept for saving (value metadata, phonetic flag) — already as XML.</summary>
internal sealed record CellAttributes(string Xml);

/// <summary>What does not fit into <see cref="Cell"/>: the formula, the text it gave, rare attributes.</summary>
internal struct CellExtra
{
    /// <summary>The formula without "=", in the file's (English) form; null when it comes from a template.</summary>
    public string? Formula;
    /// <summary>The last text result of the formula (results are not put into the string table).</summary>
    public string? Text;
    /// <summary><see cref="FormulaTemplate"/>, <see cref="ArrayFormula"/> or <see cref="CellAttributes"/>.</summary>
    public object? Info;

    public readonly bool HasFormula => Formula is not null || Info is FormulaTemplate or ArrayFormula;
}

/// <summary>Side entries in pages, so a big table grows without copying. Numbers are never reused: undo may still point at them.</summary>
internal sealed class ExtraTable
{
    private const int Shift = 10, Size = 1 << Shift;
    private CellExtra[][] _pages = new CellExtra[4][];
    private int _count = 1;

    public int Count => _count - 1;

    public int Add(in CellExtra e)
    {
        var id = _count;
        if (id > Cell.MaxExtra) throw new InvalidOperationException("Too many formulas.");
        var page = id >> Shift;
        if (page >= _pages.Length) Array.Resize(ref _pages, _pages.Length * 2);
        (_pages[page] ??= new CellExtra[Size])[id & (Size - 1)] = e;
        _count = id + 1;
        return id;
    }

    public ref CellExtra this[int id] => ref _pages[id >> Shift][id & (Size - 1)];
}
