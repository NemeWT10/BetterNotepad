using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Office.Tests.Formulas;

/// <summary>A small workbook in memory behind <see cref="ICellSource"/>.</summary>
internal sealed class FakeWorkbook : ICellSource
{
    public sealed class Cell
    {
        public CellValue Value;
        public string? Formula;
        public FormulaMode Mode;
        public CellRange Area;
    }

    public readonly List<(string Name, SortedDictionary<(int Row, int Column), Cell> Cells)> Sheets = [];
    public readonly Dictionary<string, string> Names = new(StringComparer.OrdinalIgnoreCase);
    public readonly List<TableInfo> Tables = [];
    public readonly HashSet<(int Sheet, int Row)> Hidden = [];
    public readonly HashSet<(int Sheet, int Row)> Filtered = [];
    public int Writes;

    public FakeWorkbook(params string[] sheets)
    {
        foreach (var s in sheets.Length == 0 ? ["Sheet1"] : sheets) Sheets.Add((s, []));
    }

    public Cell At(int sheet, int row, int column)
    {
        if (!Sheets[sheet].Cells.TryGetValue((row, column), out var cell))
            Sheets[sheet].Cells[(row, column)] = cell = new Cell { Area = new CellRange(row, column, row, column) };
        return cell;
    }

    /// <summary>Puts a value or, for text starting with "=", a formula at "B7" (or "Data!B7").</summary>
    public FakeWorkbook Set(string address, object? content, FormulaMode mode = FormulaMode.Normal, string? area = null)
    {
        var (sheet, at) = Where(address);
        if (content is null) { Sheets[sheet].Cells.Remove((at.Row, at.Column)); return this; }
        var cell = At(sheet, at.Row, at.Column);
        cell.Formula = null;
        cell.Mode = mode;
        cell.Area = area is null ? new CellRange(at) : CellRange.Parse(area)!.Value;
        if (content is string s && s.StartsWith('=')) { cell.Formula = s[1..]; cell.Value = default; }
        else cell.Value = Of(content);
        return this;
    }

    public static CellValue Of(object content) => content switch
    {
        string s when CellValue.ParseError(s) is { } e => CellValue.Of(e),
        string s => CellValue.Of(s),
        bool b => CellValue.Of(b),
        int i => CellValue.Of((double)i),
        double d => CellValue.Of(d),
        CellError e => CellValue.Of(e),
        _ => CellValue.Empty,
    };

    public (int Sheet, CellRef At) Where(string address)
    {
        var bang = address.IndexOf('!');
        var sheet = bang < 0 ? 0 : SheetIndex(address[..bang]);
        return (sheet, CellRef.Parse(address[(bang + 1)..])!.Value);
    }

    public CellValue Get(string address)
    {
        var (sheet, at) = Where(address);
        return Value(sheet, at.Row, at.Column);
    }

    public int SheetIndex(string name) => Sheets.FindIndex(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));
    public string SheetName(int sheet) => Sheets[sheet].Name;
    public int SheetCount => Sheets.Count;
    public CellValue Value(int sheet, int row, int column) => Sheets[sheet].Cells.TryGetValue((row, column), out var c) ? c.Value : CellValue.Empty;

    public void ForEach(int sheet, CellRange range, CellVisitor visit)
    {
        var cells = Sheets[sheet].Cells;
        if ((long)range.Rows * range.Columns <= cells.Count)
        {
            for (var r = range.Top; r <= range.Bottom; r++)
                for (var c = range.Left; c <= range.Right; c++)
                    if (cells.TryGetValue((r, c), out var cell) && !cell.Value.IsEmpty) visit(r, c, cell.Value);
            return;
        }
        foreach (var (key, cell) in cells)
            if (range.Contains(key.Row, key.Column) && !cell.Value.IsEmpty) visit(key.Row, key.Column, cell.Value);
    }

    public CellRange? Used(int sheet)
    {
        var cells = Sheets[sheet].Cells;
        if (cells.Count == 0) return null;
        int top = int.MaxValue, left = int.MaxValue, bottom = 0, right = 0;
        foreach (var (r, c) in cells.Keys)
        {
            top = Math.Min(top, r);
            left = Math.Min(left, c);
            bottom = Math.Max(bottom, r);
            right = Math.Max(right, c);
        }
        return new CellRange(top, left, bottom, right);
    }

    public string? DefinedName(string name, int fromSheet) => Names.GetValueOrDefault(name);
    public TableInfo? TableByName(string name) => Tables.Find(t => string.Equals(t.Name, name, StringComparison.OrdinalIgnoreCase));
    public TableInfo? TableAt(int sheet, int row, int column) => Tables.Find(t => t.Sheet == sheet && t.Range.Contains(row, column));
    public bool IsRowHidden(int sheet, int row, bool onlyByFilter) => Filtered.Contains((sheet, row)) || !onlyByFilter && Hidden.Contains((sheet, row));
    public CellRef? ArrayAnchor(int sheet, int row, int column)
    {
        foreach (var (key, c) in Sheets[sheet].Cells)
            if (c.Formula is not null && c.Mode != FormulaMode.Normal && c.Area.Contains(row, column) && key != (row, column)) return new CellRef(key.Row, key.Column);
        return null;
    }

    public string? Formula(int sheet, int row, int column) => Sheets[sheet].Cells.TryGetValue((row, column), out var c) ? c.Formula : null;

    public void ForEachFormula(FormulaVisitor visit)
    {
        for (var s = 0; s < Sheets.Count; s++)
            foreach (var (key, cell) in Sheets[s].Cells.ToList())
                if (cell.Formula is not null) visit(s, key.Row, key.Column, cell.Formula);
    }

    /// <summary>Gives the formulas of a column as one template, the way a workbook with shared formulas does (all the column's cells must hold the same).</summary>
    public bool Templates { get; init; }

    public bool ForEachTemplate(TemplateVisitor visit)
    {
        if (!Templates) return false;
        var templates = new Dictionary<int, (string Text, int Row)>();
        foreach (var (key, cell) in Sheets[0].Cells.Where(c => c.Value.Formula is not null)) templates[key.Column] = (cell.Formula!, key.Row);
        foreach (var (key, cell) in Sheets[0].Cells.ToList())
            if (cell.Formula is not null) visit(0, key.Row, key.Column, templates[key.Column].Text, templates[key.Column].Text, templates[key.Column].Row, key.Column);
        return true;
    }

    public Iteration? Iteration { get; set; }

    public readonly Dictionary<(int Sheet, int Row, int Column), CellAppearance> Looks = [];

    public CellAppearance Look(int sheet, int row, int column) => Looks.GetValueOrDefault((sheet, row, column), CellAppearance.Default);

    public FormulaMode Mode(int sheet, int row, int column, out CellRange area)
    {
        var cell = At(sheet, row, column);
        area = cell.Area;
        return cell.Mode;
    }

    public void SetResult(int sheet, int row, int column, CellValue value)
    {
        Writes++;
        var anchor = At(sheet, row, column);
        var previous = anchor.Area;
        var area = new CellRange(row, column, row, column);
        if (value.Kind == ValueKind.Array)
        {
            var a = value.Array;
            area = new CellRange(row, column, row + a.GetLength(0) - 1, column + a.GetLength(1) - 1);
            for (var r = 0; r < a.GetLength(0); r++)
                for (var c = 0; c < a.GetLength(1); c++) At(sheet, row + r, column + c).Value = a[r, c];
        }
        else anchor.Value = value;
        if (anchor.Mode == FormulaMode.Normal) return;
        for (var r = previous.Top; r <= previous.Bottom; r++)
            for (var c = previous.Left; c <= previous.Right; c++)
                if (!area.Contains(r, c) && Formula(sheet, r, c) is null && Sheets[sheet].Cells.TryGetValue((r, c), out var old) && old.Mode == FormulaMode.Normal && !_typed.Contains((sheet, r, c)))
                    Sheets[sheet].Cells.Remove((r, c));
        anchor.Area = area;
    }

    private readonly HashSet<(int, int, int)> _typed = [];

    /// <summary>Puts content as if typed: over a spill it stays when the formula takes its cells back, an anchor replaced frees its cells.</summary>
    public void Enter(string address, object? content, bool dynamic = false)
    {
        var (sheet, at) = Where(address);
        if (Sheets[sheet].Cells.TryGetValue((at.Row, at.Column), out var old) && old.Mode == FormulaMode.Dynamic) SetResult(sheet, at.Row, at.Column, CellValue.Empty);
        if (content is null) _typed.Remove((sheet, at.Row, at.Column));
        else _typed.Add((sheet, at.Row, at.Column));
        Set(address, content, dynamic ? FormulaMode.Dynamic : FormulaMode.Normal);
    }

    /// <summary>Types and recalculates.</summary>
    public void Type(string address, object? content, CalcEngine engine)
    {
        Enter(address, content);
        var (sheet, at) = Where(address);
        engine.CellChanged(sheet, at.Row, at.Column);
        engine.Recalculate();
    }

    public bool Date1904 { get; set; }

    /// <summary>The Polish separators and names Excel used for the recorded results.</summary>
    private static readonly System.Globalization.CultureInfo Culture = new("pl-PL");

    /// <summary>Enough of Excel's number formats for the tests; the real ones have tests of their own.</summary>
    public string FormatNumber(double value, string format)
    {
        if (format == "General") return value.ToString("R", Culture);
        format = format.Replace("[Red]", "");
        if (!System.Text.RegularExpressions.Regex.IsMatch(format, "[ymdhs]", System.Text.RegularExpressions.RegexOptions.IgnoreCase))
        {
            var n = (System.Globalization.NumberFormatInfo)Culture.NumberFormat.Clone();
            n.NumberGroupSeparator = " ";
            return value.ToString(format, n);
        }
        var date = new DateTime(1899, 12, 30).AddDays(value);
        var hours = format.Contains("[h]");
        format = format.Replace("[h]", Math.Floor(value * 24 + 1e-9).ToString("0"));
        return System.Text.RegularExpressions.Regex.Replace(format, "y+|m+|d+|h+|s+", t =>
        {
            var token = t.Value.ToLowerInvariant();
            var minutes = token[0] == 'm' && hours;
            hours = token[0] == 'h';
            return token[0] switch
            {
                'y' => date.ToString(token.Length > 2 ? "yyyy" : "yy", Culture), 'm' when minutes => date.ToString("mm", Culture), 'm' => token.Length == 1 ? date.Month.ToString() : token.Length == 4 ? Culture.DateTimeFormat.GetMonthName(date.Month) : date.ToString(token.ToUpperInvariant(), Culture),
                'd' => token.Length == 1 ? date.Day.ToString() : date.ToString(token, Culture), 'h' => date.Hour.ToString(new string('0', token.Length)), _ => date.Second.ToString(new string('0', token.Length)),
            };
        }, System.Text.RegularExpressions.RegexOptions.IgnoreCase);
    }
}
