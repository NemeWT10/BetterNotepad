using System.Globalization;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>A range as OpenDocument names it: "Sheet1.$B$2:.$B$7", "'My sheet'.A1".</summary>
public readonly record struct OdfRange(string Sheet, int Row1, int Column1, int Row2, int Column2)
{
    /// <summary>The table a chart carries with it.</summary>
    public const string Local = "local-table";

    public bool IsLocal => Sheet == Local;

    public int Count => (int)Math.Min((long)(Row2 - Row1 + 1) * (Column2 - Column1 + 1), 1 << 20);

    /// <summary>Several ranges may stand one after the other; what is no plain place is left out.</summary>
    public static List<OdfRange> Parse(string? s)
    {
        var list = new List<OdfRange>();
        for (var at = 0; s is not null && at < s.Length;)
        {
            while (at < s.Length && s[at] is ' ' or ';') at++;
            var from = at;
            for (var quoted = false; at < s.Length && (quoted || s[at] is not (' ' or ';')); at++)
                if (s[at] == '\'') quoted = !quoted;
            if (at > from && One(s[from..at]) is { } r) list.Add(r);
        }
        return list;
    }

    private static OdfRange? One(string s)
    {
        var quoted = false;
        var colon = -1;
        for (var i = 0; i < s.Length && colon < 0; i++)
            if (s[i] == '\'') quoted = !quoted;
            else if (s[i] == ':' && !quoted) colon = i;
        var first = Place(colon < 0 ? s : s[..colon]);
        var last = colon < 0 ? first : Place(s[(colon + 1)..]);
        if (first is not { } a || last is not { } b) return null;
        return new OdfRange(a.Sheet, Math.Min(a.Row, b.Row), Math.Min(a.Column, b.Column), Math.Max(a.Row, b.Row), Math.Max(a.Column, b.Column));
    }

    private static (string Sheet, int Row, int Column)? Place(string s)
    {
        var dot = s.LastIndexOf('.');
        var sheet = dot <= 0 ? "" : s[..dot].TrimStart('$');
        if (sheet.StartsWith('\'')) sheet = sheet.Trim('\'').Replace("''", "'", StringComparison.Ordinal);
        var cell = s[(dot + 1)..].Replace("$", "", StringComparison.Ordinal);
        var letters = cell.TakeWhile(char.IsAsciiLetter).Count();
        if (letters is 0 or > 3 || !int.TryParse(cell.AsSpan(letters), NumberStyles.None, CultureInfo.InvariantCulture, out var row) || row < 1) return null;
        return (sheet, row - 1, cell[..letters].Aggregate(0, (n, c) => n * 26 + (char.ToUpperInvariant(c) - 'A' + 1)) - 1);
    }

    /// <summary>As a formula of Office; <paramref name="local"/> is the name the table of the chart gets there.</summary>
    public string Formula(string local) => ChartBuilder.Ref(IsLocal || Sheet.Length == 0 ? local : Sheet, Row1, Column1, Row2, Column2);

    /// <summary>For a chart: "local-table.$B$2:local-table.$B$7".</summary>
    public override string ToString()
    {
        var sheet = Sheet.All(c => char.IsLetterOrDigit(c) || c is '-' or '_') ? Sheet : "'" + Sheet.Replace("'", "''", StringComparison.Ordinal) + "'";
        static string Cell(int row, int column)
        {
            var s = "";
            for (var c = column + 1; c > 0; c = (c - 1) / 26) s = (char)('A' + (c - 1) % 26) + s;
            return $"${s}${(row + 1).ToString(CultureInfo.InvariantCulture)}";
        }
        return Row1 == Row2 && Column1 == Column2 ? $"{sheet}.{Cell(Row1, Column1)}" : $"{sheet}.{Cell(Row1, Column1)}:{sheet}.{Cell(Row2, Column2)}";
    }
}

/// <summary>The values a chart carries with it: a table with a row of names and a column of categories.</summary>
public sealed class OdfChartTable
{
    private const int MaxRows = 100_000, MaxColumns = 2_000;

    private readonly List<List<object?>> _rows = [];

    /// <summary>Rows of cells: text, double or null.</summary>
    public IReadOnlyList<IReadOnlyList<object?>> Rows => _rows;

    public int Columns { get; private set; }

    public object? this[int row, int column] => row < _rows.Count && column < _rows[row].Count ? _rows[row][column] : null;

    public static OdfChartTable? Read(OdfDocument document, XElem? table)
    {
        if (table is null) return null;
        var t = new OdfChartTable();
        t.Collect(document, table);
        return t._rows.Count == 0 ? null : t;
    }

    private void Collect(OdfDocument document, XElem holder)
    {
        foreach (var e in holder.Children)
        {
            if (e.Name is "table:table-header-rows" or "table:table-rows" or "table:table-row-group") Collect(document, e);
            if (e.Name != "table:table-row") continue;
            var row = new List<object?>();
            foreach (var c in e.Children)
            {
                if (c.Name is not ("table:table-cell" or "table:covered-table-cell")) continue;
                object? value = c["office:value-type"] switch
                {
                    "float" or "percentage" or "currency" => OdfUnits.Number(c["office:value"]) is { } v ? v : null,
                    "date" => OdfUnits.Date(c["office:date-value"]) is { } d ? (d - new DateTime(1899, 12, 30)).TotalDays : null,
                    _ => c.Child("text:p") is null ? null : string.Join(' ', c.ChildrenNamed("text:p").Select(document.Content.PlainText)) is { Length: > 0 } s ? s : null,
                };
                for (var n = Math.Clamp(c.Int("table:number-columns-repeated") ?? 1, 1, MaxColumns); n > 0 && row.Count < MaxColumns; n--) row.Add(value);
            }
            while (row.Count > 0 && row[^1] is null) row.RemoveAt(row.Count - 1);
            for (var n = Math.Clamp(e.Int("table:number-rows-repeated") ?? 1, 1, row.Count == 0 ? 1 : MaxRows); n > 0 && _rows.Count < MaxRows; n--) _rows.Add(row);
            Columns = Math.Max(Columns, row.Count);
        }
    }

    public List<object?> Values(OdfRange r)
    {
        var list = new List<object?>();
        for (var i = r.Row1; i <= r.Row2 && list.Count < MaxRows; i++)
            for (var k = r.Column1; k <= r.Column2 && list.Count < MaxRows; k++) list.Add(this[i, k]);
        return list;
    }

    /// <summary>For the workbook inside of a chart.</summary>
    public object?[,] ToCells()
    {
        var cells = new object?[Math.Max(1, _rows.Count), Math.Max(1, Columns)];
        for (var i = 0; i < _rows.Count; i++)
            for (var k = 0; k < _rows[i].Count; k++) cells[i, k] = _rows[i][k];
        return cells;
    }
}
