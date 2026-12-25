using System.Globalization;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Sheet;

/// <summary>
/// What a file remembers of the workbooks its formulas refer to: "[1]Rates!B2" is the first of them. The other files are never opened;
/// formulas are computed with the values kept here, as Excel does as long as nobody refreshes the links.
/// </summary>
internal sealed class LinkedBooks
{
    private readonly Workbook _book;
    private readonly string[] _parts;
    private readonly Dictionary<long, CellValue>?[][] _cells;
    private readonly string[]?[] _sheets;

    public LinkedBooks(Workbook book, IEnumerable<string?> parts)
    {
        _book = book;
        _parts = [.. parts.Select(p => p ?? "")];
        _cells = new Dictionary<long, CellValue>?[_parts.Length][];
        _sheets = new string[]?[_parts.Length];
    }

    /// <summary>The remembered cells of a sheet, null when the file knows nothing of it.</summary>
    private Dictionary<long, CellValue>? Sheet(string book, string? sheet)
    {
        if (sheet is null || !int.TryParse(book.AsSpan().Trim("[]"), NumberStyles.None, CultureInfo.InvariantCulture, out var n) || n < 1 || n > _parts.Length) return null;
        lock (_parts)
        {
            if (_sheets[n - 1] is null) Load(n - 1);
            var i = Array.FindIndex(_sheets[n - 1]!, s => string.Equals(s, sheet, StringComparison.OrdinalIgnoreCase));
            return i < 0 ? null : _cells[n - 1][i];
        }
    }

    public bool Knows(string book, string? sheet) => Sheet(book, sheet) is not null;

    public CellValue[,]? Read(string book, string? sheet, CellRange range)
    {
        if (Sheet(book, sheet) is not { } cells) return null;
        if ((long)range.Rows * range.Columns > 100_000)
        {
            // Whole columns: as far as anything is remembered.
            var used = cells.Keys.Select(k => (Row: (int)(k >> 16), Column: (int)(k & 0xFFFF))).Where(c => range.Contains(c.Row, c.Column)).ToList();
            range = used.Count == 0 ? new CellRange(range.TopLeft) : new CellRange(range.Top, range.Left, used.Max(c => c.Row), used.Max(c => c.Column));
        }
        var r = new CellValue[range.Rows, range.Columns];
        for (var i = 0; i < range.Rows; i++)
            for (var j = 0; j < range.Columns; j++) r[i, j] = cells.GetValueOrDefault(Key(range.Top + i, range.Left + j));
        return r;
    }

    private static long Key(int row, int column) => (long)row << 16 | (uint)column;

    private void Load(int n)
    {
        (_sheets[n], _cells[n]) = ([], []);
        if (_parts[n].Length == 0 || !_book.Package.Exists(_parts[n]) || XmlParser.Parse(_book.Package.ReadText(_parts[n])).Child("x:externalBook") is not { } link) return;
        var names = (link.Child("x:sheetNames")?.ChildrenNamed("x:sheetName") ?? []).Select(s => s["val"] ?? "").ToArray();
        var cells = new Dictionary<long, CellValue>?[names.Length];
        foreach (var data in link.Child("x:sheetDataSet")?.ChildrenNamed("x:sheetData") ?? [])
        {
            if (data.Int("sheetId") is not { } id || (uint)id >= (uint)names.Length) continue;
            var found = cells[id] = new Dictionary<long, CellValue>();
            foreach (var row in data.ChildrenNamed("x:row"))
                foreach (var cell in row.ChildrenNamed("x:cell"))
                    if (CellRef.Parse(cell["r"] ?? "") is { } at && cell.Child("x:v")?.Text is { } text) found[Key(at.Row, at.Column)] = Value(cell["t"], text);
        }
        (_sheets[n], _cells[n]) = (names, cells);

        static CellValue Value(string? type, string text) => type switch
        {
            "str" or "s" => CellValue.Of(text), "b" => CellValue.Of(text is "1" or "true"), "e" => CellValue.Of(CellValue.ParseError(text) ?? CellError.Value),
            _ => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? CellValue.Of(d) : CellValue.Of(text),
        };
    }
}
