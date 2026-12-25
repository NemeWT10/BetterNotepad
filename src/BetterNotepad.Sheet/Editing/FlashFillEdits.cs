namespace BetterNotepad.Sheet;

/// <summary>Filling a column by examples.</summary>
public sealed partial class WorkbookEditor
{
    /// <summary>
    /// Fills the empty cells of a column the way its filled ones were made from the cells beside them. Gives the filled cells; empty
    /// when no way was found.
    /// </summary>
    public IReadOnlyList<CellRef> FillByExample(Worksheet s, CellRef cell)
    {
        s.WaitLoaded();
        var region = CurrentRegion(s, cell.Row, cell.Column);
        var top = region.Top + (region.Rows > 1 && HasHeader(s, region) ? 1 : 0);
        if (s.TableAt(cell.Row, cell.Column) is { } table) (region, top) = (table.Body, table.Body.Top);
        if (region.Columns < 2 || cell.Column < region.Left || cell.Column > region.Right || region.Bottom - top > 100_000) return [];
        // columns of sources: those on the left first, the nearest of them first
        int[] columns = [.. Enumerable.Range(region.Left, region.Columns).Where(c => c != cell.Column).OrderBy(c => c > cell.Column).ThenBy(c => Math.Abs(c - cell.Column)).Take(12).Order()];
        var lines = Enumerable.Range(top, region.Bottom - top + 1).Where(r => !s.IsRowHidden(r)).ToArray();
        var rows = new string[lines.Length][];
        var examples = new List<(int, string)>();
        for (var i = 0; i < lines.Length; i++)
        {
            rows[i] = [.. columns.Select(c => Shown(lines[i], c))];
            if (Shown(lines[i], cell.Column) is { Length: > 0 } text) examples.Add((i, text));
        }
        if (examples.Count is 0 or > 200) return [];
        var results = FlashFill.Run(rows, examples);
        if (results is null && examples.Count > 1 && examples[0].Item1 == 0)
        {
            // the first row may hold headings that do not look like it
            examples.RemoveAt(0);
            results = FlashFill.Run([.. rows.Select(static (r, i) => i == 0 ? [.. r.Select(static _ => "")] : r)], examples);
        }
        if (results is null) return [];
        var filled = new List<CellRef>();
        Edit("Edit.FlashFill", s, () =>
        {
            var like = CellAt(s, lines[examples[0].Item1], cell.Column).Style;
            for (var i = 0; i < lines.Length; i++)
            {
                if (results[i] is not { Length: > 0 } text) continue;
                if (s.HasFormula(lines[i], cell.Column)) continue;
                if (_book.Styles[like].NumberFormat != "General" || _book.Styles[like].QuotePrefix) Restyle(s, lines[i], cell.Column, x => x with { NumberFormat = _book.Styles[like].NumberFormat, BuiltInFormat = _book.Styles[like].BuiltInFormat, QuotePrefix = _book.Styles[like].QuotePrefix });
                // texts stay texts: "007" from "AB-007" is no number when the example was none
                if (s.Value(lines[examples[0].Item1], cell.Column).Kind == ValueKind.Text) Put(s, lines[i], CellOf(s, cell.Column, CellAt(s, lines[i], cell.Column).Style, CellValue.Of(text)));
                else Input(s, lines[i], cell.Column, text, ExcelLikeInput, formulasMayFail: true);
                filled.Add(new CellRef(lines[i], cell.Column));
            }
        });
        return filled;

        string Shown(int row, int column) => s.Text(row, column).Text.Replace('\u00A0', ' ');
    }
}
