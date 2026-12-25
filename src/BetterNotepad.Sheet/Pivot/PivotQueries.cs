using System.Globalization;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Pivots;

namespace BetterNotepad.Sheet;

/// <summary>A pivot table and where it stands.</summary>
public sealed record PivotPlace(Worksheet Sheet, PivotTable Table, CellRange Range);

/// <summary>GETPIVOTDATA: values of a report by the names of fields and items.</summary>
public sealed partial class Workbook
{
    bool ICellSource.HasReadablePivots
    {
        get
        {
            Editor.LoadPivotSheets();
            foreach (var s in _sheets)
                foreach (var p in s.Pivots)
                    if (p.State?.Value is null) return false;
            return true;
        }
    }

    /// <summary>
    /// The value a report shows for a value field and some items. It has to be visible: a folded item, a total that is switched off or a
    /// place described only in part has none, and gives #REF!.
    /// </summary>
    /// <param name="value">The name of the value field, or of its source column; null = given among <paramref name="words"/> (the old form of the function).</param>
    /// <param name="pairs">Field, item, field, item…</param>
    CellValue ICellSource.PivotValue(int sheet, int row, int column, string? value, CellValue[] pairs, string? words)
    {
        var s = Full(sheet);
        if (s.PivotAreaAt(row, column) is not { State.Value: { } state } area) return CellValue.Of(CellError.Ref);
        var t = state.Table;
        var asked = new Dictionary<int, int>();
        if (words is not null)
        {
            if (!Words(t, words, ref value, asked)) return CellValue.Of(CellError.NA);
        }
        else
            for (var i = 0; i + 1 < pairs.Length; i += 2)
            {
                if (pairs[i].Kind != ValueKind.Text || FieldNamed(t, pairs[i].Text) is not (>= 0 and var field) || PivotAnswers.Item(t, field, pairs[i + 1]) is not (>= 0 and var item) || (asked.TryGetValue(field, out var known) && known != item)) return CellValue.Of(CellError.Ref);
                asked[field] = item;
            }
        var data = value is null ? (t.ValueFields.Count == 1 ? 0 : -1) : ValueNamed(t, value);
        if (data < 0) return CellValue.Of(CellError.Ref);
        foreach (var (field, item) in asked)
            if (t.Fields[field].Axis is not (PivotAxis.Row or PivotAxis.Column) && !(t.PageFields.IndexOf(p => p.Field == field) is >= 0 and var at && t.PageFields[at].Item == item)) return CellValue.Of(CellError.Ref);
        if (PivotAnswers.Line(t, state.Lines.Rows, true, asked, data) is not (>= 0 and var r) || PivotAnswers.Line(t, state.Lines.Columns, false, asked, data) is not (>= 0 and var c)) return CellValue.Of(CellError.Ref);
        // a place without records is a 0, whatever the report writes there
        return s.Value(area.Range.Top + area.PageRows + state.Lines.HeaderRows + r, area.Range.Left + state.Lines.LabelColumns + c) is { IsEmpty: false } found ? found : CellValue.Of(0.0);
    }

    private static int FieldNamed(PivotTable t, string name)
    {
        for (var i = 0; i < t.Fields.Count; i++)
            if (string.Equals(t.NameOf(i), name, StringComparison.OrdinalIgnoreCase)) return i; // a field with a name of its own has no other
        return -1;
    }

    private static int ValueNamed(PivotTable t, string name)
    {
        name = name.Trim();
        if (t.ValueFields.IndexOf(v => string.Equals(v.Name.Trim(), name, StringComparison.OrdinalIgnoreCase)) is >= 0 and var own) return own;
        return t.ValueFields.IndexOf(v => string.Equals(t.NameOf(v.Field), name, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>The old form: names of a value field and of items in one text, with spaces between ("Sales North 'Item with spaces' Month[May]").</summary>
    private static bool Words(PivotTable t, string text, ref string? value, Dictionary<int, int> asked)
    {
        var parts = new List<string>();
        for (var i = 0; i < text.Length;)
        {
            if (text[i] == ' ')
            {
                i++;
                continue;
            }
            var start = i;
            var quoted = false;
            for (; i < text.Length && (quoted || text[i] != ' '); i++)
                if (text[i] == '\'') quoted = !quoted;
            parts.Add(text[start..i]);
        }
        for (var i = 0; i < parts.Count; i++)
        {
            var found = false;
            // names may have spaces without quotes: the longest one counts
            for (var n = parts.Count - i; n > 0 && !found; n--)
            {
                var name = string.Join(' ', parts.GetRange(i, n)).Replace("'", "", StringComparison.Ordinal);
                if (value is null && ValueNamed(t, name) >= 0) (value, found) = (name, true);
                else
                {
                    var only = -1;
                    if (name.EndsWith(']') && name.IndexOf('[') is > 0 and var open)
                    {
                        only = FieldNamed(t, name[..open]);
                        if (only < 0) continue;
                        name = name[(open + 1)..^1];
                    }
                    foreach (var f in ((IEnumerable<int>)t.RowFields).Concat(t.ColumnFields).Concat(((IEnumerable<PivotPageField>)t.PageFields).Select(p => p.Field)))
                    {
                        if (f < 0 || (only >= 0 && f != only) || asked.ContainsKey(f) || PivotAnswers.Item(t, f, CellValue.Of(name)) is not (>= 0 and var item)) continue;
                        asked[f] = item;
                        found = true;
                        break;
                    }
                }
                if (found) i += n - 1;
            }
            if (!found) return false;
        }
        return true;
    }

    /// <summary>
    /// The formula Excel writes when a cell of a pivot table is clicked while a formula is typed: GETPIVOTDATA(…) without "=", in the
    /// user's language; null when the cell shows no value (then its address is meant). <paramref name="from"/> = the sheet the formula stands on.
    /// </summary>
    public string? PivotFormula(Worksheet sheet, int row, int column, Worksheet from)
    {
        if (sheet.PivotAreaAt(row, column) is not { State.Value: { } state } area || sheet.PivotCellAt(row, column) is not { Kind: PivotCellKind.Value, Row: { } r, Column: { } c } cell) return null;
        var t = state.Table;
        if (!PivotAnswers.ShowsValues(t, r, true) || !PivotAnswers.ShowsValues(t, c, false)) return null;
        // only what gives this very cell is offered: a place that needs more than names of items keeps its address
        var asked = new Dictionary<int, int>();
        foreach (var x in ((IEnumerable<PivotCoordinate>)r.Items).Concat(c.Items))
            if (x.Item >= 0 && !asked.TryAdd(x.Field, x.Item)) return null;
        int top = area.Range.Top + area.PageRows + state.Lines.HeaderRows, left = area.Range.Left + state.Lines.LabelColumns;
        if (PivotAnswers.Line(t, state.Lines.Rows, true, asked, cell.Value) != row - top || PivotAnswers.Line(t, state.Lines.Columns, false, asked, cell.Value) != column - left) return null;
        var v = t.ValueFields[cell.Value];
        var source = t.Cache.Fields[v.Field].Name;
        // the source column is enough as long as it is meant by only one value field with its usual name
        var name = t.ValueFields.Count == 1 && v.Name == t.Cache.Words.ValueName(v.Function, source) ? source : v.Name;
        var corner = new CellRef(area.Range.Top + area.PageRows, area.Range.Left);
        var place = $"${CellRef.ColumnName(corner.Column)}${corner.Row + 1}";
        if (sheet != from) place = Office.Charts.ChartBuilder.Ref(sheet.Name, corner.Row, corner.Column, corner.Row, corner.Column);
        var text = $"GETPIVOTDATA({Quoted(name)},{place}";
        foreach (var line in (PivotLine[])[r, c])
            for (var i = 0; i < line.Items.Count; i++)
            {
                var (field, item) = line.Items[i];
                if (item < 0) continue;
                text += $",{Quoted(t.NameOf(field))},{PivotAnswers.Literal(t, field, item)}";
            }
        return FormulaForUser(text + ")");

        static string Quoted(string s) => "\"" + s.Replace("\"", "\"\"") + "\"";
    }
}
