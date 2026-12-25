using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Sheet.Pivots;

/// <summary>
/// Formats somebody gave to cells of a report. They belong to what a cell shows, not to its place: after sorting or growing "North, Total"
/// is still red. What the report itself gives a cell is no format of the user.
/// </summary>
internal sealed class PivotFormats
{
    /// <summary>What a cell shows: the line of its row and of its column, or its place in the header.</summary>
    private readonly record struct Place(string Row, string Column);

    private readonly Dictionary<Place, CellStyle> _styles = [];

    /// <summary>A built-in number keeps its meaning (short date…), a code of the file's own is taken as it is.</summary>
    public static CellStyle With(CellStyle style, string code, int? id) =>
        id is { } n and > 0 and < 164 && NumberFormats.BuiltIn(n, SheetCulture.English) == code ? style with { NumberFormat = code, BuiltInFormat = n } : style.WithFormat(code);

    /// <summary>Compares the cells with what the report gave them; null when nobody formatted anything.</summary>
    public static PivotFormats? Of(Worksheet s, CellRange table, CellRange range, PivotState state)
    {
        PivotFormats? all = null;
        var names = new Names(state, table);
        s.ForEachCell(table, (in SheetCell c) =>
        {
            var style = s.Workbook.Styles[c.StyleId];
            var plain = s.Workbook.Styles[0];
            // number format and alignment are the report's own most of the time: only fonts, colors and lines are looked at
            if (style.Font == plain.Font && style.Fill == plain.Fill && style.Border == plain.Border && style.Locked == plain.Locked && style.Alignment.Vertical is VerticalAlign.Bottom or VerticalAlign.Center) return;
            (all ??= new PivotFormats())._styles[names.Of(c.Row, c.Column)] = style;
        });
        _ = range;
        return all;
    }

    /// <summary>Gives the formats back to the cells that show the same things now.</summary>
    public void Restore(WorkbookEditor editor, Worksheet s, CellRange table, CellRange range, PivotState state)
    {
        _ = range;
        var names = new Names(state, table);
        var styles = s.Workbook.Styles;
        for (var row = table.Top; row <= table.Bottom; row++)
            for (var column = table.Left; column <= table.Right; column++)
            {
                if (!_styles.TryGetValue(names.Of(row, column), out var own) || !s.Store.TryGet(row, column, out var cell)) continue;
                var now = styles[cell.Style];
                cell.Style = styles.Add(now with { Font = own.Font, Fill = own.Fill, Border = own.Border, Locked = own.Locked, Alignment = own.Alignment.Vertical is VerticalAlign.Bottom or VerticalAlign.Center ? now.Alignment : own.Alignment });
                editor.PutCell(s, row, cell);
            }
    }

    /// <summary>Names for the rows and columns of a report that stay the same when they move.</summary>
    private sealed class Names(PivotState state, CellRange table)
    {
        private readonly string[] _rows = [.. state.Lines.Rows.Select(l => Of(l, state.Table))], _columns = [.. state.Lines.Columns.Select(l => Of(l, state.Table))];

        public Place Of(int row, int column)
        {
            int r = row - table.Top - state.Lines.HeaderRows, c = column - table.Left - state.Lines.LabelColumns;
            return new Place(r < 0 ? "h" + (r + state.Lines.HeaderRows) : r < _rows.Length ? _rows[r] : "", c < 0 ? "l" + (c + state.Lines.LabelColumns) : c < _columns.Length ? _columns[c] : "");
        }

        private static string Of(PivotLine l, PivotTable t) =>
            $"{(l.Kind == PivotLineKind.Heading ? PivotLineKind.Item : l.Kind)}{l.Function} {(l.Value >= 0 && l.Value < t.ValueFields.Count ? t.ValueFields[l.Value].Name : "")} {string.Join('|', ((IEnumerable<PivotCoordinate>)l.Items).Select(i => t.Cache.Fields[i.Field].Name + "=" + i.Item))}";
    }
}
