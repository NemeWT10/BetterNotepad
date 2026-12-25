namespace BetterNotepad.Sheet.Conditional;

/// <summary>Puts the style of a pivot table under the cells' own formats, and moves the labels of grouped rows in as Excel does.</summary>
internal static class PivotLook
{
    public static CellStyle Over(Worksheet s, CellStyle own, int row, int column)
    {
        foreach (var p in s.Pivots)
        {
            if (row < p.Range.Top || row > p.Range.Bottom || column < p.Range.Left || p.Layout is not { } l) continue;
            var table = p.Range with { Top = p.Range.Top + p.PageRows };
            var style = s.Workbook.Styles.PivotStyle(l.StyleName);
            if (row < table.Top)
            {
                if (style is null || PageField(p, l, row, column) is not { } part) continue;
                var filter = new StyleSum(style, row, column);
                filter.Add(TableElement.Whole, new CellRange(p.Range.Top, column - (part == TableElement.PageValue ? 1 : 0), p.Range.Top + l.PageFieldRows - 1, column + (part == TableElement.PageLabel ? 1 : 0)));
                filter.Add(part, new CellRange(row, column, row, column));
                return filter.Under(own, s.Workbook.Styles.NormalFont);
            }
            if (column > table.Right) continue;
            var line = row - table.Top - l.HeaderRows;
            var r = line >= 0 && line < l.Rows.Length ? l.Rows[line] : default;
            if (l.Buttons && line >= 0 && column == table.Left && r.Kind is PivotLineKind.Data or PivotLineKind.Heading or PivotLineKind.Subtotal)
                own = own with { Alignment = own.Alignment with { Indent = own.Alignment.Indent + 1, Horizontal = own.Alignment.Horizontal == HorizontalAlign.General ? HorizontalAlign.Left : own.Alignment.Horizontal } };
            return style is null ? own : Styled(s, own, row, column, table, l, style);
        }
        return own;
    }

    private static CellStyle Styled(Worksheet s, CellStyle own, int row, int column, CellRange table, PivotLayout l, TableStyle style)
    {
        var sum = new StyleSum(style, row, column);
        Parts(row, column, table, l, style, sum);
        return sum.Under(own, s.Workbook.Styles.NormalFont);
    }

    /// <summary>The parts covering a cell, the less important first.</summary>
    private static void Parts(int row, int column, CellRange table, PivotLayout l, TableStyle style, StyleSum sum)
    {
        int line = row - table.Top - l.HeaderRows, field = column - table.Left - l.LabelColumns;
        var r = line >= 0 && line < l.Rows.Length ? l.Rows[line] : default;
        var c = field >= 0 && field < l.Columns.Length ? l.Columns[field] : default;
        var body = table with { Top = table.Top + l.HeaderRows };
        CellRange full = new(row, table.Left, row, table.Right), down = table with { Left = column, Right = column };
        sum.Add(TableElement.Whole, table);
        if (line >= 0)
        {
            if (l.ColumnStripes && field >= 0) Stripe(TableElement.ColumnStripe1, TableElement.ColumnStripe2, field, column, (from, to) => body with { Left = from, Right = to });
            if (l.RowStripes) Stripe(TableElement.RowStripe1, TableElement.RowStripe2, line, row, (from, to) => new CellRange(from, table.Left, to, table.Right));
        }
        if (l.LastColumn && c.Kind == PivotLineKind.Grand) sum.Add(TableElement.LastColumn, down);
        if (l.RowHeaders && field < 0) sum.Add(TableElement.FirstColumn, table with { Right = table.Left + l.LabelColumns - 1 });
        if (l.ColumnHeaders && line < 0)
        {
            var head = table with { Bottom = body.Top - 1 };
            sum.Add(TableElement.Header, head);
            // the corner over the labels, without the row of their own headings
            if (l.RowHeaders && field < 0 && line < -1) sum.Add(TableElement.FirstHeaderCell, new CellRange(table.Top, table.Left, body.Top - 2, table.Left + l.LabelColumns - 1));
        }
        var names = table.Top + l.FirstHeaderRow; // the names of columns start here, one row for each level
        if (c.Kind == PivotLineKind.Subtotal && row >= names) sum.Add(Level(TableElement.SubtotalColumn1, c.Level), down with { Top = names });
        if (r.Kind == PivotLineKind.Blank) sum.Add(TableElement.BlankRow, full);
        if (r.Kind == PivotLineKind.Subtotal) sum.Add(Level(TableElement.SubtotalRow1, r.Level), full);
        if (l.ColumnHeaders && line < 0 && field >= 0 && row >= names && (c.Kind == PivotLineKind.Data || (c.Kind == PivotLineKind.Subtotal && c.Level >= row - names))) sum.Add(Level(TableElement.ColumnSubheading1, row - names), full with { Left = table.Left + l.LabelColumns });
        if (l.RowHeaders && r.Kind == PivotLineKind.Heading) sum.Add(Level(TableElement.RowSubheading1, r.Level), full);
        // labels of outer groups in columns of their own
        if (l.RowHeaders && line >= 0 && line < l.Rows.Length && r.Kind == PivotLineKind.Data && column - table.Left is var level && level < l.LabelColumns - 1)
        {
            // over all rows of the group: those that repeat its item
            int from = line, to = line;
            while (from > 0 && l.Rows[from].Level > level && l.Rows[from - 1].Kind == PivotLineKind.Data) from--;
            while (to + 1 < l.Rows.Length && l.Rows[to + 1].Kind == PivotLineKind.Data && l.Rows[to + 1].Level > level) to++;
            sum.Add(Level(TableElement.RowSubheading1, level), new CellRange(body.Top + from, column, body.Top + to, column));
        }
        if (r.Kind == PivotLineKind.Grand) sum.Add(TableElement.Totals, full);

        void Stripe(TableElement first, TableElement second, int index, int at, Func<int, int, CellRange> area)
        {
            int a = style[first]?.Size ?? 1, b = style[second]?.Size ?? 1, i = index % (a + b), from = at - (i < a ? i : i - a);
            sum.Add(i < a ? first : second, area(from, from + (i < a ? a : b) - 1));
        }
    }

    private static TableElement Level(TableElement first, int level) => (TableElement)((int)first + Math.Min(level, 2));

    /// <summary>Page filters stand above the table: name and value side by side, further ones after a free column.</summary>
    private static TableElement? PageField(PivotArea p, PivotLayout l, int row, int column)
    {
        int line = row - p.Range.Top, at = column - p.Range.Left;
        if (l.PageFieldRows == 0 || line >= l.PageFieldRows || at % 3 == 2 || at / 3 * l.PageFieldRows + line >= l.PageFields) return null;
        return at % 3 == 0 ? TableElement.PageLabel : TableElement.PageValue;
    }
}
