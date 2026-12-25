namespace BetterNotepad.Sheet.Pivots;

public enum PivotLineKind : byte
{
    /// <summary>The innermost item, or a folded one: its cells are values.</summary>
    Item,
    /// <summary>An outer item in a line of its own, with its subtotal beside it or without values.</summary>
    Heading,
    Subtotal, Blank, GrandTotal,
}

/// <summary>What one row (or column) of a report stands for.</summary>
public sealed record PivotLine(PivotLineKind Kind)
{
    /// <summary>The items from the outermost field to the one of this line; a subtotal ends with its item, a grand total has none. The place of the values is not in it.</summary>
    public Seq<PivotCoordinate> Items { get; init; }
    /// <summary>The value field of this line when the values stand on this axis (or there is only one), else -1.</summary>
    public int Value { get; init; } = -1;
    /// <summary>The function of a subtotal that has its own; null = that of the value field.</summary>
    public PivotFunction? Function { get; init; }
    /// <summary>How far in: the place among the fields of the axis.</summary>
    public int Level { get; init; }
    /// <summary>How many of the outer items are those of the line before and not written again.</summary>
    internal int Repeats { get; init; }

    /// <summary>The items with the value field at its place among them, as the file lists them.</summary>
    internal List<PivotCoordinate> Path(Seq<int> axis)
    {
        var path = new List<PivotCoordinate>();
        if (Kind == PivotLineKind.GrandTotal) return path;
        var next = 0;
        for (var k = 0; k < axis.Count && k <= Level; k++)
            if (axis[k] == PivotTable.Values) path.Add(new PivotCoordinate(PivotTable.Values, Math.Max(0, Value)));
            else if (next < Items.Count) path.Add(Items[next++]);
        return path;
    }
}

public enum PivotCellKind : byte
{
    /// <summary>Belongs to the range, but says nothing.</summary>
    Empty,
    /// <summary>Name and chosen item of a page filter.</summary>
    PageLabel, PageValue,
    /// <summary>The name of a field over its items (in the compact form "Row Labels" for all fields of the axis).</summary>
    RowHeader, ColumnHeader,
    /// <summary>The name of a value field, or "Values".</summary>
    ValueHeader,
    RowItem, ColumnItem, Value,
}

/// <summary>What a cell of a pivot table is, for menus, double clicks, dragging and buttons.</summary>
public sealed record PivotCell(PivotCellKind Kind)
{
    /// <summary>The field of a label or an item; <see cref="PivotTable.Values"/> for names of value fields; -1 = none.</summary>
    public int Field { get; init; } = -1;
    /// <summary>The item, or the number of the value field.</summary>
    public int Item { get; init; } = -1;
    public PivotAxis Axis { get; init; }
    /// <summary>The lines the cell belongs to (null outside of the rows / columns with items).</summary>
    public PivotLine? Row { get; init; }
    public PivotLine? Column { get; init; }
    /// <summary>The value field of a value, or of its header; -1 = none.</summary>
    public int Value { get; init; } = -1;
    /// <summary>The filter arrow is drawn here; for the compact form it is for all fields of the axis.</summary>
    public bool HasFilterButton { get; init; }
    /// <summary>A funnel instead of the arrow.</summary>
    public bool IsFiltered { get; init; }
    public PivotSortOrder Sorted { get; init; }
    /// <summary>true = a "-" to fold, false = a "+" to unfold, null = no button.</summary>
    public bool? Expanded { get; init; }
    public bool IsTotal => Row?.Kind is PivotLineKind.Subtotal or PivotLineKind.GrandTotal || Column?.Kind is PivotLineKind.Subtotal or PivotLineKind.GrandTotal;
}

/// <summary>Which rows, columns and cells of a report on a sheet are what.</summary>
public sealed partial class PivotReport
{
    /// <summary>With the page filters above.</summary>
    public required CellRange Range { get; init; }
    /// <summary>Without them.</summary>
    public required CellRange Table { get; init; }
    /// <summary>Rows above the first line, columns left of the first value.</summary>
    public required int HeaderRows { get; init; }
    public required int LabelColumns { get; init; }
    public required IReadOnlyList<PivotLine> Rows { get; init; }
    public required IReadOnlyList<PivotLine> Columns { get; init; }

    /// <summary>The cells with values.</summary>
    public CellRange Body => new(Table.Top + HeaderRows, Table.Left + LabelColumns, Table.Bottom, Table.Right);

    internal static PivotReport Of(PivotArea p, PivotState s)
    {
        var table = p.Range with { Top = p.Range.Top + p.PageRows };
        // the page filters may reach further to the right than the table
        return new PivotReport { Range = p.Range, Table = table, HeaderRows = s.Lines.HeaderRows, LabelColumns = s.Lines.LabelColumns, Rows = s.Lines.Rows, Columns = s.Lines.Columns, Lines = s.Lines };
    }

    private PivotLines? Lines { get; init; }

    /// <summary>What a cell inside of <see cref="Range"/> (or among the page filters, which can reach further right) is.</summary>
    internal PivotCell CellAt(PivotTable t, int row, int column)
    {
        if (row < Table.Top) return Page(t, row - Range.Top, column - Range.Left);
        if (t.RowFields.Count + t.ColumnFields.Count + t.ValueFields.Count == 0) return new PivotCell(PivotCellKind.Empty);
        int r = row - Table.Top, c = column - Table.Left;
        if (r < HeaderRows) return c < LabelColumns ? RowHeader(t, r, c) : ColumnHeader(t, r, c - LabelColumns);
        r -= HeaderRows;
        if (r >= Rows.Count) return new PivotCell(PivotCellKind.Empty);
        var line = Rows[r];
        if (c < LabelColumns)
        {
            // without fields on the rows the name of the value stands beside its line
            if (t.RowFields.Count == 0) return new PivotCell(PivotCellKind.ValueHeader) { Field = PivotTable.Values, Item = 0, Value = 0, Axis = PivotAxis.Row, Row = line };
            if (line.Kind == PivotLineKind.GrandTotal) return new PivotCell(c == 0 ? PivotCellKind.RowItem : PivotCellKind.Empty) { Axis = PivotAxis.Row, Row = line, Value = line.Value };
            var path = line.Path(t.RowFields);
            for (var k = path.Count - 1; k >= 0 && line.Kind != PivotLineKind.Blank; k--)
            {
                if (PivotEngine.LabelPlace(t, k).Column != c) continue;
                if (line.Kind == PivotLineKind.Subtotal ? k < line.Level && k < line.Repeats && !Repeated(t, path[k]) : k < line.Repeats && !Repeated(t, path[k])) break;
                return Item(t, path[k], PivotAxis.Row, line, k == line.Level) with { Row = line };
            }
            return new PivotCell(PivotCellKind.Empty) { Axis = PivotAxis.Row, Row = line };
        }
        c -= LabelColumns;
        if (c >= Columns.Count || t.ValueFields.Count == 0) return new PivotCell(PivotCellKind.Empty) { Row = line };
        var of = t.RowFields.IndexOf(f => f == PivotTable.Values) >= 0 ? line.Value : Columns[c].Value;
        return new PivotCell(line.Kind == PivotLineKind.Blank ? PivotCellKind.Empty : PivotCellKind.Value) { Row = line, Column = Columns[c], Value = Math.Clamp(of, 0, t.ValueFields.Count - 1), Axis = PivotAxis.Value };
    }

    private static bool Repeated(PivotTable t, PivotCoordinate at) => at.Field >= 0 && at.Item >= 0 && t.Fields[at.Field].RepeatLabels;

    private PivotCell Page(PivotTable t, int row, int column)
    {
        int rows = Math.Max(1, Lines?.PageRows ?? 1), columns = Math.Max(1, Lines?.PageColumns ?? 1);
        if (row >= rows || column % 3 == 2 || column / 3 >= columns) return new PivotCell(PivotCellKind.Empty);
        var i = t.Options.PageOverThenDown ? row * columns + column / 3 : column / 3 * rows + row;
        if (i >= t.PageFields.Count) return new PivotCell(PivotCellKind.Empty);
        var p = t.PageFields[i];
        var isValue = column % 3 == 1;
        return new PivotCell(isValue ? PivotCellKind.PageValue : PivotCellKind.PageLabel) { Field = p.Field, Item = p.Item, Axis = PivotAxis.Page, HasFilterButton = isValue && t.Fields[p.Field].ShowButton, IsFiltered = t.IsFiltered(p.Field) };
    }

    private PivotCell RowHeader(PivotTable t, int row, int column)
    {
        if (row == HeaderRows - 1 && t.RowFields.Count > 0 && t.Options.ShowHeaders)
            for (var k = 0; k < t.RowFields.Count; k++)
                if (PivotEngine.LabelPlace(t, k).Column == column) return Header(t, t.RowFields[k], PivotAxis.Row, ((IEnumerable<int>)t.RowFields).Where((_, i) => PivotEngine.LabelPlace(t, i).Column == column));
        return row == 0 && column == 0 && t.ValueFields.Count == 1 && t.ColumnFields.Count > 0 && t.RowFields.Count > 0 ? new PivotCell(PivotCellKind.ValueHeader) { Field = PivotTable.Values, Item = 0, Value = 0 } : new PivotCell(PivotCellKind.Empty);
    }

    private PivotCell ColumnHeader(PivotTable t, int row, int column)
    {
        if (t.ColumnFields.Count == 0) return column == 0 && row == HeaderRows - 1 && t.ValueFields.Count == 1 ? new PivotCell(PivotCellKind.ValueHeader) { Field = PivotTable.Values, Item = 0, Value = 0 } : new PivotCell(PivotCellKind.Empty);
        var first = Lines?.FirstHeaderRow ?? 1;
        if (row < first)
        {
            var names = t.Form == PivotForm.Compact ? 1 : t.ColumnFields.Count;
            return column < names && t.Options.ShowHeaders ? Header(t, t.ColumnFields[column], PivotAxis.Column, t.Form == PivotForm.Compact ? t.ColumnFields : [t.ColumnFields[column]]) : new PivotCell(PivotCellKind.Empty);
        }
        if (column >= Columns.Count) return new PivotCell(PivotCellKind.Empty);
        var line = Columns[column];
        var level = row - first;
        if (line.Kind == PivotLineKind.GrandTotal) return new PivotCell(level == 0 ? PivotCellKind.ColumnItem : PivotCellKind.Empty) { Axis = PivotAxis.Column, Column = line, Value = line.Value };
        var path = line.Path(t.ColumnFields);
        return level >= path.Count || (line.Kind == PivotLineKind.Subtotal ? level != line.Level : level < line.Repeats) ? new PivotCell(PivotCellKind.Empty) { Axis = PivotAxis.Column, Column = line } : Item(t, path[level], PivotAxis.Column, line, level == line.Level) with { Column = line };
    }

    /// <summary>The name over the items of a field, or of all that share its column.</summary>
    private static PivotCell Header(PivotTable t, int field, PivotAxis axis, IEnumerable<int> all)
    {
        var fields = all.Where(f => f != PivotTable.Values).ToArray();
        return new PivotCell(axis == PivotAxis.Row ? PivotCellKind.RowHeader : PivotCellKind.ColumnHeader)
        {
            Field = fields.Length == 0 ? field : fields[0], Axis = axis, HasFilterButton = fields.Length > 0 && Array.Exists(fields, f => t.Fields[f].ShowButton), IsFiltered = Array.Exists(fields, t.IsFiltered), Sorted = fields.Length == 0 ? PivotSortOrder.Manual : t.Fields[fields[0]].Sort,
        };
    }

    private static PivotCell Item(PivotTable t, PivotCoordinate at, PivotAxis axis, PivotLine line, bool own)
    {
        if (at.Field == PivotTable.Values) return new PivotCell(PivotCellKind.ValueHeader) { Field = PivotTable.Values, Item = at.Item, Value = at.Item, Axis = axis };
        if (at.Item < 0) return new PivotCell(PivotCellKind.Empty) { Axis = axis };
        var real = ((IEnumerable<int>)(axis == PivotAxis.Row ? t.RowFields : t.ColumnFields)).Where(f => f != PivotTable.Values).ToArray();
        var f = t.Fields[at.Field];
        // the innermost field has nothing to fold, a subtotal is not where it is done
        bool? open = !t.Options.ShowButtons || real[^1] == at.Field || (own && line.Kind == PivotLineKind.Subtotal) ? null : !(f.IndexOf(at.Item) is >= 0 and var i && f.Items[i].Collapsed);
        return new PivotCell(axis == PivotAxis.Row ? PivotCellKind.RowItem : PivotCellKind.ColumnItem) { Field = at.Field, Item = at.Item, Axis = axis, Expanded = open, Value = line.Value };
    }
}
