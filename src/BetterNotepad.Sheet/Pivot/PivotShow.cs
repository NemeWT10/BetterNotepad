namespace BetterNotepad.Sheet.Pivots;

/// <summary>What a value field shows: the value itself, or its part of a total, its difference to another item, its rank…</summary>
internal static class PivotShow
{
    /// <summary>The value for a row and a column of the report.</summary>
    public static CellValue Value(PivotResult r, int row, int column, int value)
    {
        PivotLine a = r.Lines.Rows[row], b = r.Lines.Columns[column];
        // where two subtotals with different functions cross there is no value
        if (a.Function is { } x && b.Function is { } y && x != y) return default;
        return new Asked(r, value, a.Function ?? b.Function).At(r.RowNodes[row], r.ColumnNodes[column]);
    }

    /// <summary>One value field with the function of the line it is asked for.</summary>
    private readonly struct Asked(PivotResult r, int value, PivotFunction? function)
    {
        private readonly PivotCube _cube = r.Cube;
        private readonly PivotValueField _v = r.Table.ValueFields[value];
        private readonly PivotFunction? _function = function;

        private CellValue V(int row, int column) => _cube.Value(row, column, value, _function);

        /// <summary>No record counts as 0 in comparisons.</summary>
        private CellValue Number(int row, int column) => V(row, column) is { IsEmpty: false } v ? v : CellValue.Of(0.0);

        private static CellValue Divide(CellValue a, CellValue b) => a.IsError ? a : b.IsError ? b : b.Number == 0 ? CellValue.Of(CellError.Div0) : CellValue.Of(a.Number / b.Number);

        public CellValue At(int row, int column)
        {
            switch (_v.ShowAs)
            {
                case PivotShowAs.Normal: return V(row, column);
                case PivotShowAs.PercentOfRow: return Divide(Number(row, column), Number(row, 0));
                case PivotShowAs.PercentOfColumn: return Divide(Number(row, column), Number(0, column));
                case PivotShowAs.PercentOfGrandTotal: return Divide(Number(row, column), Number(0, 0));
                case PivotShowAs.Index:
                    CellValue v = Number(row, column), all = Number(0, 0), byRow = Number(row, 0), byColumn = Number(0, column);
                    if (v.IsError || all.IsError || byRow.IsError || byColumn.IsError) return v.IsError ? v : all.IsError ? all : byRow.IsError ? byRow : byColumn;
                    return Divide(CellValue.Of(v.Number * all.Number), CellValue.Of(byRow.Number * byColumn.Number));
                case PivotShowAs.PercentOfParentRow when _cube.RowFields.Length == 0: case PivotShowAs.PercentOfParentColumn when _cube.ColumnFields.Length == 0: return default; // nothing it could be a part of
                case PivotShowAs.PercentOfParentRow: return Part(row, column, row > 0 ? _cube.Rows.Parent(row) : row, column);
                case PivotShowAs.PercentOfParentColumn: return Part(row, column, row, column > 0 ? _cube.Columns.Parent(column) : column);
            }
            // the others compare the items of one field
            var onRows = Array.IndexOf(_cube.RowFields, _v.BaseField);
            var level = onRows >= 0 ? onRows : Array.IndexOf(_cube.ColumnFields, _v.BaseField);
            // only this one shows an error of its own first
            if (_v.ShowAs == PivotShowAs.PercentRunningTotal && V(row, column) is { IsError: true } own) return own;
            if (level < 0) return CellValue.Of(CellError.NA);
            var tree = onRows >= 0 ? _cube.Rows : _cube.Columns;
            int node = onRows >= 0 ? row : column, other = onRows >= 0 ? column : row;
            if (node < 0) return default;
            if (tree.Level(node) < level) return default;
            var self = this;
            CellValue Real(int n) => onRows >= 0 ? self.V(n, other) : self.V(other, n);
            CellValue On(int n) => Real(n) is { IsEmpty: false } v ? v : CellValue.Of(0.0);
            var top = tree.At(node, level);
            switch (_v.ShowAs)
            {
                case PivotShowAs.PercentOfParent: return Part(On(node), On(top));
                case PivotShowAs.Difference or PivotShowAs.PercentOf or PivotShowAs.PercentDifference:
                {
                    var item = _v.BaseItem;
                    if (item is PivotValueField.Previous or PivotValueField.Next)
                    {
                        var siblings = r.Order(tree, tree.Parent(top));
                        var at = siblings.IndexOf(top) + (item == PivotValueField.Previous ? -1 : 1);
                        item = at < 0 || at >= siblings.Count ? tree.Item(top) : tree.Item(siblings[at]);
                    }
                    if (item == tree.Item(top)) return _v.ShowAs == PivotShowAs.PercentOf && !Real(node).IsEmpty ? CellValue.Of(1.0) : default;
                    var to = tree.Swap(node, level, item);
                    if (to < 0) return CellValue.Of(CellError.NA); // the group does not have that item
                    CellValue mine = Real(node), its = Real(to);
                    if (_v.ShowAs != PivotShowAs.Difference)
                    {
                        if (mine.IsEmpty) return CellValue.Of(CellError.Null);
                        if (its.IsEmpty) return default;
                        if (_v.ShowAs == PivotShowAs.PercentOf) return Divide(mine, its);
                    }
                    (mine, its) = (On(node), On(to));
                    if (mine.IsError || its.IsError) return mine.IsError ? mine : its;
                    var difference = CellValue.Of(mine.Number - its.Number);
                    return _v.ShowAs == PivotShowAs.Difference ? difference : Divide(difference, its);
                }
                case PivotShowAs.RunningTotal or PivotShowAs.PercentRunningTotal:
                {
                    double sum = 0, total = 0;
                    var reached = false;
                    foreach (var s in r.Order(tree, tree.Parent(top)))
                    {
                        var at = tree.Swap(node, level, tree.Item(s));
                        var v = at < 0 ? CellValue.Of(0.0) : On(at);
                        if (v.IsError) return v;
                        total += v.Number;
                        if (!reached) sum += v.Number;
                        reached |= s == top;
                    }
                    // the whole is what the group shows itself: for deviations and averages that is not what its items add up to
                    return _v.ShowAs == PivotShowAs.RunningTotal ? CellValue.Of(sum) : Part(CellValue.Of(sum), node == top ? On(tree.Parent(top)) : CellValue.Of(total));
                }
                default:
                {
                    var mine = Real(node);
                    if (mine.IsError || mine.IsEmpty) return mine;
                    var better = new HashSet<double>();
                    foreach (var s in r.Order(tree, tree.Parent(top)))
                        if (tree.Swap(node, level, tree.Item(s)) is >= 0 and var at && Real(at) is { IsError: false, IsEmpty: false } v && (_v.ShowAs == PivotShowAs.RankAscending ? v.Number < mine.Number : v.Number > mine.Number)) better.Add(v.Number);
                    return CellValue.Of(better.Count + 1.0);
                }
            }
        }

        private CellValue Part(int row, int column, int ofRow, int ofColumn) => Part(Number(row, column), Number(ofRow, ofColumn));

        /// <summary>A part of nothing is shown as nothing.</summary>
        private static CellValue Part(CellValue a, CellValue of) => of is { Kind: ValueKind.Number, Number: 0 } ? default : Divide(a, of);
    }
}
