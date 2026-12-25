namespace BetterNotepad.Sheet.Pivots;

/// <summary>
/// Values of a report with calculated items. Each formula is computed for every combination of the items of the other fields, one after the
/// other as they are listed: where two cross, the later one counts. Totals add up (or compare) what the innermost cells show.
/// </summary>
internal sealed class PivotCalculated
{
    private const int MaxCells = 2_000_000;

    private readonly PivotTable _t;
    private readonly PivotCube _cube;
    private readonly Dictionary<(int Row, int Column), CellValue[]> _leaves = [];
    private Dictionary<(int Row, int Column), CellValue[]> _all = [];

    /// <summary>What is kept for every cell: the value fields, and the sums calculated fields are made of.</summary>
    private readonly List<(int Field, PivotFunction Function)> _kept = [];
    /// <summary>For every value field its place in <see cref="_kept"/>, -1 = a calculated field.</summary>
    private readonly int[] _places;

    private PivotCalculated(PivotTable t, PivotCube cube)
    {
        (_t, _cube) = (t, cube);
        _places = new int[t.ValueFields.Count];
        for (var v = 0; v < _places.Length; v++)
        {
            var f = t.ValueFields[v];
            if (t.Cache.Fields[f.Field].IsCalculated)
            {
                _places[v] = -1;
                PivotFormulas.Sources(t.Cache, f.Field, s => Keep(s, PivotFunction.Sum));
            }
            else _places[v] = Keep(f.Field, f.Function);
        }
    }

    private int Keep(int field, PivotFunction function)
    {
        if (_kept.IndexOf((field, function)) is >= 0 and var known) return known;
        _kept.Add((field, function));
        return _kept.Count - 1;
    }

    /// <summary>A field on an axis has calculated items.</summary>
    public static bool IsOn(PivotTable t, int field) => t.Fields[field].Axis is PivotAxis.Row or PivotAxis.Column && t.Cache.CalculatedItems.IndexOf(c => c.Field == field) >= 0;

    /// <summary>Computes the calculated items of the fields on the axes, if there are any.</summary>
    public static void Add(PivotTable t, PivotCube cube)
    {
        var items = ((IEnumerable<PivotCalculatedItem>)t.Cache.CalculatedItems).Where(c => IsOn(t, c.Field)).ToArray();
        if (items.Length == 0) return; // also without values: they are listed all the same
        var c = new PivotCalculated(t, cube);
        c.Compute(items);
        cube.Fixed = c;
        c.Hide();
    }

    private void Compute(PivotCalculatedItem[] items)
    {
        foreach (var (row, column) in _cube.LeafCells.ToArray()) _leaves[(row, column)] = [.. _kept.Select(k => _cube.Stats(row, column, k.Field) is { IsEmpty: false } s ? s.Result(k.Function) : default)];
        int[] fields = [.. _cube.RowFields, .. _cube.ColumnFields];
        var rows = _cube.RowFields.Length;
        // the items every field has somewhere in the report
        var present = fields.Select((_, k) => Present(k < rows ? _cube.Rows : _cube.Columns, k < rows ? k : k - rows)).ToArray();
        foreach (var c in items)
        {
            var at = Array.IndexOf(fields, c.Field);
            var count = 1L;
            for (var k = 0; k < fields.Length; k++)
                if (k != at) count *= Math.Max(1, present[k].Count);
            if (count > MaxCells) throw new PivotException(PivotRefusal.TooManyItems, name: _t.NameOf(c.Field));
            var path = new int[fields.Length];
            var shown = ((IEnumerable<PivotItem>)_t.Fields[c.Field].Items).Where(i => !i.Hidden && !i.Missing).Select(i => i.Item).ToArray();
            Each(0);
            present[at].Add(c.Item);

            void Each(int k)
            {
                if (k < fields.Length)
                {
                    if (k == at)
                    {
                        Each(k + 1);
                        return;
                    }
                    foreach (var i in present[k])
                    {
                        path[k] = i;
                        Each(k + 1);
                    }
                    return;
                }
                var values = new CellValue[_kept.Count];
                for (var v = 0; v < values.Length; v++)
                    values[v] = PivotFormulas.Evaluate(_t.Cache, c.Formula, c.Field, n =>
                    {
                        // Region[1]: by its place in the report
                        var item = n.Item <= -3 ? n.Item is var p && -2 - p - 1 < shown.Length ? shown[-2 - p - 1] : -1 : n.Item;
                        if (item < 0) return CellValue.Of(CellError.Ref);
                        path[at] = item;
                        return _leaves.TryGetValue((Node(_cube.Rows, path.AsSpan(0, rows), false), Node(_cube.Columns, path.AsSpan(rows), false)), out var known) && known[v] is { IsEmpty: false } found ? found : CellValue.Of(0.0);
                    });
                path[at] = c.Item;
                _leaves[(Node(_cube.Rows, path.AsSpan(0, rows), true), Node(_cube.Columns, path.AsSpan(rows), true))] = values;
            }
        }
        Sum();
    }

    private static List<int> Present(PivotTree tree, int level) => [.. Enumerable.Range(1, tree.Count - 1).Where(n => tree.Level(n) == level).Select(tree.Item).Distinct()];

    private static int Node(PivotTree tree, ReadOnlySpan<int> path, bool make)
    {
        var n = 0;
        foreach (var i in path)
        {
            n = make ? tree.Add(n, i) : tree.Find(n, i);
            if (n < 0) return -1;
        }
        return n;
    }

    private void Sum()
    {
        _all = [];
        foreach (var ((row, column), values) in _leaves)
            for (var a = row; a >= 0; a = _cube.Rows.Parent(a))
                for (var b = column; b >= 0; b = _cube.Columns.Parent(b))
                {
                    if (!_all.TryGetValue((a, b), out var to))
                    {
                        _all[(a, b)] = [.. values];
                        continue;
                    }
                    for (var v = 0; v < values.Length; v++) to[v] = Together(to[v], values[v], _kept[v].Function);
                }
    }

    private static CellValue Together(CellValue a, CellValue b, PivotFunction f)
    {
        if (a.IsEmpty || b.IsError) return a.IsError ? a : b;
        if (b.IsEmpty || a.IsError) return a;
        return CellValue.Of(f switch { PivotFunction.Max => Math.Max(a.Number, b.Number), PivotFunction.Min => Math.Min(a.Number, b.Number), PivotFunction.Product => a.Number * b.Number, _ => a.Number + b.Number });
    }

    public CellValue Value(int row, int column, int value)
    {
        var known = _all.GetValueOrDefault((row, column));
        if (_places[value] is >= 0 and var at) return known is null ? default : known[at];
        // a calculated field is made of the sums here, also where nothing is
        return PivotFormulas.Field(_t.Cache, _t.ValueFields[value].Field, f =>
        {
            var s = new PivotStats();
            if (known?[Keep(f, PivotFunction.Sum)] is not { IsEmpty: false } v) return s;
            if (v.IsError) s.Add(v.Error);
            else s.Add(v.Number);
            return s;
        });
    }

    public bool Has(bool rows, int node) => _nodes[rows ? 0 : 1].Contains(node);

    private readonly HashSet<int>[] _nodes = [[], []];

    /// <summary>Items without a check mark go now, after the formulas have used them.</summary>
    private void Hide()
    {
        foreach (var isRow in (bool[])[true, false])
        {
            var tree = isRow ? _cube.Rows : _cube.Columns;
            var fields = isRow ? _cube.RowFields : _cube.ColumnFields;
            var gone = new HashSet<int>();
            for (var n = 1; n < tree.Count; n++)
                if (_t.Fields[fields[tree.Level(n)]] is { HasHidden: true } f && f.IndexOf(tree.Item(n)) is >= 0 and var i && f.Items[i].Hidden) gone.Add(n);
            _cube.Remove(tree, gone);
        }
        if (_nodes[0].Count == 0) Count();
    }

    private void Count()
    {
        _nodes[0].Clear();
        _nodes[1].Clear();
        foreach (var (row, column) in _all.Keys)
        {
            _nodes[0].Add(row);
            _nodes[1].Add(column);
        }
    }

    public void Remove(bool rows, HashSet<int> nodes)
    {
        var tree = rows ? _cube.Rows : _cube.Columns;
        foreach (var key in _leaves.Keys.ToArray())
            for (var n = rows ? key.Row : key.Column; n > 0; n = tree.Parent(n))
                if (nodes.Contains(n))
                {
                    _leaves.Remove(key);
                    break;
                }
        Sum();
        Count();
    }
}
