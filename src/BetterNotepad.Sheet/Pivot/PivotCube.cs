using System.Runtime.InteropServices;

namespace BetterNotepad.Sheet.Pivots;

/// <summary>
/// The values of a pivot table for every item on its rows with every item on its columns, totals included. Made from the records of the
/// cache; which of the items stand where and how the result looks is not known here.
/// </summary>
internal sealed class PivotCube
{
    private readonly PivotTable _t;
    private readonly PivotRecords _records;
    /// <summary>The columns values are taken from: one for each different source of the value fields and calculated fields.</summary>
    private readonly List<int> _sources = [];
    private readonly Dictionary<long, int> _cells = [];
    private PivotStats[] _stats = [];
    private int _used;
    /// <summary>For every record its innermost node on both axes, -1 = filtered away.</summary>
    private int[] _row = [], _column = [];

    /// <summary>The fields of the axes without the values.</summary>
    public int[] RowFields { get; }
    public int[] ColumnFields { get; }
    public PivotTree Rows { get; }
    public PivotTree Columns { get; }

    public PivotCube(PivotTable t)
    {
        _t = t;
        _records = t.Cache.Records ?? throw new PivotException(PivotRefusal.NoRecords, name: t.Name);
        RowFields = [.. ((IEnumerable<int>)t.RowFields).Where(f => f != PivotTable.Values)];
        ColumnFields = [.. ((IEnumerable<int>)t.ColumnFields).Where(f => f != PivotTable.Values)];
        Rows = new PivotTree(RowFields.Length);
        Columns = new PivotTree(ColumnFields.Length);
        foreach (var v in t.ValueFields)
            if (t.Cache.Fields[v.Field].IsCalculated) PivotFormulas.Sources(t.Cache, v.Field, Source);
            else Source(v.Field);
    }

    private int Source(int field)
    {
        if (_sources.IndexOf(field) is >= 0 and var i) return i;
        _sources.Add(field);
        return _sources.Count - 1;
    }

    // ───────────── reading the records ─────────────

    /// <summary>Goes through the records. <paramref name="shown"/> gives for a field which of its items are let through (null = all).</summary>
    public void Read(Func<int, bool[]?> shown)
    {
        var n = _records.Count;
        var pass = new bool[n];
        Array.Fill(pass, true);
        for (var f = 0; f < _t.Fields.Count; f++)
        {
            if (shown(f) is not { } visible) continue;
            var items = _t.Cache.ItemsOfRecords(f);
            for (var i = 0; i < n; i++) pass[i] &= (uint)items[i] < (uint)visible.Length && visible[items[i]];
        }
        _row = Nodes(RowFields, Rows, pass);
        _column = Nodes(ColumnFields, Columns, pass);
        Collect();
    }

    private int[] Nodes(int[] fields, PivotTree tree, bool[] pass)
    {
        var nodes = new int[pass.Length];
        for (var i = 0; i < nodes.Length; i++) nodes[i] = pass[i] ? 0 : -1;
        foreach (var f in fields)
        {
            var items = _t.Cache.ItemsOfRecords(f);
            // rows of a source often come in groups: the last answer is asked first
            int parent = -2, item = -1, node = -1;
            for (var i = 0; i < nodes.Length; i++)
            {
                if (nodes[i] < 0) continue;
                if (nodes[i] != parent || items[i] != item)
                {
                    (parent, item) = (nodes[i], items[i]);
                    node = tree.Add(parent, item);
                }
                nodes[i] = node;
            }
        }
        return nodes;
    }

    private static long Key(int row, int column) => (long)row << 32 | (uint)column;

    /// <summary>The place of a cell in the list of numbers; made when it is new.</summary>
    private int Cell(int row, int column)
    {
        ref var place = ref CollectionsMarshal.GetValueRefOrAddDefault(_cells, Key(row, column), out var known);
        if (known) return place;
        place = _used++;
        var need = _used * Width;
        if (need > _stats.Length) Array.Resize(ref _stats, Math.Max(need, _stats.Length * 2));
        return place;
    }

    private int Width => Math.Max(1, _sources.Count);

    private void Collect()
    {
        _cells.Clear();
        _used = 0;
        _stats = new PivotStats[64 * Width];
        var cells = new int[_row.Length];
        int row = -1, column = -1, cell = -1;
        for (var i = 0; i < cells.Length; i++)
        {
            if (_row[i] < 0 || _column[i] < 0)
            {
                cells[i] = -1;
                continue;
            }
            if (_row[i] != row || _column[i] != column) cell = Cell(row = _row[i], column = _column[i]);
            cells[i] = cell;
        }
        for (var s = 0; s < _sources.Count; s++) Add(cells, s);
        var leaves = _cells.ToArray();
        foreach (var (key, from) in leaves)
        {
            int r = (int)(key >> 32), c = (int)(uint)key;
            for (var a = r; a >= 0; a = Rows.Parent(a))
                for (var b = c; b >= 0; b = Columns.Parent(b))
                {
                    if (a == r && b == c) continue;
                    var to = Cell(a, b);
                    for (var s = 0; s < Width; s++) _stats[to * Width + s].Add(_stats[from * Width + s]);
                }
        }
        Leaves = leaves.Length;
    }

    /// <summary>There is nothing to show.</summary>
    public bool IsBlank => _sources.Count == 0 && RowFields.Length == 0 && ColumnFields.Length == 0;

    /// <summary>How many different cells hold records.</summary>
    public int Leaves { get; private set; }

    private void Add(int[] cells, int source)
    {
        var f = _t.Cache.Fields[_sources[source]];
        var width = Width;
        // a group has no values of its own: its names are counted
        if (f.Column < 0)
        {
            var items = _t.Cache.Items(_sources[source]);
            var of = _t.Cache.ItemsOfRecords(_sources[source]);
            for (var i = 0; i < cells.Length; i++)
                if (cells[i] >= 0 && (uint)of[i] < (uint)items.Count && items[of[i]].Kind != PivotValueKind.Blank) _stats[cells[i] * width + source].AddOther();
            return;
        }
        var column = _records.Columns[f.Column];
        if (column.Numbers is { } numbers)
        {
            for (var i = 0; i < cells.Length; i++)
                if (cells[i] >= 0 && !double.IsNaN(numbers[i])) _stats[cells[i] * width + source].Add(numbers[i]);
            return;
        }
        var list = column.Items;
        var index = column.Index!;
        for (var i = 0; i < cells.Length; i++)
        {
            if (cells[i] < 0) continue;
            var v = list[index[i]];
            ref var to = ref _stats[cells[i] * width + source];
            switch (v.Kind)
            {
                case PivotValueKind.Blank: break;
                case PivotValueKind.Number or PivotValueKind.Date: to.Add(v.Number); break;
                case PivotValueKind.Error: to.Add(v.Error); break;
                default: to.AddOther(); break;
            }
        }
    }

    // ───────────── filters by value ─────────────

    /// <summary>Takes items away (with everything inside them) and computes all totals again.</summary>
    public void Remove(PivotTree tree, HashSet<int> nodes)
    {
        if (nodes.Count == 0) return;
        if (Fixed is { } made)
        {
            made.Remove(tree == Rows, nodes);
            tree.Remove(n => !made.Has(tree == Rows, n));
            return;
        }
        var of = tree == Rows ? _row : _column;
        for (var i = 0; i < of.Length; i++)
            for (var n = of[i]; n > 0; n = tree.Parent(n))
                if (nodes.Contains(n))
                {
                    of[i] = -1;
                    break;
                }
        Collect();
        // groups with nothing left inside go as well; the items of the other axis all stay, as in Excel
        var left = new HashSet<int>();
        foreach (var start in of)
            for (var n = start; n > 0 && left.Add(n); n = tree.Parent(n)) { }
        tree.Remove(n => !left.Contains(n));
    }

    // ───────────── asking ─────────────

    /// <summary>With calculated items all values are computed from those of the innermost cells; then this holds them.</summary>
    public PivotCalculated? Fixed { get; set; }

    /// <summary>The innermost cells with records.</summary>
    public IEnumerable<(int Row, int Column)> LeafCells => _cells.Keys.Select(k => ((int)(k >> 32), (int)(uint)k)).Where(c => Rows.Level(c.Item1) == Rows.Fields - 1 && Columns.Level(c.Item2) == Columns.Fields - 1);

    public bool Has(int row, int column) =>
        row < -1 || column < -1 ? NodesOf(Rows, row).Any(r => NodesOf(Columns, column).Any(c => Has(r, c))) : row >= 0 && column >= 0 && _cells.ContainsKey(Key(row, column));

    /// <summary>The numbers of a source column at a place.</summary>
    public PivotStats Stats(int row, int column, int field)
    {
        if (row < -1 || column < -1)
        {
            var sum = new PivotStats();
            foreach (var r in NodesOf(Rows, row))
                foreach (var c in NodesOf(Columns, column)) sum.Add(Stats(r, c, field));
            return sum;
        }
        return row >= 0 && column >= 0 && _cells.TryGetValue(Key(row, column), out var at) && _sources.IndexOf(field) is >= 0 and var s ? _stats[at * Width + s] : default;
    }

    /// <summary>Stands for all innermost nodes with an item, whatever is around them.</summary>
    public static int AllWith(int item) => -2 - item;

    private static IEnumerable<int> NodesOf(PivotTree tree, int node) => node >= -1 ? [node] : Enumerable.Range(1, tree.Count - 1).Where(n => tree.Level(n) == tree.Fields - 1 && tree.Item(n) == -2 - node);

    /// <summary>A value field at a place, without what it is shown as; empty when no record is there.</summary>
    public CellValue Value(int row, int column, int value, PivotFunction? function = null)
    {
        if (Fixed is { } made) return row < -1 || column < -1 ? default : made.Value(row, column, value);
        var v = _t.ValueFields[value];
        if (row == -1 || column == -1) return default;
        // a calculated field has a result also where no record is
        if (_t.Cache.Fields[v.Field].IsCalculated) return PivotFormulas.Field(_t.Cache, v.Field, f => Stats(row, column, f));
        return Has(row, column) && Stats(row, column, v.Field) is { IsEmpty: false } stats ? stats.Result(function ?? v.Function) : default;
    }

    /// <summary>The records behind a cell.</summary>
    public IEnumerable<int> RecordsOf(int row, int column)
    {
        if (row == -1 || column == -1) yield break;
        for (var i = 0; i < _row.Length; i++)
            if (_row[i] >= 0 && _column[i] >= 0 && Under(Rows, row, _row[i]) && Under(Columns, column, _column[i])) yield return i;

        static bool Under(PivotTree tree, int node, int leaf) => node == 0 || (node > 0 ? tree.At(leaf, tree.Level(node)) == node : tree.Item(leaf) == -2 - node);
    }
}
