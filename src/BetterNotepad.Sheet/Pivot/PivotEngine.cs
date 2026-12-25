namespace BetterNotepad.Sheet.Pivots;

/// <summary>A computed report: the table with its items as they are now, its rows and columns, and the values for them.</summary>
internal sealed class PivotResult
{
    public required PivotTable Table { get; init; }
    public required PivotLines Lines { get; init; }
    public required PivotCube Cube { get; init; }
    /// <summary>The place in the trees of the cube each row and column stands for.</summary>
    public required int[] RowNodes { get; init; }
    public required int[] ColumnNodes { get; init; }
    /// <summary>The nodes inside a node as they are shown.</summary>
    public required Func<PivotTree, int, List<int>> Order { get; init; }
}

/// <summary>Computes a report: which items are shown in which order, the lines they make in the chosen form, the filters by value.</summary>
internal static class PivotEngine
{
    public static PivotResult Compute(PivotTable t, DateTime? today = null)
    {
        t = WithItems(t);
        var cube = new PivotCube(t);
        cube.Read(f => PivotFilters.Shown(t, f, today ?? DateTime.Today));
        PivotCalculated.Add(t, cube);
        PivotFilters.ByValue(t, cube);
        var rows = new Axis(t, cube, true);
        var columns = new Axis(t, cube, false);
        rows.Build(columns);
        columns.Build(rows);
        return new PivotResult { Table = t, Lines = Header(t, rows, columns), Cube = cube, RowNodes = [.. rows.Nodes], ColumnNodes = [.. columns.Nodes], Order = (tree, node) => (tree == cube.Rows ? rows : columns).Order(node) };
    }

    /// <summary>Items that are new in the data come into the lists; sorted fields are sorted by their names.</summary>
    public static PivotTable WithItems(PivotTable t)
    {
        for (var i = 0; i < t.Fields.Count; i++)
        {
            var f = t.Fields[i];
            if (f.Axis == PivotAxis.None && f.Items.Count == 0 && !t.KeepsItems(i) && t.Filters.IndexOf(x => x.Field == i) < 0 && t.Cache.CalculatedItems.IndexOf(c => c.Field == i) < 0) continue;
            var next = PivotItems.Refreshed(t, i);
            if (next != f.Items) t = t.With(i, x => x with { Items = next });
        }
        return t;
    }

    // ───────────── header ─────────────

    private static PivotLines Header(PivotTable t, Axis rows, Axis columns)
    {
        var onlyValues = t.ColumnFields.Count == 1 && t.ColumnFields[0] == PivotTable.Values;
        var empty = t.RowFields.Count + t.ColumnFields.Count + t.ValueFields.Count == 0 && t.PageFields.Count > 0;
        var first = empty ? 0 : t.ColumnFields.Count == 0 ? 1 : onlyValues && !t.Options.ShowValuesRow ? 0 : t.Options.ShowHeaders ? 1 : 0;
        var labels = LabelColumns(t);
        var perColumn = t.Options.PageWrap > 0 ? t.Options.PageWrap : t.PageFields.Count;
        int pageRows, pageColumns;
        if (t.PageFields.Count == 0) (pageRows, pageColumns) = (0, 0);
        else if (t.Options.PageOverThenDown) (pageColumns, pageRows) = (Math.Min(perColumn, t.PageFields.Count), (t.PageFields.Count + perColumn - 1) / perColumn);
        else (pageRows, pageColumns) = (Math.Min(perColumn, t.PageFields.Count), (t.PageFields.Count + perColumn - 1) / perColumn);
        return new PivotLines
        {
            Rows = rows.Lines, Columns = columns.Lines, FirstHeaderRow = first, HeaderRows = empty ? 0 : t.ColumnFields.Count == 0 ? 1 : first + t.ColumnFields.Count, LabelColumns = labels, PageRows = pageRows, PageColumns = pageColumns,
        };
    }

    /// <summary>The column of the labels a row field stands in, and how far in.</summary>
    public static (int Column, int Indent) LabelPlace(PivotTable t, int position)
    {
        int column = 0, indent = 0;
        for (var k = 0; k < position; k++)
            if (Shares(t, k)) indent++;
            else (column, indent) = (column + 1, 0);
        return (column, indent * t.Options.Indent);
    }

    /// <summary>The next field stands in the same column.</summary>
    private static bool Shares(PivotTable t, int position) => t.RowFields[position] is var f && f == PivotTable.Values ? t.CompactValues && t.OutlineValues : t.Fields[f] is { Compact: true, Outline: true };

    public static int LabelColumns(PivotTable t) => t.RowFields.Count > 0 ? LabelPlace(t, t.RowFields.Count - 1).Column + 1 : t.ColumnFields.IndexOf(f => f != PivotTable.Values) >= 0 && t.ValueFields.Count == 1 ? 1 : 0;

    // ───────────── lines ─────────────

    /// <summary>Goes through the items of one axis and writes down its lines.</summary>
    internal sealed class Axis(PivotTable t, PivotCube cube, bool isRow)
    {
        private readonly Seq<int> _fields = isRow ? t.RowFields : t.ColumnFields;
        private readonly PivotTree _tree = isRow ? cube.Rows : cube.Columns;
        private readonly List<PivotCoordinate> _path = [];
        private List<PivotCoordinate> _last = [];
        private readonly int _valuesAt = (isRow ? t.RowFields : t.ColumnFields).IndexOf(f => f == PivotTable.Values);
        private readonly int _real = isRow ? cube.RowFields.Length : cube.ColumnFields.Length;

        public List<PivotLine> Lines { get; } = [];
        public List<int> Nodes { get; } = [];

        private int Values => t.ValueFields.Count;

        public void Build(Axis other)
        {
            _ = other;
            if (_fields.Count == 0)
            {
                if (cube.IsBlank && t.RowFields.Count + t.ColumnFields.Count + Values == 0) return;
                Add(PivotLineKind.Item, 0, Values == 0 ? -1 : 0, 0, null);
                return;
            }
            Walk(0, 0, _valuesAt < 0 && Values > 0 ? 0 : -1);
            InnermostSubtotals();
            var total = isRow ? t.Options.ColumnGrandTotals : t.Options.RowGrandTotals;
            if (!total || _real == 0) return;
            _path.Clear();
            for (var v = 0; v < (_valuesAt >= 0 ? Values : 1); v++) Add(PivotLineKind.GrandTotal, 0, Values == 0 ? -1 : v, 0, null);
        }

        private readonly Dictionary<int, List<int>> _order = [];

        /// <summary>The nodes inside a node in the order they are shown.</summary>
        public List<int> Order(int node)
        {
            if (_order.TryGetValue(node, out var known)) return known;
            var level = _tree.Level(node) + 1;
            return _order[node] = PivotItems.Children(t, cube, _tree, node, (isRow ? cube.RowFields : cube.ColumnFields)[level], isRow);
        }

        private int FieldLevel(int position) => _valuesAt >= 0 && position > _valuesAt ? position - 1 : position;

        private void Walk(int k, int node, int value)
        {
            var last = k == _fields.Count - 1;
            if (k == _valuesAt)
            {
                for (var v = 0; v < Values; v++)
                {
                    _path.Add(new PivotCoordinate(PivotTable.Values, v));
                    if (last) Add(PivotLineKind.Item, node, v, k, null);
                    else
                    {
                        if (isRow && t.OutlineValues) Add(PivotLineKind.Heading, node, v, k, null);
                        Walk(k + 1, node, v);
                    }
                    _path.RemoveAt(k);
                }
                return;
            }
            var index = _fields[k];
            var f = t.Fields[index];
            foreach (var child in Order(node))
            {
                var item = _tree.Item(child);
                _path.Add(new PivotCoordinate(index, item));
                // only the values are left inside: nothing to fold and nothing to sum up
                var innermost = FieldLevel(k) == _real - 1;
                var folded = !innermost && f.Items[f.IndexOf(item)].Collapsed;
                if (last) Add(PivotLineKind.Item, child, value, k, null);
                else if (folded && _valuesAt < k) Add(PivotLineKind.Item, child, value, k, null);
                else
                {
                    var outline = isRow && f.Outline;
                    if (outline) Add(PivotLineKind.Heading, child, value, k, _valuesAt <= k && f.SubtotalOnTop ? PivotSubtotalsOf.Single(f.Subtotals)?.Function : null);
                    if (folded)
                    {
                        // the values come right after the folded item, the fields between are left out
                        for (var j = k + 1; j < _valuesAt; j++) _path.Add(new PivotCoordinate(_fields[j], -1));
                        for (var v = 0; v < Values; v++)
                        {
                            _path.Add(new PivotCoordinate(PivotTable.Values, v));
                            Add(PivotLineKind.Item, child, v, _valuesAt, null);
                            _path.RemoveAt(_valuesAt);
                        }
                        _path.RemoveRange(k + 1, _path.Count - k - 1);
                    }
                    else
                    {
                        Walk(k + 1, child, value);
                        if (!innermost) Subtotals(f, child, value, k, outline);
                    }
                }
                // also a folded one keeps its distance
                if (!last && isRow && f.BlankLine && Lines[^1].Kind != PivotLineKind.Blank && !innermost) Add(PivotLineKind.Blank, child, value, k, null);
                _path.RemoveAt(k);
            }
        }

        /// <summary>Subtotals chosen for the innermost field have no group to stand in: they follow all others, one for each item over the whole report.</summary>
        private void InnermostSubtotals()
        {
            if (_real < 2) return; // for the only field they would say the same again
            var position = _fields.Count - 1;
            while (_fields[position] == PivotTable.Values) position--;
            var f = t.Fields[_fields[position]];
            if (f.Subtotals is PivotSubtotals.None or PivotSubtotals.Automatic) return;
            var present = new HashSet<int>();
            for (var n = 1; n < _tree.Count; n++)
                if (_tree.Level(n) == _real - 1) present.Add(_tree.Item(n));
            _path.Clear();
            for (var k = 0; k <= position; k++) _path.Add(new PivotCoordinate(_fields[k], _fields[k] == PivotTable.Values ? 0 : -1));
            foreach (var i in f.Items)
            {
                if (!present.Contains(i.Item)) continue;
                _path[position] = new PivotCoordinate(_fields[position], i.Item);
                Subtotals(f, PivotCube.AllWith(i.Item), _valuesAt >= 0 ? -1 : 0, position, false);
            }
        }

        private void Subtotals(PivotField f, int node, int value, int k, bool outline)
        {
            if (f.Subtotals == PivotSubtotals.None) return;
            var each = _valuesAt > k;
            // a single one can stand beside the heading
            if (outline && f.SubtotalOnTop && !each && PivotSubtotalsOf.Single(f.Subtotals) is not null) return;
            if (f.Subtotals == PivotSubtotals.Automatic)
            {
                for (var v = 0; v < (each ? Values : 1); v++) Add(PivotLineKind.Subtotal, node, each ? v : value, k, null);
                return;
            }
            foreach (var (_, _, subtotal, function) in PivotReader.Subtotals)
                if (f.Subtotals.HasFlag(subtotal))
                    for (var v = 0; v < (each ? Values : 1); v++) Add(PivotLineKind.Subtotal, node, each ? v : value, k, function);
        }

        private void Add(PivotLineKind kind, int node, int value, int level, PivotFunction? function)
        {
            var repeats = 0;
            if (kind != PivotLineKind.GrandTotal)
            {
                while (repeats < Math.Min(_path.Count - 1, _last.Count) && _path[repeats] == _last[repeats]) repeats++;
                if (repeats > 0 && repeats == _last.Count)
                    while (_path[repeats] is { Field: >= 0, Item: < 0 }) repeats++;
            }
            _last = [.. _path];
            Lines.Add(new PivotLine(kind) { Items = Seq<PivotCoordinate>.Of(_path.Where(p => p.Field != PivotTable.Values)), Value = Math.Max(value, Values > 0 ? 0 : -1), Function = function, Level = level, Repeats = repeats });
            Nodes.Add(node);
        }
    }
}

/// <summary>A choice of subtotals as functions.</summary>
internal static class PivotSubtotalsOf
{
    /// <summary>The only subtotal of a field (its function null = that of the value); null when there is none or several.</summary>
    public static (PivotFunction? Function, bool _)? Single(PivotSubtotals s)
    {
        if (s == PivotSubtotals.Automatic) return (null, true);
        var i = Array.FindIndex(PivotReader.Subtotals, x => x.Subtotal == s);
        return i < 0 ? null : (PivotReader.Subtotals[i].Function, true);
    }
}
