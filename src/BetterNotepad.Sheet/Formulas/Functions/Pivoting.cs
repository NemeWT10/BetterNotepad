namespace BetterNotepad.Sheet.Formulas;

internal static partial class FunctionLibrary
{
    /// <summary>Rows that share the same field values, in the order they are shown.</summary>
    private sealed class PivotGroup(CellValue[] key)
    {
        public readonly CellValue[] Key = key;
        public readonly List<int> Rows = [];
    }

    /// <summary>What GROUPBY and PIVOTBY do alike: headers, filter, groups along one axis, aggregation.</summary>
    private sealed class PivotData
    {
        public readonly Evaluator Ev;
        public CellValue[,] Values;
        public readonly List<int> Rows = [];
        public readonly bool HasHeaders, ShowHeaders;
        private readonly Lambda[] _functions;
        /// <summary>Headings of several functions.</summary>
        public readonly string[]? Names;
        /// <summary>The functions stand below each other: a line for each.</summary>
        public readonly bool Down;

        public PivotData(Evaluator ev, CellValue[,] rowFields, CellValue[,] values, in Operand function, int headers, CellValue[,]? filter)
        {
            Ev = ev;
            Values = values;
            var n = values.GetLength(0);
            Args.Require(rowFields.GetLength(0) == n, CellError.Value);
            Args.Require(headers is >= -1 and <= 3, CellError.Value);
            // Without a setting: headers are there when the first value is text and the second a number.
            HasHeaders = headers < 0 ? n > 1 && values[0, 0].Kind == ValueKind.Text && values[1, 0].Kind == ValueKind.Number : headers is 1 or 3;
            _functions = function.Functions?.Items ?? [ev.Function(function)];
            if (_functions.Length > 1)
            {
                var columns = values.GetLength(1);
                Args.Require(columns == 1 || columns == _functions.Length, CellError.Value);
                Down = function.Functions!.Down;
                var own = _functions.Count(f => f.BuiltIn is null);
                var i = 0;
                Names = function.Functions.Names ?? [.. _functions.Select(f => f.BuiltIn is { } known ? ev.Options.Polish ? known.PolishName : known.Name : (ev.Options.Polish ? "NIESTANDARDOWE" : "CUSTOM") + (own > 1 ? $"{++i}" : ""))];
            }
            ShowHeaders = headers < 0 ? HasHeaders && Names is not null : headers is 2 or 3;
            for (var i = HasHeaders ? 1 : 0; i < n; i++) Rows.Add(i);
            if (filter is null) return;
            Args.Require(filter.GetLength(1) == 1 && filter.GetLength(0) is var f && (f == n || f == Rows.Count), CellError.Value);
            var shift = n - filter.GetLength(0);
            Rows.RemoveAll(i => !ev.Boolean(filter[i - shift, 0]));
        }

        /// <summary>How many values each group has side by side.</summary>
        public int ValueColumns => Down ? 1 : Math.Max(Values.GetLength(1), _functions.Length);

        /// <summary>How many lines each group takes.</summary>
        public int Lines => Down ? _functions.Length : 1;

        public CellValue Header(int column) => Values[0, Values.GetLength(1) == 1 ? 0 : column];

        public List<PivotGroup> Groups(CellValue[,] fields, IEnumerable<int> rows)
        {
            var found = new Dictionary<string, PivotGroup>(StringComparer.OrdinalIgnoreCase);
            var width = fields.GetLength(1);
            foreach (var r in rows)
            {
                var key = new CellValue[width];
                var text = new System.Text.StringBuilder();
                for (var c = 0; c < width; c++)
                {
                    key[c] = fields[r, c];
                    text.Append((int)key[c].Kind).Append(key[c].ToString()).Append('\u0001');
                }
                if (!found.TryGetValue(text.ToString(), out var g)) found[text.ToString()] = g = new PivotGroup(key);
                g.Rows.Add(r);
            }
            return [.. found.Values];
        }

        public CellValue Total(List<int> rows, int column, IReadOnlyList<int> all, int line = 0)
        {
            if (rows.Count == 0) return CellValue.Of("");
            var place = Down ? line : column;
            var f = _functions[_functions.Length == 1 ? 0 : place];
            column = Values.GetLength(1) == 1 ? 0 : place;
            var set = Column(rows, column);
            // PERCENTOF and two-parameter functions also get everything the group is a part of.
            return f.BuiltIn?.Name == "PERCENTOF" || f.BuiltIn is null && f.Parameters.Length > 1 ? Item(Ev, Ev.Invoke(f, [set, Column(all, column)])) : Item(Ev, Ev.Invoke(f, [set]));
        }

        private CellValue[,] Column(IReadOnlyList<int> rows, int column)
        {
            var v = new CellValue[rows.Count, 1];
            for (var i = 0; i < rows.Count; i++) v[i, 0] = Values[rows[i], column];
            return v;
        }

        /// <summary>Sorted by the fields, or by a field or value column given as its number (negative = descending).</summary>
        public void Sort(List<PivotGroup> groups, int[] order, Func<PivotGroup, int, CellValue> value)
        {
            if (order.Length == 0) order = [];
            var fields = groups.Count == 0 ? 0 : groups[0].Key.Length;
            var keys = order.Where(o => o != 0).ToArray();
            Args.Require(keys.All(k => Math.Abs(k) <= fields + ValueColumns), CellError.Value);
            var sorted = groups.Order(Comparer<PivotGroup>.Create((a, b) =>
            {
                foreach (var k in keys)
                {
                    var i = Math.Abs(k) - 1;
                    var c = i < fields ? SortOrder(a.Key[i], b.Key[i], Math.Sign(k)) : SortOrder(value(a, i - fields), value(b, i - fields), Math.Sign(k));
                    if (c != 0) return c;
                }
                for (var i = 0; i < fields; i++)
                    if (SortOrder(a.Key[i], b.Key[i], 1) is var c && c != 0) return c;
                return 0;
            })).ToList();
            groups.Clear();
            groups.AddRange(sorted);
        }
    }

    private static int[] Orders(Evaluator ev, Operand[] a, int i) => a.Has(i) ? [.. ev.Table(a[i]).Cast<CellValue>().Select(v => (int)ev.Number(v))] : [];

    private static Operand GroupBy(Evaluator ev, Operand[] a)
    {
        var fields = ev.Table(a[0]);
        var data = new PivotData(ev, fields, ev.Table(a[1]), a[2], ev.Int(a, 3, -1), a.Has(6) ? ev.Table(a[6]) : null);
        var depth = ev.Int(a, 4, 1);
        // Names of functions below each other have a column of their own.
        int width = fields.GetLength(1), first = width + (data.Down ? 1 : 0), columns = first + data.ValueColumns;
        Args.Require(Math.Abs(depth) <= width, CellError.Value);
        var groups = data.Groups(fields, data.Rows);
        data.Sort(groups, Orders(ev, a, 5), (g, c) => data.Total(g.Rows, c, data.Rows));
        var lines = new List<CellValue[]>();
        if (data is { Names: { } names, Down: false }) lines.Add([.. Enumerable.Repeat(CellValue.Of(""), width), .. names.Select(CellValue.Of)]);
        if (data.ShowHeaders)
        {
            var head = new CellValue[columns];
            for (var c = 0; c < columns; c++)
                head[c] = c >= width && c < first ? CellValue.Of("") : data.HasHeaders ? c < width ? fields[0, c] : data.Header(c - first)
                    : CellValue.Of(FieldWord(ev, c < width, c < width ? c + 1 : Math.Min(c - first, data.Values.GetLength(1) - 1) + 1));
            lines.Add(head);
        }

        void Put(IEnumerable<CellValue> key, List<int> rows)
        {
            var given = key.ToList();
            for (var i = 0; i < data.Lines; i++) lines.Add(Line(given, rows, i));
        }

        CellValue[] Line(IEnumerable<CellValue> key, List<int> rows, int at)
        {
            var line = new CellValue[columns];
            Array.Fill(line, CellValue.Of(""));
            var c = 0;
            foreach (var k in key) line[c++] = k;
            if (data.Down) line[width] = CellValue.Of(data.Names![at]);
            for (c = 0; c < data.ValueColumns; c++) line[first + c] = data.Total(rows, c, data.Rows, at);
            return line;
        }

        // Subtotals of the first fields, one level for each step of the depth beyond the grand total.
        void Level(List<PivotGroup> part, int level)
        {
            if (level >= Math.Abs(depth) - 1 || level >= width - 1)
            {
                foreach (var g in part) Put(g.Key, g.Rows);
                return;
            }
            foreach (var same in part.GroupBy(g => g.Key[level].ToString(), StringComparer.OrdinalIgnoreCase))
            {
                var inner = same.ToList();
                List<int> all = [.. inner.SelectMany(g => g.Rows)];
                if (depth < 0) Put(inner[0].Key.Take(level + 1), all);
                Level(inner, level + 1);
                if (depth > 0) Put(inner[0].Key.Take(level + 1), all);
            }
        }

        CellValue[] grand = [CellValue.Of(TotalWord(ev, Math.Abs(depth) > 1))];
        if (depth < 0) Put(grand, data.Rows);
        Level(groups, 0);
        if (depth > 0) Put(grand, data.Rows);
        Args.Require(lines.Count > 0, CellError.Calc);
        var r = ev.NewArray(lines.Count, columns);
        for (var i = 0; i < lines.Count; i++)
            for (var c = 0; c < columns; c++) r[i, c] = lines[i][c];
        return r;
    }

    private static string FieldWord(Evaluator ev, bool row, int number) => (ev.Options.Polish ? row ? "Pole wiersza " : "Wartość " : row ? "Row Field " : "Value ") + number;

    private static string TotalWord(Evaluator ev, bool grand) => ev.Options.Polish ? grand ? "Suma końcowa" : "Suma" : grand ? "Grand Total" : "Total";

    private static Operand PivotBy(Evaluator ev, Operand[] a)
    {
        CellValue[,] rowFields = ev.Table(a[0]), columnFields = ev.Table(a[1]);
        var data = new PivotData(ev, rowFields, ev.Table(a[2]), a[3], ev.Int(a, 4, -1), a.Has(9) ? ev.Table(a[9]) : null);
        Args.Require(columnFields.GetLength(0) == data.Values.GetLength(0), CellError.Value);
        int rowDepth = ev.Int(a, 5, 1), columnDepth = ev.Int(a, 7, 1);
        int left = rowFields.GetLength(1), top = columnFields.GetLength(1);
        // Only grand totals; subtotals of several levels are not made.
        Args.Require(Math.Abs(rowDepth) <= left && Math.Abs(columnDepth) <= top, CellError.Value);
        var rows = data.Groups(rowFields, data.Rows);
        var columns = data.Groups(columnFields, data.Rows);
        data.Sort(rows, Orders(ev, a, 6), (g, c) => data.Total(g.Rows, c, data.Rows));
        data.Sort(columns, Orders(ev, a, 8), (g, c) => data.Total(g.Rows, c, data.Rows));
        var total = new PivotGroup([CellValue.Of(TotalWord(ev, false))]);
        total.Rows.AddRange(data.Rows);
        if (rowDepth != 0) rows.Insert(rowDepth < 0 ? 0 : rows.Count, total);
        if (columnDepth != 0) columns.Insert(columnDepth < 0 ? 0 : columns.Count, total);
        // Above: the name of the column field, its values, the names of several functions, the headings of rows and values.
        var n = data.ValueColumns;
        var given = data.HasHeaders && (data.ShowHeaders || n > 1 && data.Names is null);
        int above = data.ShowHeaders && data.HasHeaders ? 1 : 0, named = data.Names is not null && !data.Down ? 1 : 0, head = above + top + named + (given ? 1 : 0), start = left + (data.Down ? 1 : 0);
        var r = ev.NewArray(head + rows.Count * data.Lines, start + columns.Count * n);
        for (var i = 0; i < r.GetLength(0); i++)
            for (var j = 0; j < r.GetLength(1); j++) r[i, j] = CellValue.Of("");
        for (var j = 0; j < columns.Count; j++)
            for (var v = 0; v < n; v++)
            {
                for (var k = 0; k < columns[j].Key.Length; k++) r[above + k, start + j * n + v] = columns[j].Key[k];
                if (named > 0) r[above + top, start + j * n + v] = CellValue.Of(data.Names![v]);
                if (given) r[head - 1, start + j * n + v] = data.Header(v);
            }
        if (above > 0) r[0, start] = columnFields[0, 0];
        if (given && data.ShowHeaders)
            for (var k = 0; k < left; k++) r[head - 1, k] = rowFields[0, k];
        for (var i = 0; i < rows.Count; i++)
        {
            for (var l = 0; l < data.Lines; l++)
            {
                for (var k = 0; k < rows[i].Key.Length; k++) r[head + i * data.Lines + l, k] = rows[i].Key[k];
                if (data.Down) r[head + i * data.Lines + l, left] = CellValue.Of(data.Names![l]);
            }
            for (var j = 0; j < columns.Count; j++)
            {
                var both = ReferenceEquals(rows[i], total) ? columns[j].Rows : ReferenceEquals(columns[j], total) ? rows[i].Rows : [.. rows[i].Rows.Intersect(columns[j].Rows)];
                for (var l = 0; l < data.Lines; l++)
                    for (var v = 0; v < n; v++) r[head + i * data.Lines + l, start + j * n + v] = data.Total(both, v, columns[j].Rows, l);
            }
        }
        return r;
    }

    static partial void RegisterPivoting()
    {
        Fn("GROUPBY", 3, 8, "AARSSRA", GroupBy);
        Fn("PIVOTBY", 4, 11, "AAARSSRSRA", PivotBy);
        Fn("PERCENTOF", 2, 2, "R", (ev, a) =>
        {
            double part = Sum(ev.NumberList([a[0]])), all = Sum(ev.NumberList([a[1]]));
            return all == 0 ? CellError.Div0 : part / all;
        });
    }
}
