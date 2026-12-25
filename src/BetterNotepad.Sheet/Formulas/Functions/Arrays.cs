namespace BetterNotepad.Sheet.Formulas;

internal static partial class FunctionLibrary
{
    private static CellValue[,] Flip(CellValue[,] t)
    {
        var r = new CellValue[t.GetLength(1), t.GetLength(0)];
        for (var i = 0; i < t.GetLength(0); i++)
            for (var j = 0; j < t.GetLength(1); j++) r[j, i] = t[i, j];
        return r;
    }

    private static CellValue[,] Rows(Evaluator ev, CellValue[,] t, IReadOnlyList<int> rows)
    {
        var r = ev.NewArray(rows.Count, t.GetLength(1));
        for (var i = 0; i < rows.Count; i++)
            for (var j = 0; j < t.GetLength(1); j++) r[i, j] = t[rows[i], j];
        return r;
    }

    /// <summary>Order for SORT: numbers, text, booleans, errors; blanks always last.</summary>
    private static int SortOrder(in CellValue a, in CellValue b, int direction)
    {
        if (a.IsEmpty || b.IsEmpty) return a.IsEmpty.CompareTo(b.IsEmpty);
        if (a.IsError || b.IsError) return direction * a.IsError.CompareTo(b.IsError);
        return direction * Values.Compare(a, b);
    }

    private static List<CellValue> Flatten(Evaluator ev, in Operand o, int ignore, bool byColumn)
    {
        var t = ev.TableOrError(o);
        if (byColumn) t = Flip(t);
        var list = new List<CellValue>(t.Length);
        foreach (var v in t)
        {
            if ((ignore & 1) != 0 && v.IsEmpty || (ignore & 2) != 0 && v.IsError) continue;
            list.Add(v);
        }
        return list;
    }

    private static Operand ToLine(Evaluator ev, Operand[] a, bool column)
    {
        var ignore = ev.Int(a, 1);
        Args.Require(ignore is >= 0 and <= 3, CellError.Value);
        var list = Flatten(ev, a[0], ignore, ev.Flag(a, 2));
        Args.Require(list.Count > 0, CellError.Calc);
        var r = ev.NewArray(column ? list.Count : 1, column ? 1 : list.Count);
        for (var i = 0; i < list.Count; i++) r[column ? i : 0, column ? 0 : i] = list[i];
        return r;
    }

    private static Operand Stack(Evaluator ev, Operand[] a, bool vertical)
    {
        if (a[0].Lambda is not null)
        {
            Args.Require(Array.TrueForAll(a, x => x.Lambda is not null), CellError.Calc);
            return new Operand(new FunctionList([.. a.Select(x => x.Lambda!)], vertical));
        }
        // VSTACK(HSTACK(SUM,COUNT),{"Total","Number"}): the names below the functions, or beside them when these stand below each other.
        if (a is [{ Functions: { Names: null } list }, var titles] && list.Down != vertical)
        {
            var names = ev.Table(titles).Cast<CellValue>().Select(v => ev.Text(v)).ToArray();
            Args.Require(names.Length == list.Items.Length, CellError.Value);
            return new Operand(list with { Names = names });
        }
        var tables = a.Select(x => ev.Given(x)).ToArray();
        if (!vertical) tables = [.. tables.Select(Flip)];
        var r = ev.NewArray(tables.Sum(t => t.GetLength(0)), tables.Max(t => t.GetLength(1)));
        var row = 0;
        foreach (var t in tables)
            for (var i = 0; i < t.GetLength(0); i++, row++)
                for (var j = 0; j < r.GetLength(1); j++) r[row, j] = j < t.GetLength(1) ? t[i, j] : CellValue.Of(CellError.NA);
        return vertical ? r : Flip(r);
    }

    /// <summary>TAKE and DROP: which of n rows stay for a count from the start (positive) or the end (negative).</summary>
    private static (int From, int Count) Slice(int n, int count, bool take)
    {
        var size = (int)Math.Min(n, Math.Abs((long)count));
        if (take) return (count > 0 ? 0 : n - size, size);
        return (count > 0 ? size : 0, n - size);
    }

    private static Operand TakeDrop(Evaluator ev, Operand[] a, bool take)
    {
        int rows, columns;
        Area? area = null;
        CellValue[,]? table = null;
        if (a[0].Ref is { Areas.Length: 1 } r)
        {
            area = r.Areas[0];
            (rows, columns) = (r.Areas[0].Range.Rows, r.Areas[0].Range.Columns);
        }
        else
        {
            table = ev.Table(a[0]);
            (rows, columns) = (table.GetLength(0), table.GetLength(1));
        }
        var whole = take ? int.MaxValue : 0;
        int byRows = ev.Int(a, 1, whole), byColumns = ev.Int(a, 2, whole);
        var (top, height) = Slice(rows, byRows, take);
        var (left, width) = Slice(columns, byColumns, take);
        Args.Require(height > 0 && width > 0, CellError.Calc);
        if (area is { } x) return Part(x, top, left, height, width);
        var result = ev.NewArray(height, width);
        for (var i = 0; i < height; i++)
            for (var j = 0; j < width; j++) result[i, j] = table![top + i, left + j];
        return result;
    }

    private static Operand ChooseLines(Evaluator ev, Operand[] a, bool columns)
    {
        var t = ev.Given(a[0]);
        if (columns) t = Flip(t);
        var picks = new List<int>();
        for (var i = 1; i < a.Length; i++)
            foreach (var v in ev.Table(a[i]))
            {
                var n = (int)Math.Truncate(ev.Number(v));
                Args.Require(n != 0 && Math.Abs(n) <= t.GetLength(0), CellError.Value);
                picks.Add(n > 0 ? n - 1 : t.GetLength(0) + n);
            }
        var r = Rows(ev, t, picks);
        return columns ? Flip(r) : r;
    }

    private static Operand Wrap(Evaluator ev, Operand[] a, bool intoRows)
    {
        var t = ev.Cells(a[0]);
        Args.Require(t.GetLength(0) == 1 || t.GetLength(1) == 1, CellError.Value);
        var list = t.Cast<CellValue>().ToList();
        var n = ev.Int(a, 1);
        Args.Require(n >= 1);
        var lines = (list.Count + n - 1) / n;
        var r = ev.NewArray(lines, Math.Min(n, list.Count));
        var pad = a.Has(2) ? ev.Single(a[2]) : CellValue.Of(CellError.NA);
        for (var i = 0; i < lines; i++)
            for (var j = 0; j < r.GetLength(1); j++) r[i, j] = i * n + j < list.Count ? list[i * n + j] : pad;
        return intoRows ? r : Flip(r);
    }

    static partial void RegisterArrays()
    {
        Fn("TRANSPOSE", 1, 1, "A", (ev, a) => Flip(ev.Table(a[0])));
        Fn("FILTER", 2, 3, "AAR", (ev, a) =>
        {
            var t = ev.Table(a[0]);
            var keep = ev.Table(a[1]);
            var byColumns = keep.GetLength(0) == 1 && keep.GetLength(1) == t.GetLength(1) && !(t.GetLength(0) == 1 && keep.Length == 1);
            if (byColumns) (t, keep) = (Flip(t), Flip(keep));
            Args.Require(keep.GetLength(1) == 1 && keep.GetLength(0) == t.GetLength(0), CellError.Value);
            var rows = new List<int>();
            for (var i = 0; i < keep.GetLength(0); i++)
                if (ev.Boolean(keep[i, 0])) rows.Add(i);
            if (rows.Count == 0) return a.Has(2) ? a[2] : CellError.Calc;
            var r = Rows(ev, t, rows);
            return byColumns ? Flip(r) : r;
        });
        Fn("SORT", 1, 4, "ARRS", (ev, a) =>
        {
            var t = ev.Table(a[0]);
            var byColumns = ev.Flag(a, 3);
            if (byColumns) t = Flip(t);
            var keys = a.Has(1) ? ev.Table(a[1]).Cast<CellValue>().Select(v => (int)ev.Number(v)).ToArray() : [1];
            var orders = a.Has(2) ? ev.Table(a[2]).Cast<CellValue>().Select(v => (int)ev.Number(v)).ToArray() : [1];
            Args.Require(keys.All(k => k >= 1 && k <= t.GetLength(1)) && orders.All(o => o is 1 or -1), CellError.Value);
            var rows = Enumerable.Range(0, t.GetLength(0)).ToList();
            var comparer = Comparer<int>.Create((x, y) =>
            {
                for (var k = 0; k < keys.Length; k++)
                {
                    var c = SortOrder(t[x, keys[k] - 1], t[y, keys[k] - 1], orders[Math.Min(k, orders.Length - 1)]);
                    if (c != 0) return c;
                }
                return 0;
            });
            var r = Rows(ev, t, rows.Order(comparer).ToList());
            return byColumns ? Flip(r) : r;
        });
        Fn("SORTBY", 2, 254, "A", (ev, a) =>
        {
            var t = ev.Table(a[0]);
            var keys = new List<(CellValue[] Values, int Order)>();
            bool? byColumns = null;
            for (var i = 1; i < a.Length; i += 2)
            {
                var by = ev.Table(a[i]);
                if (by.Length == 1 && by[0, 0].IsError) return by[0, 0];
                var column = by.GetLength(1) == 1 && by.GetLength(0) == t.GetLength(0);
                var row = by.GetLength(0) == 1 && by.GetLength(1) == t.GetLength(1);
                Args.Require(column || row, CellError.Value);
                byColumns ??= !column;
                Args.Require(byColumns == true ? row : column, CellError.Value);
                var order = ev.Int(a, i + 1, 1);
                Args.Require(order is 1 or -1, CellError.Value);
                keys.Add((by.Cast<CellValue>().ToArray(), order));
            }
            if (byColumns == true) t = Flip(t);
            var comparer = Comparer<int>.Create((x, y) =>
            {
                foreach (var (values, order) in keys)
                {
                    var c = SortOrder(values[x], values[y], order);
                    if (c != 0) return c;
                }
                return 0;
            });
            var r = Rows(ev, t, Enumerable.Range(0, t.GetLength(0)).Order(comparer).ToList());
            return byColumns == true ? Flip(r) : r;
        });
        Fn("UNIQUE", 1, 3, "ASS", (ev, a) =>
        {
            var t = ev.Table(a[0]);
            var byColumns = ev.Flag(a, 1);
            var once = ev.Flag(a, 2);
            if (byColumns) t = Flip(t);
            var seen = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var first = new List<int>();
            var counts = new List<int>();
            var key = new System.Text.StringBuilder();
            for (var i = 0; i < t.GetLength(0); i++)
            {
                key.Clear();
                for (var j = 0; j < t.GetLength(1); j++) key.Append((int)t[i, j].Kind).Append(t[i, j].ToString()).Append('\u0001');
                var k = key.ToString();
                if (seen.TryGetValue(k, out var at)) counts[at]++;
                else
                {
                    seen[k] = first.Count;
                    first.Add(i);
                    counts.Add(1);
                }
            }
            var rows = once ? first.Where((_, i) => counts[i] == 1).ToList() : first;
            Args.Require(rows.Count > 0, CellError.Calc);
            var r = Rows(ev, t, rows);
            return byColumns ? Flip(r) : r;
        });
        Fn("TAKE", 2, 3, "RSS", (ev, a) => TakeDrop(ev, a, true));
        Fn("DROP", 2, 3, "RSS", (ev, a) => TakeDrop(ev, a, false));
        Fn("CHOOSEROWS", 2, 254, "A", (ev, a) => ChooseLines(ev, a, false));
        Fn("CHOOSECOLS", 2, 254, "A", (ev, a) => ChooseLines(ev, a, true));
        Fn("VSTACK", 1, 254, "A", (ev, a) => Stack(ev, a, true));
        Fn("HSTACK", 1, 254, "A", (ev, a) => Stack(ev, a, false));
        Fn("TOCOL", 1, 3, "ASS", (ev, a) => ToLine(ev, a, true));
        Fn("TOROW", 1, 3, "ASS", (ev, a) => ToLine(ev, a, false));
        Fn("WRAPROWS", 2, 3, "ASR", (ev, a) => Wrap(ev, a, true));
        Fn("WRAPCOLS", 2, 3, "ASR", (ev, a) => Wrap(ev, a, false));
        Fn("EXPAND", 2, 4, "ASSR", (ev, a) =>
        {
            var t = ev.Table(a[0]);
            int rows = ev.Int(a, 1, t.GetLength(0)), columns = ev.Int(a, 2, t.GetLength(1));
            Args.Require(rows >= t.GetLength(0) && columns >= t.GetLength(1), CellError.Value);
            var pad = a.Length > 3 ? ev.Single(a[3]) : CellValue.Of(CellError.NA);
            var r = ev.NewArray(rows, columns);
            for (var i = 0; i < rows; i++)
                for (var j = 0; j < columns; j++) r[i, j] = i < t.GetLength(0) && j < t.GetLength(1) ? t[i, j] : pad;
            return r;
        });
        Fn("TRIMRANGE", 1, 3, "RSS", (ev, a) =>
        {
            if (a[0].Ref is { Areas: [var whole] })
            {
                int byRows = ev.Int(a, 1, 3), byColumns = ev.Int(a, 2, 3);
                Args.Require(byRows is >= 0 and <= 3 && byColumns is >= 0 and <= 3, CellError.Value);
                if (byRows == 0 && byColumns == 0) return a[0];
                return ev.Trimmed(whole, (RefTrim)byRows, (RefTrim)byColumns) is { } filled ? new Operand(new RefValue(filled)) : CellError.Ref;
            }
            var t = ev.Table(a[0]);
            int top = 0, bottom = t.GetLength(0) - 1, left = 0, right = t.GetLength(1) - 1;
            int rows = ev.Int(a, 1, 3), columns = ev.Int(a, 2, 3);
            Args.Require(rows is >= 0 and <= 3 && columns is >= 0 and <= 3, CellError.Value);
            bool EmptyRow(int i) => Enumerable.Range(0, t.GetLength(1)).All(j => t[i, j].IsEmpty);
            bool EmptyColumn(int j) => Enumerable.Range(0, t.GetLength(0)).All(i => t[i, j].IsEmpty);
            if ((rows & 1) != 0) while (top <= bottom && EmptyRow(top)) top++;
            if ((rows & 2) != 0) while (bottom >= top && EmptyRow(bottom)) bottom--;
            if ((columns & 1) != 0) while (left <= right && EmptyColumn(left)) left++;
            if ((columns & 2) != 0) while (right >= left && EmptyColumn(right)) right--;
            Args.Require(top <= bottom && left <= right, CellError.Ref);
            var r = ev.NewArray(bottom - top + 1, right - left + 1);
            for (var i = 0; i < r.GetLength(0); i++)
                for (var j = 0; j < r.GetLength(1); j++) r[i, j] = t[top + i, left + j];
            return r;
        });
    }
}
