namespace BetterNotepad.Sheet.Formulas;

internal static partial class FunctionLibrary
{
    /// <summary>AND / OR / XOR: numbers and booleans from anywhere, text in references ignored, typed "TRUE"/"FALSE" read.</summary>
    private static Operand Logical(Evaluator ev, Operand[] a, Func<int, int, bool> result)
    {
        int count = 0, yes = 0;

        void Put(bool b)
        {
            count++;
            if (b) yes++;
        }

        ev.FirstError(a);
        foreach (var o in a)
            if (o.Ref is not null || o.Value.Kind == ValueKind.Array)
                ev.Each(o, v =>
                {
                    if (v.IsError) throw new EvalError(v.Error);
                    if (v.Kind is ValueKind.Number or ValueKind.Bool) Put(v.Number != 0);
                });
            else if (o.Value.Kind == ValueKind.Text)
            {
                // Text that is no boolean is passed over.
                if (ev.TryBoolean(o.Value.Text, out var b)) Put(b);
            }
            else Put(ev.Boolean(o.Value));
        return count == 0 ? CellError.Value : result(yes, count);
    }

    /// <summary>IF and its kin: a condition that is an array picks element by element.</summary>
    private static Operand Choose(Evaluator ev, CellValue condition, Node yes, Node? no)
    {
        if (condition.Kind != ValueKind.Array)
        {
            if (condition.IsError) return condition;
            if (ev.Boolean(condition)) return ev.Eval(yes);
            return no is null ? false : ev.Eval(no);
        }
        CellValue? a = null, b = null;
        var c = condition.Array;
        // IF({1,0},A1:A9,C1:C9) puts two ranges side by side, in every kind of formula.
        CellValue Branch(Node? n)
        {
            if (n is null) return CellValue.False;
            var mode = ev.ArrayMode;
            ev.ArrayMode = true;
            try { return ev.Value(ev.Eval(n)); }
            finally { ev.ArrayMode = mode; }
        }
        // Text among the conditions is an error in its place only.
        condition = ev.Map(condition, x => x.Kind == ValueKind.Text ? ev.TryBoolean(x.Text, out var said) ? CellValue.Of(said) : CellValue.Of(CellError.Value) : x);
        c = condition.Array;
        foreach (var x in c)
            if (!x.IsError)
            {
                if (x.Number != 0) a ??= Branch(yes);
                else b ??= Branch(no);
            }
        int rows = c.GetLength(0), columns = c.GetLength(1);
        foreach (var v in new[] { a, b })
            if (v is { Kind: ValueKind.Array } x)
            {
                rows = Math.Max(rows, x.Array.GetLength(0));
                columns = Math.Max(columns, x.Array.GetLength(1));
            }
        var r = ev.NewArray(rows, columns);
        for (var i = 0; i < rows; i++)
            for (var j = 0; j < columns; j++)
            {
                var test = Evaluator.Element(condition, i, j);
                if (test.IsError) r[i, j] = test;
                else
                {
                    var pick = test.Number != 0 ? a : b;
                    r[i, j] = Evaluator.Element(pick ?? CellValue.Of(CellError.Value), i, j);
                }
            }
        return r;
    }

    private static string ParameterName(Node n) => n is NameNode { Sheet: null } name ? name.Name : throw new EvalError(CellError.Value);

    private static Operand Fallback(Evaluator ev, Node[] a, Func<CellValue, bool> failed)
    {
        var o = ev.Eval(a[0]);
        var v = ev.Value(o);
        if (v.Kind != ValueKind.Array) return failed(v) ? ev.Eval(a[1]) : o;
        if (!v.Array.Cast<CellValue>().Any(failed)) return v;
        var other = ev.Value(ev.Eval(a[1]));
        int rows = v.Array.GetLength(0), columns = v.Array.GetLength(1);
        if (other.Kind == ValueKind.Array) (rows, columns) = (Math.Max(rows, other.Array.GetLength(0)), Math.Max(columns, other.Array.GetLength(1)));
        var r = ev.NewArray(rows, columns);
        for (var i = 0; i < rows; i++)
            for (var j = 0; j < columns; j++) r[i, j] = Evaluator.Element(v, i, j) is var x && failed(x) ? Evaluator.Element(other, i, j) : x;
        return r;
    }

    private static CellValue Item(Evaluator ev, Operand o)
    {
        // A whole range handed back is more than one value, whatever kind of formula it stands in.
        if (o.Ref is { IsSingleCell: false }) throw new EvalError(CellError.Calc);
        var v = ev.Value(o);
        if (v.Kind != ValueKind.Array) return v;
        return v.Array.Length == 1 ? v.Array[0, 0] : throw new EvalError(CellError.Calc);
    }

    static partial void RegisterLogic()
    {
        Scalar("TRUE", 0, 0, (_, _) => true);
        Scalar("FALSE", 0, 0, (_, _) => false);
        Scalar("NOT", 1, 1, (ev, a) => !ev.Boolean(a[0].Value));
        Fn("AND", 1, Many, "R", (ev, a) => Logical(ev, a, (yes, n) => yes == n));
        Fn("OR", 1, Many, "R", (ev, a) => Logical(ev, a, (yes, _) => yes > 0));
        Fn("XOR", 1, Many, "R", (ev, a) => Logical(ev, a, (yes, _) => yes % 2 == 1));
        Lazy("IF", 2, 3, (ev, a) => Choose(ev, ev.Value(ev.Eval(a[0])), a[1], a.Length > 2 ? a[2] : null));
        Lazy("IFERROR", 2, 2, (ev, a) => Fallback(ev, a, v => v.IsError));
        Lazy("IFNA", 2, 2, (ev, a) => Fallback(ev, a, v => v.IsError && v.Error == CellError.NA));
        Lazy("IFS", 2, 254, (ev, a) =>
        {
            Args.Require(a.Length % 2 == 0, CellError.NA);
            for (var i = 0; i < a.Length; i += 2)
            {
                var c = ev.Value(ev.Eval(a[i]));
                if (c.Kind == ValueKind.Array) return Choose(ev, c, a[i + 1], i + 2 < a.Length ? new CallNode("IFS", a[(i + 2)..]) { Function = Find("IFS") } : new ErrorNode(CellError.NA));
                if (ev.Boolean(c)) return ev.Eval(a[i + 1]);
            }
            return CellError.NA;
        });
        Lazy("SWITCH", 3, 254, (ev, a) =>
        {
            var v = ev.Value(ev.Eval(a[0]));
            if (v.Kind == ValueKind.Array) return Broadcast();
            if (v.IsError) return v;
            // As long as all are single values only what is needed is computed: a function that calls itself ends here.
            var i = 1;
            for (; i + 1 < a.Length; i += 2)
            {
                var candidate = ev.Value(ev.Eval(a[i]));
                if (candidate.Kind == ValueKind.Array) return Broadcast();
                if (candidate.IsError) return candidate;
                if (Same(v, candidate)) return ev.Eval(a[i + 1]);
            }
            return i < a.Length ? ev.Eval(a[i]) : CellError.NA;

            static bool Same(in CellValue v, in CellValue candidate) =>
                v.IsEmpty ? candidate.IsEmpty || candidate.Kind == ValueKind.Number && candidate.Number == 0 : (candidate.Kind == v.Kind || candidate.IsEmpty) && Values.Compare(candidate, v) == 0;

            // With an array among the values everything is spread out to the size of the largest.
            Operand Broadcast()
            {
                var all = Array.ConvertAll(a, x => ev.TableOrError(ev.Eval(x)));
                int rows = all.Max(t => t.GetLength(0)), columns = all.Max(t => t.GetLength(1));
                var each = ev.NewArray(rows, columns);
                for (var r = 0; r < rows; r++)
                    for (var c = 0; c < columns; c++) each[r, c] = At(r, c);
                return each;

                CellValue At(int r, int c)
                {
                    CellValue Of(int k)
                    {
                        var t = all[k];
                        int y = t.GetLength(0) == 1 ? 0 : r, x = t.GetLength(1) == 1 ? 0 : c;
                        return y < t.GetLength(0) && x < t.GetLength(1) ? t[y, x] : CellValue.Of(CellError.NA);
                    }
                    var wanted = Of(0);
                    if (wanted.IsError) return wanted;
                    var k = 1;
                    for (; k + 1 < all.Length; k += 2)
                    {
                        var candidate = Of(k);
                        if (candidate.IsError) return candidate;
                        if (Same(wanted, candidate)) return Of(k + 1);
                    }
                    return k < all.Length ? Of(k) : CellValue.Of(CellError.NA);
                }
            }
        });
        Lazy("LET", 3, 253, (ev, a) =>
        {
            Args.Require(a.Length % 2 == 1, CellError.Value);
            var saved = ev.Scope;
            try
            {
                for (var i = 0; i + 1 < a.Length; i += 2)
                {
                    var name = ParameterName(a[i]);
                    ev.Scope = new Scope(name, ev.Eval(a[i + 1]), ev.Scope);
                }
                return ev.Eval(a[^1]);
            }
            finally { ev.Scope = saved; }
        });
        Lazy("LAMBDA", 1, 254, (ev, a) => new Operand(new Lambda(a[..^1].Select(ParameterName).ToArray(), a[^1], ev.Scope) { OfBook = ev.InBookName, Required = a[..^1].Count(n => n is not NameNode { Optional: true }) }));
        Lazy("ISOMITTED", 1, 1, (ev, a) =>
        {
            if (a[0] is not NameNode n) return false;
            for (var s = ev.Scope; s is not null; s = s.Parent)
                if (string.Equals(s.Name, n.Name, StringComparison.OrdinalIgnoreCase)) return s.Value.IsMissing;
            return false;
        });

        Fn("MAP", 2, 254, "R", (ev, a) =>
        {
            var f = ev.Function(a[^1], a.Length - 1);
            var tables = a[..^1].Select(x => ev.Given(x)).ToArray();
            int rows = tables.Max(t => t.GetLength(0)), columns = tables.Max(t => t.GetLength(1));
            Args.Require(rows * columns == 1 || !a[1..^1].Any(x => x.Ref is null && x.Value.Kind != ValueKind.Array), CellError.Value);
            var r = ev.NewArray(rows, columns);
            for (var i = 0; i < rows; i++)
                for (var j = 0; j < columns; j++)
                {
                    var args = new Operand[tables.Length];
                    for (var k = 0; k < args.Length; k++) args[k] = i < tables[k].GetLength(0) && j < tables[k].GetLength(1) ? Args.Part(a[k], tables[k], i, j, 1, 1, true) : CellValue.Of(CellError.NA);
                    r[i, j] = Item(ev, ev.Invoke(f, args));
                }
            return r;
        });
        Fn("REDUCE", 2, 3, "R", (ev, a) =>
        {
            var f = ev.Function(a[^1], 2);
            var table = ev.Table(a[^2]);
            // Without a start value the first element is one.
            var accumulator = a.Length == 3 && a.Has(0) ? a[0] : (Operand?)null;
            for (var i = 0; i < table.GetLength(0); i++)
                for (var j = 0; j < table.GetLength(1); j++)
                {
                    var next = Args.Part(a[^2], table, i, j, 1, 1, true);
                    accumulator = accumulator is { } before ? ev.Invoke(f, [before, next]) : next;
                }
            return accumulator!.Value;
        });
        Fn("SCAN", 2, 3, "R", (ev, a) =>
        {
            var f = ev.Function(a[^1], 2);
            var table = ev.Table(a[^2]);
            Args.Require(!(a.Length == 3 && a.Has(0) && ev.TableOrError(a[0]).Length > 1), CellError.Calc);
            var accumulator = a.Length == 3 && a.Has(0) ? ev.Single(a[0]) : (CellValue?)null;
            var r = ev.NewArray(table.GetLength(0), table.GetLength(1));
            for (var i = 0; i < table.GetLength(0); i++)
                for (var j = 0; j < table.GetLength(1); j++)
                {
                    accumulator = accumulator is { } before ? Item(ev, ev.Invoke(f, [before, Args.Part(a[^2], table, i, j, 1, 1, true)])) : table[i, j];
                    r[i, j] = accumulator.Value;
                }
            return r;
        });
        Fn("BYROW", 2, 2, "R", (ev, a) =>
        {
            var f = ev.Function(a[1]);
            var table = ev.Given(a[0]);
            var r = ev.NewArray(table.GetLength(0), 1);
            for (var i = 0; i < table.GetLength(0); i++)
                r[i, 0] = Item(ev, ev.Invoke(f, [Args.Part(a[0], table, i, 0, 1, table.GetLength(1))]));
            return r;
        });
        Fn("BYCOL", 2, 2, "R", (ev, a) =>
        {
            var f = ev.Function(a[1]);
            var table = ev.Given(a[0]);
            var r = ev.NewArray(1, table.GetLength(1));
            for (var j = 0; j < table.GetLength(1); j++)
                r[0, j] = Item(ev, ev.Invoke(f, [Args.Part(a[0], table, 0, j, table.GetLength(0), 1)]));
            return r;
        });
        Fn("MAKEARRAY", 3, 3, "SSR", (ev, a) =>
        {
            int rows = ev.Int(a, 0, 1), columns = ev.Int(a, 1, 1);
            Args.Require(rows == ev.Num(a, 0, 1) && columns == ev.Num(a, 1, 1) && rows is > 0 and <= CellRef.MaxRows && columns is > 0 and <= CellRef.MaxColumns, CellError.Value);
            var f = ev.Function(a[2]);
            var r = ev.NewArray(rows, columns);
            for (var i = 0; i < rows; i++)
                for (var j = 0; j < columns; j++) r[i, j] = Item(ev, ev.Invoke(f, [(double)(i + 1), (double)(j + 1)]));
            return r;
        });
    }
}
