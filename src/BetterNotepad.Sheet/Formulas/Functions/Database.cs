namespace BetterNotepad.Sheet.Formulas;

internal static partial class FunctionLibrary
{
    /// <summary>The field's values of the records a criteria block accepts: rows are alternatives, columns of a row must all hold.</summary>
    private static List<CellValue> Records(Evaluator ev, Operand[] a, bool fieldOptional)
    {
        var data = ev.Table(a[0]);
        var criteria = ev.Table(a[2]);
        Args.Require(data.GetLength(0) >= 2 && criteria.GetLength(0) >= 2, CellError.Value);
        var headers = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (var c = 0; c < data.GetLength(1); c++) headers.TryAdd(data[0, c].ToString(), c);

        var field = -1;
        if (a.Has(1))
        {
            var f = ev.Single(a[1]);
            if (f.Kind == ValueKind.Text) Args.Require(headers.TryGetValue(f.Text, out field), CellError.Value);
            else
            {
                field = (int)ev.Number(f) - 1;
                Args.Require(field >= 0 && field < data.GetLength(1), CellError.Value);
            }
        }
        else Args.Require(fieldOptional, CellError.Value);

        var alternatives = new List<List<(int Column, Criterion Test)>>();
        for (var r = 1; r < criteria.GetLength(0); r++)
        {
            var tests = new List<(int, Criterion)>();
            var possible = true;
            for (var c = 0; c < criteria.GetLength(1); c++)
            {
                var value = criteria[r, c];
                if (value.IsEmpty) continue;
                if (!headers.TryGetValue(criteria[0, c].ToString(), out var column))
                {
                    // Under a heading the data does not have stands a condition computed already: true or not.
                    possible &= value.Kind is ValueKind.Number or ValueKind.Bool && value.Number != 0;
                    continue;
                }
                // Plain text means "begins with".
                if (value.Kind == ValueKind.Text && value.Text.Length > 0 && value.Text[0] is not ('=' or '<' or '>')) value = CellValue.Of(value.Text + "*");
                tests.Add((column, new Criterion(value, ev)));
            }
            if (possible) alternatives.Add(tests);
        }

        var result = new List<CellValue>();
        for (var r = 1; r < data.GetLength(0); r++)
            foreach (var tests in alternatives)
            {
                var row = r;
                if (!tests.All(t => t.Test.Matches(data[row, t.Column]))) continue;
                result.Add(field < 0 ? CellValue.Of(1.0) : data[r, field]);
                break;
            }
        return result;
    }

    private static void Db(string name, Func<List<double>, Operand> of) => Fn(name, 3, 3, "RSR", (ev, a) => of(Only(Records(ev, a, false))));

    static partial void RegisterDatabase()
    {
        Db("DSUM", x => Sum(x));
        Db("DAVERAGE", x => Mean(x));
        Db("DMAX", x => x.Count == 0 ? 0 : x.Max());
        Db("DMIN", x => x.Count == 0 ? 0 : x.Min());
        Db("DPRODUCT", x => x.Count == 0 ? 0 : x.Aggregate(1.0, (p, v) => p * v));
        Db("DSTDEV", x => Math.Sqrt(Variance(x, true)));
        Db("DSTDEVP", x => Math.Sqrt(Variance(x, false)));
        Db("DVAR", x => Variance(x, true));
        Db("DVARP", x => Variance(x, false));
        Fn("DCOUNT", 2, 3, "RSR", (ev, a) =>
        {
            var full = a.Length == 3 ? a : [a[0], new Operand(CellValue.Empty), a[1]];
            var records = Records(ev, full, true);
            return full.Has(1) ? records.Count(v => v.Kind == ValueKind.Number) : records.Count;
        });
        Fn("DCOUNTA", 2, 3, "RSR", (ev, a) =>
        {
            var full = a.Length == 3 ? a : [a[0], new Operand(CellValue.Empty), a[1]];
            return Records(ev, full, true).Count(v => !v.IsEmpty);
        });
        Fn("DGET", 3, 3, "RSR", (ev, a) =>
        {
            var records = Records(ev, a, false);
            return records.Count == 1 ? records[0] : records.Count == 0 ? CellError.Value : CellError.Num;
        });
    }
}
