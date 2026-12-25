using System.Globalization;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Office.Tests.Formulas;

/// <summary>Runs "formula => expected" lines against the sample data.</summary>
internal static class CaseRunner
{
    /// <summary>The sample data every case sees.</summary>
    public static FakeWorkbook Workbook()
    {
        var w = new FakeWorkbook("Sheet1", "Data", "Third");
        object?[][] rows =
        [
            [10, "apple", 1, true],
            [20, "banana", 2, "7"],
            [30, "cherry", 3, "#N/A"],
            [40, "apple pie", 4, null],
            [50, null, 5, 0],
        ];
        for (var r = 0; r < rows.Length; r++)
            for (var c = 0; c < rows[r].Length; c++)
                if (rows[r][c] is { } v) w.Set(new CellRef(r, c).ToString(), v);
        // The orchard of the database function examples.
        object?[][] orchard =
        [
            ["Tree", "Height", "Age", "Yield", "Profit"],
            ["Apple", 18, 20, 14, 105],
            ["Pear", 12, 12, 10, 96],
            ["Cherry", 13, 14, 9, 105],
            ["Apple", 14, 15, 10, 75],
            ["Pear", 9, 8, 8, 76.8],
            ["Apple", 8, 9, 6, 45],
        ];
        for (var r = 0; r < orchard.Length; r++)
            for (var c = 0; c < orchard[r].Length; c++) w.Set("Data!" + new CellRef(r, c), orchard[r][c]);
        object?[][] criteria = [["Tree", "Height", "Height"], ["=Apple", ">10", "<16"], ["=Pear", null, null]];
        for (var r = 0; r < criteria.Length; r++)
            for (var c = 0; c < criteria[r].Length; c++)
                if (criteria[r][c] is { } v) w.At(1, r + 9, c).Value = FakeWorkbook.Of(v);
        w.Set("Third!A1", 100).Set("Third!A2", "=SUM(1,2)");
        for (var i = 0; i < TruthWorkbook.Formats.Length; i++) w.Looks[(2, i, 1)] = new CellAppearance(TruthWorkbook.Formats[i], 20, true, "general");
        foreach (var (row, align) in ((int, string)[])[(20, "left"), (21, "right"), (22, "center"), (23, "general")])
        {
            w.Set("Third!" + new CellRef(row, 1), "x");
            w.Looks[(2, row, 1)] = new CellAppearance("General", 20, row != 23, align);
        }
        w.Names["Rate"] = "0.05";
        w.Names["Prices"] = "Sheet1!$A$1:$A$5";
        w.Names["Twice"] = "LAMBDA(x,x*2)";
        w.Tables.Add(new TableInfo("Orchard", 1, CellRange.Parse("A1:E7")!.Value, ["Tree", "Height", "Age", "Yield", "Profit"], true, false));
        return w;
    }

    public static CalcOptions Options { get; } = new() { DecimalSeparator = ',', Polish = true, SpaceGroups = true, AnsiCodePage = 1250, Clock = () => new DateTime(2026, 12, 23, 13, 30, 0), Random = new Random(1), FileName = "book.xlsx" };

    public static string Show(CellValue v)
    {
        if (v.Kind == ValueKind.Array)
        {
            var a = v.Array;
            return "{" + string.Join(";", Enumerable.Range(0, a.GetLength(0)).Select(r => string.Join(",", Enumerable.Range(0, a.GetLength(1)).Select(c => Show(a[r, c]))))) + "}";
        }
        return v.Kind == ValueKind.Text ? "\"" + v.Text + "\"" : v.ToString();
    }

    /// <summary>Numbers match to nine digits unless told otherwise.</summary>
    public static bool Matches(string expected, string actual, double close = 1e-9)
    {
        if (expected == actual) return true;
        var e = Split(expected);
        var a = Split(actual);
        if (e.Count != a.Count) return false;
        for (var i = 0; i < e.Count; i++)
        {
            if (e[i] == a[i]) continue;
            if (!double.TryParse(e[i], NumberStyles.Float, CultureInfo.InvariantCulture, out var x) || !double.TryParse(a[i], NumberStyles.Float, CultureInfo.InvariantCulture, out var y)) return false;
            var tolerance = Math.Abs(x) * close;
            if (Math.Abs(x - y) > tolerance + (close > 1e-8 ? close : 1e-12)) return false;
        }
        return true;

        // Numbers apart from the punctuation between them.
        static List<string> Split(string s)
        {
            if (s.StartsWith('"')) return [s];
            var parts = new List<string>();
            var from = 0;
            for (var i = 0; i <= s.Length; i++)
                if (i == s.Length || s[i] is '{' or '}' or ',' or ';')
                {
                    if (i > from) parts.Add(s[from..i]);
                    if (i < s.Length) parts.Add(s[i].ToString());
                    from = i + 1;
                }
            return parts;
        }
    }

    /// <summary>The result as a cell shows it: blanks of a spill read as 0, a spill too large for its block is an error.</summary>
    public static string Compute(CalcEngine engine, string formula, CellRef at, bool dynamic)
    {
        try
        {
            var v = engine.Evaluate(formula, 0, at.Row, at.Column, dynamic);
            if (v.Kind != ValueKind.Array) return Show(v);
            var a = (CellValue[,])v.Array.Clone();
            for (var r = 0; r < a.GetLength(0); r++)
                for (var c = 0; c < a.GetLength(1); c++)
                    if (a[r, c].IsEmpty) a[r, c] = CellValue.Of(0.0);
            return Show(CellValue.Of(a));
        }
        catch (Exception e) when (e is not OutOfMemoryException) { return e.GetType().Name + ": " + e.Message; }
    }
}
