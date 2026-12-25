using System.Diagnostics;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Office.Tests.Formulas;

/// <summary>
/// How long calculation takes, written to the folder in FORMULA_SPEED (nothing runs without it). Run in Release on a quiet machine;
/// the workbook behind it is plain arrays, so that the numbers are the engine's own.
/// </summary>
public class SpeedTests
{
    /// <summary>One sheet of columns held in arrays.</summary>
    private sealed class Columns(int rows, int columns) : ICellSource
    {
        private readonly CellValue[,] _values = new CellValue[rows, columns];
        private readonly string?[,] _formulas = new string?[rows, columns];

        public void Put(int row, int column, double value) => _values[row, column] = CellValue.Of(value);
        public void Put(int row, int column, string text)
        {
            if (text.StartsWith('=')) _formulas[row, column] = text[1..];
            else _values[row, column] = CellValue.Of(text);
        }

        public int SheetIndex(string name) => name == "Sheet1" ? 0 : -1;
        public string SheetName(int sheet) => "Sheet1";
        public int SheetCount => 1;
        public CellValue Value(int sheet, int row, int column) => row < rows && column < columns ? _values[row, column] : default;

        public void ForEach(int sheet, CellRange range, CellVisitor visit)
        {
            int bottom = Math.Min(range.Bottom, rows - 1), right = Math.Min(range.Right, columns - 1);
            for (var r = range.Top; r <= bottom; r++)
                for (var c = range.Left; c <= right; c++)
                    if (!_values[r, c].IsEmpty) visit(r, c, _values[r, c]);
        }

        public CellRange? Used(int sheet) => new CellRange(0, 0, rows - 1, columns - 1);
        public string? DefinedName(string name, int fromSheet) => null;
        public TableInfo? TableByName(string name) => null;
        public bool IsRowHidden(int sheet, int row, bool onlyByFilter) => false;
        public string? Formula(int sheet, int row, int column) => row < rows && column < columns ? _formulas[row, column] : null;
        public void SetResult(int sheet, int row, int column, CellValue value) => _values[row, column] = value;
        public bool Date1904 => false;
        public string FormatNumber(double value, string format) => value.ToString();

        public void ForEachFormula(FormulaVisitor visit)
        {
            for (var r = 0; r < rows; r++)
                for (var c = 0; c < columns; c++)
                    if (_formulas[r, c] is { } f) visit(0, r, c, f);
        }
    }

    private static readonly string? Folder = Environment.GetEnvironmentVariable("FORMULA_SPEED");

    private static double Time(Action what)
    {
        var watch = Stopwatch.StartNew();
        what();
        return watch.Elapsed.TotalMilliseconds;
    }

    [Fact]
    public void Measure()
    {
        if (Folder is null) return;
        const int n = 100_000;
        var report = new List<string>();

        void Case(string name, int columns, Action<Columns> fill, int row, int column)
        {
            double build = double.MaxValue, first = double.MaxValue, edit = double.MaxValue, full = double.MaxValue, memory = 0;
            var formulas = 0;
            for (var round = 0; round < 5; round++)
            {
                var book = new Columns(n, columns);
                fill(book);
                new CalcEngine(book).RecalculateAll();
                GC.Collect();
                var before = GC.GetTotalMemory(true);
                var engine = new CalcEngine(book);
                build = Math.Min(build, Time(() => engine.CellChanged(0, row, column)));
                first = Math.Min(first, Time(() => engine.Recalculate()));
                engine.Trim();
                memory = GC.GetTotalMemory(true) - before;
                for (var i = 0; i < 5; i++)
                {
                    book.Put(row, column, i + 0.5);
                    edit = Math.Min(edit, Time(() => { engine.CellChanged(0, row, column); engine.Recalculate(); }));
                }
                full = Math.Min(full, Time(() => engine.RecalculateAll()));
                formulas = engine.FormulaCount;
                GC.KeepAlive(engine);
            }
            report.Add($"{name}: {formulas} formulas; graph {build:0.0} ms, first calculation {first:0.0} ms, later edit {edit:0.00} ms, everything {full:0.0} ms, {memory / formulas:0} bytes per formula");
        }

        Case("One simple formula per row", 6, b => { for (var i = 0; i < n; i++) { b.Put(i, 0, i); b.Put(i, 1, $"=A{i + 1}*1.23+$F$1"); } }, 500, 0);
        Case("Four kinds per row", 6, b =>
        {
            for (var i = 0; i < n / 4; i++)
            {
                b.Put(i, 0, i % 97);
                b.Put(i, 1, $"=IF(A{i + 1}>50,A{i + 1}*2,\"low\")");
                b.Put(i, 2, $"=ROUND(A{i + 1}/7,2)");
                b.Put(i, 3, $"=SUM(A{i + 1}:C{i + 1})");
                b.Put(i, 4, $"=C{i + 1}&\"-\"&D{i + 1}");
            }
        }, 500, 0);
        Case("A chain down the column", 3, b => { b.Put(0, 1, 1.0); for (var i = 1; i < n; i++) { b.Put(i, 0, 1.0); b.Put(i, 1, $"=B{i}+A{i + 1}"); } }, n - 10, 0);
        Case("Running totals SUM($A$1:An)", 3, b => { for (var i = 0; i < n; i++) { b.Put(i, 0, i * 0.5); b.Put(i, 1, $"=SUM($A$1:A{i + 1})"); } }, n - 10, 0);
        Case("Everything reads one cell", 3, b => { for (var i = 0; i < n; i++) { b.Put(i, 0, i); b.Put(i, 1, $"=A{i + 1}*$C$1"); } }, 500, 0);

        var data = new Columns(n, 8);
        for (var i = 0; i < n; i++)
        {
            data.Put(i, 0, (double)i);
            data.Put(i, 1, i % 1000 + 0.25);
            data.Put(i, 2, "item " + i % 5000);
        }
        var alone = new CalcEngine(data);
        foreach (var f in (string[])["SUM(A1:A100000)", "SUMIFS(B1:B100000,A1:A100000,\">500\",C1:C100000,\"item 7\")", "COUNTIF(C1:C100000,\"item 7\")", "XLOOKUP(\"item 4999\",C1:C100000,A1:A100000)", "VLOOKUP(99999,A1:C100000,2,FALSE)",
            "XLOOKUP(99999,A1:A100000,B1:B100000,,0,2)", "SUMPRODUCT((A1:A100000>5)*B1:B100000)", "SUM(SORT(B1:B100000))", "ROWS(UNIQUE(C1:C100000))"])
        {
            var best = double.MaxValue;
            var result = CellValue.Empty;
            for (var i = 0; i < 7; i++)
            {
                alone.Trim();
                best = Math.Min(best, Time(() => result = alone.Evaluate(f, 0, 0, 7, true)));
            }
            report.Add($"{f} = {result}: {best:0.0} ms");
        }

        foreach (var f in (string[])["=XLOOKUP(C{0},C$1:C$100000,A$1:A$100000)", "=VLOOKUP(A{0},A$1:B$100000,2,FALSE)", "=SUMIFS(B$1:B$100000,C$1:C$100000,C{0})", "=COUNTIF(C$1:C$100000,C{0})", "=MATCH(A{0},A$1:A$100000)"])
        {
            const int many = 2000;
            for (var i = 0; i < many; i++) data.Put(i, 5, string.Format(f, i * 40 + 1));
            var engine = new CalcEngine(data);
            engine.Invalidate();
            report.Add($"{many} times {f}: {Time(() => engine.Recalculate()):0} ms, again {Time(() => engine.RecalculateAll()):0} ms");
        }
        File.WriteAllLines(Path.Combine(Folder, "formula-speed.txt"), report);
    }
}
