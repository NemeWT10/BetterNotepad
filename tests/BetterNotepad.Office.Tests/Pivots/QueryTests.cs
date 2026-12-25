using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Editing;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Pivots;

namespace BetterNotepad.Office.Tests.Pivots;

/// <summary>GETPIVOTDATA: its results in Excel's files, and the formula offered for every value of every report.</summary>
public class QueryTests
{
    [ExcelFact]
    public void Results_are_those_of_Excel()
    {
        var folder = ExcelTruthTests.Folder!;
        var wrong = new List<string>();
        var count = 0;
        foreach (var file in ExcelFiles.All.Where(f => f.Contains("getpivot")).Order(StringComparer.Ordinal))
        {
            using var w = Sheet.SheetCorpus.Open(file);
            foreach (var x in w.Sheets) x.EnsureLoaded();
            var s = w.Sheet("Formuły")!;
            for (var row = 0; row < 60; row++)
            {
                if (s.Formula(row, 0) is not { } f || !f.Contains("GETPIVOTDATA", StringComparison.Ordinal)) continue;
                count++;
                var ours = new EngineRecalculator(w).Evaluate(f, s.Index, new CellRef(row, 0), new CellRef(row, 0));
                string a = ExcelTruthTests.Show(s, row, 0), b = ours.ToString()!;
                if (!Equal(s.Value(row, 0), ours)) wrong.Add($"{Path.GetFileName(file)} {row + 1} {f}: {a} | ours {b}");
            }
        }
        Assert.True(wrong.Count == 0, $"{wrong.Count} of {count}\n" + string.Join('\n', wrong.Take(60)));
    }

    private static bool Equal(CellValue a, CellValue b) => a.Kind == ValueKind.Number && b.Kind == ValueKind.Number ? Math.Abs(a.Number - b.Number) <= 1e-9 * Math.Max(1, Math.Abs(a.Number)) : a.Equals(b) || (a.IsEmpty || a is { Kind: ValueKind.Number, Number: 0 }) && (b.IsEmpty || b is { Kind: ValueKind.Number, Number: 0 });

    [ExcelFact]
    public void The_offered_formula_gives_the_value_of_its_cell()
    {
        var folder = ExcelTruthTests.Folder!;
        var wrong = new List<string>();
        int count = 0, none = 0;
        foreach (var file in ExcelFiles.All.Where(f => !f.Contains(@"\big\") && !f.Contains(@"\growing\")))
        {
            using var w = Sheet.SheetCorpus.Open(file);
            foreach (var x in w.Sheets) x.EnsureLoaded();
            var engine = new EngineRecalculator(w);
            foreach (var s in w.Sheets)
                foreach (var p in (IEnumerable<PivotArea>)s.Pivots)
                    for (var row = p.Range.Top; row <= p.Range.Bottom; row += 3)
                        for (var column = p.Range.Left; column <= p.Range.Right; column++)
                        {
                            if (w.PivotFormula(s, row, column, s) is not { } text)
                            {
                                if (s.PivotCellAt(row, column)?.Kind == PivotCellKind.Value && !s.Value(row, column).IsEmpty)
                                {
                                    none++;
                                    var c = s.PivotCellAt(row, column)!;
                                    if (c.Row!.Function is null && c.Column!.Function is null) wrong.Add($"{Path.GetRelativePath(folder, file)} {new CellRef(row, column)} none: {c.Row.Kind} {string.Join(' ', (IEnumerable<PivotCoordinate>)c.Row.Items)} / {c.Column.Kind} {string.Join(' ', (IEnumerable<PivotCoordinate>)c.Column.Items)}");
                                }
                                continue;
                            }
                            count++;
                            var file2 = FormulaText.ToFile(text, w.FormulaLocale, null, _ => false);
                            var ours = engine.Evaluate(file2, s.Index, new CellRef(500, 100), new CellRef(500, 100));
                            if (!Equal(s.Value(row, column), ours)) wrong.Add($"{Path.GetRelativePath(folder, file)} {new CellRef(row, column)} {text}: {s.Value(row, column)} | {ours}");
                        }
        }
        Assert.True(wrong.Count == 0, $"{wrong.Count} of {count}, {none} without\n" + string.Join('\n', wrong.Take(30)));
    }
}
