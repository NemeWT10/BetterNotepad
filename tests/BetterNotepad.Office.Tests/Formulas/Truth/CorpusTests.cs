using System.Text.Json;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Office.Tests.Formulas;

/// <summary>
/// Whole workbooks computed by Excel (its export of every cell, "cells.json") computed again: with FORMULA_CORPUS set to the folder of
/// the exports. Workbooks with names or tables need those too, which the export does not hold; such formulas are skipped.
/// </summary>
public class CorpusTests
{
    private static readonly string? Corpus = Environment.GetEnvironmentVariable("FORMULA_CORPUS");

    [Fact]
    public void SameResultsAsExcel()
    {
        if (Corpus is null) return;
        var report = new List<string>();
        var known = TruthCases.Known();
        var unknown = 0;
        int total = 0, equal = 0;
        foreach (var file in Directory.GetFiles(Corpus, "cells.json", SearchOption.AllDirectories).Order())
        {
            using var doc = JsonDocument.Parse(File.ReadAllBytes(file));
            var sheets = doc.RootElement.GetProperty("sheets").EnumerateArray().ToList();
            var book = new FakeWorkbook([.. sheets.Select(s => s.GetProperty("name").GetString()!)]);
            // Old formats and protected files are the same workbooks again.
            if (!Side(file, book, out var arrays)) continue;
            for (var s = 0; s < sheets.Count; s++)
                foreach (var r in sheets[s].GetProperty("rows").EnumerateArray())
                    if (r.GetProperty("hidden").GetBoolean()) book.Filtered.Add((s, r.GetProperty("r").GetInt32() - 1));
            var formulas = new List<(int Sheet, int Row, int Column, string Formula, CellValue Value, string Polish)>();
            for (var s = 0; s < sheets.Count; s++)
                foreach (var c in sheets[s].GetProperty("cells").EnumerateArray())
                {
                    int row = c.GetProperty("r").GetInt32() - 1, column = c.GetProperty("c").GetInt32() - 1;
                    var cell = book.At(s, row, column);
                    cell.Value = TruthWorkbook.Value(c);
                    if (c.TryGetProperty("formula", out var f)) formulas.Add((s, row, column, f.GetString()![1..], cell.Value, c.TryGetProperty("formulaLocal", out var l) ? l.GetString()! : ""));
                }
            if (formulas.Count == 0) continue;
            var name = Path.GetFileName(Path.GetDirectoryName(file))!;
            var engine = new CalcEngine(book, CaseRunner.Options);
            // Each one with Excel's own values around it, so that one difference is one line and not a chain of them.
            foreach (var (sheet, row, column, formula, expected, polish) in formulas)
            {
                if (book.At(sheet, row, column).Formula is not null) continue;
                total++;
                var area = arrays.FindIndex(a => a.Sheet == sheet && a.Range.Contains(row, column)) is >= 0 and var i ? arrays[i].Range : new CellRange(row, column, row, column);
                var value = Skip(() => engine.Evaluate(formula, sheet, area.Top, area.Left, arrays.Exists(a => a.Sheet == sheet && a.Range.Contains(row, column))));
                var one = Evaluator.Element(value, row - area.Top, column - area.Left);
                var actual = CaseRunner.Show(one.IsEmpty ? CellValue.Of(0.0) : one);
                if (CaseRunner.Matches(CaseRunner.Show(expected), actual)) equal++;
                else
                {
                    // TEXT with codes a Polish Excel does not understand is read as meant.
                    if (!known.Contains(formula) && !formula.StartsWith("TEXT(", StringComparison.Ordinal)) unknown++;
                    report.Add($"{name}\t{sheets[sheet].GetProperty("name").GetString()}!{new CellRef(row, column)}\t{formula}\t{actual}\t{CaseRunner.Show(expected)}");
                }
                if (polish.Length > 1 && Skip2(() => FormulaText.ToDisplay(formula, FormulaLocale.PolishDefault)) is var mine && mine != polish[1..]) report.Add($"{name}\tPolish\t{mine}\t{polish[1..]}");
            }
        }
        report.Insert(0, $"{equal} of {total} equal");
        File.WriteAllLines(Path.Combine(Environment.GetEnvironmentVariable("FORMULA_TRUTH") ?? Corpus, "differences-corpus.txt"), report.Select(TruthWorkbook.Escape).Select(l => l.Replace("\\t", "\t")));
        Assert.True(unknown == 0, $"{report[0]}, {unknown} new differences");

        static CellValue Skip(Func<CellValue> f)
        {
            try { return f(); }
            catch (Exception e) when (e is not OutOfMemoryException) { return CellValue.Of(e.GetType().Name); }
        }

        static string Skip2(Func<string> f)
        {
            try { return f(); }
            catch (Exception e) when (e is not OutOfMemoryException) { return e.GetType().Name; }
        }
    }

    /// <summary>Names and tables of the workbook itself, read from the package next to the exports.</summary>
    private static bool Side(string export, FakeWorkbook book, out List<(int Sheet, CellRange Range)> arrays)
    {
        arrays = [];
        var name = Path.GetFileName(Path.GetDirectoryName(export))!;
        var file = Path.Combine(Corpus!, "..", "xlsx", name + ".xlsx");
        if (!File.Exists(file)) return false;
        using var zip = System.IO.Compression.ZipFile.OpenRead(file);
        var ns = System.Xml.Linq.XNamespace.Get("http://schemas.openxmlformats.org/spreadsheetml/2006/main");
        var workbook = Load("xl/workbook.xml")!;
        foreach (var n in workbook.Descendants(ns + "definedName")) book.Names.TryAdd((string)n.Attribute("name")!, n.Value);
        book.Date1904 = (string?)workbook.Descendants(ns + "workbookPr").FirstOrDefault()?.Attribute("date1904") is "1" or "true";
        for (var i = 0; i < book.Sheets.Count && Load($"xl/worksheets/sheet{i + 1}.xml") is { } sheet; i++)
            arrays.AddRange(sheet.Descendants(ns + "f").Where(f => (string?)f.Attribute("t") == "array").Select(f => (i, CellRange.Parse((string)f.Attribute("ref")!)!.Value)).ToList());
        var number = 0;
        foreach (var entry in zip.Entries.Where(e => e.FullName.StartsWith("xl/worksheets/_rels/", StringComparison.Ordinal)))
        {
            var part = entry.Name[..^5];
            number = int.Parse(new string([.. part.Where(char.IsAsciiDigit)])) - 1;
            foreach (var r in Load(entry.FullName)!.Root!.Elements().Where(e => ((string)e.Attribute("Type")!).EndsWith("/table", StringComparison.Ordinal)))
            {
                var t = Load("xl/tables/" + ((string)r.Attribute("Target")!).Split('/')[^1])!.Root!;
                book.Tables.Add(new TableInfo((string)t.Attribute("displayName")!, number, CellRange.Parse((string)t.Attribute("ref")!)!.Value, [.. t.Descendants(ns + "tableColumn").Select(c => (string)c.Attribute("name")!)],
                    (string?)t.Attribute("headerRowCount") != "0", (string?)t.Attribute("totalsRowCount") is not (null or "0")));
            }
        }

        return true;

        System.Xml.Linq.XDocument? Load(string path)
        {
            if (zip.GetEntry(path) is not { } e) return null;
            using var s = e.Open();
            return System.Xml.Linq.XDocument.Load(s);
        }
    }
}
