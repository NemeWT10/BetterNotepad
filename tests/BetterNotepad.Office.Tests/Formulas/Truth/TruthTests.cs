using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Office.Tests.Formulas;

/// <summary>Every formula against what the real Excel computed for it.</summary>
public class TruthTests
{
    private static readonly string? Work = Environment.GetEnvironmentVariable("FORMULA_TRUTH");

    private static IEnumerable<(List<TruthCase> Cases, int Index)> Parts(List<TruthCase> all) => TruthCases.Again(all).Chunk(TruthCases.PartSize).Select((p, i) => (p.ToList(), i));

    /// <summary>With FORMULA_TRUTH set to a folder and FORMULA_TRUTH_WRITE to anything: writes the workbooks Excel has to compute.</summary>
    [Fact]
    public void WriteWorkbooks()
    {
        if (Work is null || Environment.GetEnvironmentVariable("FORMULA_TRUTH_WRITE") is null) return;
        TruthWorkbook.Write(Path.Combine(Work, "formulas-written.xlsx"), TruthCases.Written(), true);
        TruthWorkbook.Write(Path.Combine(Work, "formulas-single.xlsx"), TruthCases.Written(), false);
        // In one workbook of that many array formulas Excel shows results before the spills are placed.
        foreach (var (part, i) in Parts(TruthCases.Varied())) TruthWorkbook.Write(Path.Combine(Work, $"formulas-varied{i}.xlsx"), part, true);
    }

    /// <summary>With FORMULA_TRUTH and FORMULA_TRUTH_READ set: takes over the results from "formulas-…\cells.json" next to the workbooks.</summary>
    [Fact]
    public void ReadResults()
    {
        if (Work is null || Environment.GetEnvironmentVariable("FORMULA_TRUTH_READ") is null) return;
        foreach (var set in (string[])["written", "single", "varied"])
            if (Path.Combine(Work, "formulas-" + set + (set == "varied" ? "0" : ""), "cells.json") is var json && File.Exists(json))
            {
                var lines = set != "varied" ? TruthWorkbook.Read(json, TruthCases.Written())
                    : [.. Parts(TruthCases.Varied()).Where(p => File.Exists(Path.Combine(Work, $"formulas-varied{p.Index}", "cells.json"))).SelectMany(p => TruthWorkbook.Read(Path.Combine(Work, $"formulas-varied{p.Index}", "cells.json"), p.Cases))];
                File.WriteAllLines(Path.Combine(Work, $"excel-{set}.txt"), lines);
                // All of the varied ones would be megabytes: a part of them stays with the tests.
                File.WriteAllText(Path.Combine(TruthCases.Folder(), $"excel-{set}.txt"), string.Join('\n', lines.Where((_, i) => set != "varied" || i % 5 == 0)) + "\n");
            }
    }

    /// <summary>Excel stops these iterations early: XIRR of a clean 10 % is 0.0999999940.</summary>
    private static double Approximated(string formula) => formula.Split('(')[0] is "XIRR" or "RATE" or "IRR" or "YIELD" or "ODDFYIELD" ? 1e-7 : 1e-9;

    [Theory]
    [InlineData("written")]
    [InlineData("single")]
    [InlineData("varied")]
    public void SameResultsAsExcel(string set)
    {
        var failures = new List<string>();
        var known = TruthCases.Known();
        var differences = new List<string>();
        var engine = new CalcEngine(CaseRunner.Workbook(), CaseRunner.Options);
        foreach (var t in TruthCases.Recorded(set, Work))
        {
            if (t.Formula[0] == '~') continue;
            var actual = TruthWorkbook.Escape(CaseRunner.Compute(engine, t.Formula, t.At, set != "single"));
            if (!CaseRunner.Matches(t.Result, actual, Approximated(t.Formula))) 
            {
                differences.Add($"{t.At}\t{t.Formula}\t{actual}\t{t.Result}");
                if (!known.Contains(t.Formula)) failures.Add($"{t.Formula} => {actual}, Excel {t.Result}");
            }
        }
        if (Work is not null) File.WriteAllLines(Path.Combine(Work, $"differences-{set}.txt"), differences);
        Assert.True(failures.Count == 0, $"{failures.Count} differ:\n" + string.Join('\n', failures.Take(100)));
    }
}
