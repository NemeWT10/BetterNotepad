using System.Collections.Concurrent;
using System.Runtime.CompilerServices;
using System.Text;

namespace BetterNotepad.Office.Tests.Pivots;

/// <summary>A test that needs the files Excel saved (their folder is not a part of the repository): without them it is shown as skipped.</summary>
public sealed class ExcelFactAttribute : FactAttribute
{
    public ExcelFactAttribute() => Skip = ExcelFiles.Missing;
}

/// <inheritdoc cref="ExcelFactAttribute"/>
public sealed class ExcelTheoryAttribute : TheoryAttribute
{
    public ExcelTheoryAttribute() => Skip = ExcelFiles.Missing;
}

/// <summary>Compares all files made by Excel; "known-differences.txt" names what is meant to differ or left open, with the reason.</summary>
internal static class ExcelFiles
{
    public static string? Missing { get; } = ExcelTruthTests.Folder is null ? "The workbooks saved by Excel are not here (folder BN_PIVOTS)." : null;

    private sealed record Known(string Test, string File, int Findings);

    private static readonly Lazy<Known[]> List = new(static () => [.. File.ReadLines(Path.Combine(Here(), "known-differences.txt")).Where(static l => l.Length > 0 && l[0] != '#' && !l.StartsWith("cases", StringComparison.Ordinal)).Select(static l => l.Split(" | ")).Select(static p => new Known(p[0], p[1], int.Parse(p[2])))]);

    private static string Here([CallerFilePath] string here = "") => Path.GetDirectoryName(here)!;

    /// <summary>The workbooks of all batches the list of known differences knows.</summary>
    public static IEnumerable<string> All { get; } = Missing is not null ? [] : [.. File.ReadLines(Path.Combine(Here(), "known-differences.txt")).First().Split(" | ")[1].Split(' ')
        .Select(static c => Path.Combine(ExcelTruthTests.Folder!, c)).Where(Directory.Exists).SelectMany(static d => Directory.EnumerateFiles(d, "*.xlsx")).Order(StringComparer.Ordinal)];

    public delegate List<string> Comparison(string file, ref int cells);

    /// <summary>Every file, some at a time. Fails on what is not in the list, and on lines of the list that are out of date.</summary>
    public static void Compare(string test, Comparison compare)
    {
        var folder = ExcelTruthTests.Folder!;
        var only = Environment.GetEnvironmentVariable("BN_PIVOT_ONLY")?.Split(',');
        var take = int.TryParse(Environment.GetEnvironmentVariable("BN_PIVOT_TAKE"), out var n) ? n : 6;
        var bad = new ConcurrentDictionary<string, string>();
        int good = 0, known = 0, cells = 0;
        Parallel.ForEach(All, new ParallelOptions { MaxDegreeOfParallelism = 4 }, file =>
        {
            var name = Path.GetRelativePath(folder, file);
            if (only is not null && !only.Any(o => name.Contains(o, StringComparison.OrdinalIgnoreCase))) return;
            var count = 0;
            var findings = compare(file, ref count);
            Interlocked.Add(ref cells, count);
            var meant = List.Value.FirstOrDefault(k => k.Test == test && System.IO.Enumeration.FileSystemName.MatchesSimpleExpression(k.File.Replace("\\", "\\\\"), name))?.Findings ?? 0;
            if (findings.Count == meant) Interlocked.Increment(ref meant == 0 ? ref good : ref known);
            else bad[name] = $"== {name}: {findings.Count}{(meant > 0 ? $", known {meant}" : "")}: {string.Join(' ', findings.GroupBy(static f => f.Split([' ', ':'])[0]).Select(static g => g.Key + "=" + g.Count()))}\n{string.Concat(findings.Take(take).Select(static f => "   " + f + "\n"))}";
        });
        var report = $"{good} good, {known} with known differences, {bad.Count} with others, {cells} cells\n" + string.Concat(bad.OrderBy(static b => b.Key, StringComparer.Ordinal).Select(static b => b.Value));
        File.WriteAllText(Path.Combine(ExcelTruthTests.Output, "truth.txt"), report);
        Assert.True(bad.IsEmpty, report);
    }
}
