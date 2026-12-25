using System.Runtime.CompilerServices;
using BetterNotepad.Office.Tests.Grid;

namespace BetterNotepad.Office.Tests.Sheet.Behaviour;

/// <summary>
/// Long sequences of what people do with a workbook, compared with Excel after every step. "Truth\*.txt" were recorded with Excel;
/// "known-differences.txt" names what is meant to be otherwise, with the reason.
/// </summary>
public class BehaviourTests
{
    private static string Folder([CallerFilePath] string here = "") => Path.Combine(Path.GetDirectoryName(here)!, "Truth");

    public static TheoryData<string> Files => [.. Directory.EnumerateFiles(Folder(), "*.txt").Select(static f => Path.GetFileNameWithoutExtension(f)).Where(static f => f is not ("known-differences" or "goalseek")).Order(StringComparer.Ordinal)];

    private static string Timeless(string state) => string.Join('\n', state.Split('\n').Where(static l => !l.EndsWith("=NOW()", StringComparison.Ordinal)));

    private static void Fine(string? problem) => Assert.True(problem is null, problem);

    private sealed record Meant(string File, string Step, string Place);

    /// <summary>"file | step | place | reason"; "*" stands for any text. The place "format" is a formula that only takes a format where Excel shows it as General.</summary>
    private static readonly Lazy<Meant[]> Known = new(static () => [.. File.ReadLines(Path.Combine(Folder(), "known-differences.txt")).Where(static l => l.Length > 0 && l[0] != '#').Select(static l => l.Split(" | ")).Select(static p => new Meant(p[0], p[1], p[2]))]);

    private static bool IsKnown(Difference d) => Known.Value.Any(k => Fits(k.File, d.File) && Fits(k.Step, d.Step.Replace('\t', ' ')) && (k.Place == "format" ? OnlyFormat(d) : Fits(k.Place, d.Place)));

    private static bool Fits(string pattern, string text) => System.IO.Enumeration.FileSystemName.MatchesSimpleExpression(pattern.Replace("\\", "\\\\"), text);

    private static bool OnlyFormat(Difference d)
    {
        int a = d.Excel.IndexOf(" [General]", StringComparison.Ordinal), b = d.Ours.IndexOf(" [", StringComparison.Ordinal);
        return a > 0 && b > 0 && d.Excel[0] == '=' && StepRunner.Same(d.Excel[..a], d.Ours[..b]);
    }

    [Theory]
    [MemberData(nameof(Files))]
    public void As_in_Excel(string file) => GridHarness.OnUi(() =>
    {
        using var r = new StepRunner(file, english: file.EndsWith("-en", StringComparison.Ordinal));
        var all = r.Run(File.ReadLines(Path.Combine(Folder(), file + ".txt"))).Where(static d => !IsKnown(d)).ToArray();
        Directory.CreateDirectory(Path.Combine(GridHarness.Output, "..", "behaviour"));
        File.WriteAllText(Path.Combine(GridHarness.Output, "..", "behaviour", file + ".txt"), string.Join("\n", all.Select(static d => d.ToString())));
        var last = WorkbookState.Of(r.Book);
        var file1 = r.Book.ToBytes();
        File.WriteAllBytes(Path.Combine(GridHarness.Output, "..", "behaviour", file + ".xlsx"), file1);
        Fine(WorkbookState.Reopened(r.Book, last, "saved"));
        // everything taken back gives the empty workbook, and done again the same as before
        var steps = r.Book.Editor.UndoDepth;
        while (r.Book.Editor.CanUndo) r.Book.Editor.Undo();
        using (var fresh = new StepRunner(file, english: file.EndsWith("-en", StringComparison.Ordinal)))
        {
            while (fresh.Book.Editor.CanUndo) fresh.Book.Editor.Undo();
            Fine(WorkbookState.Differs(WorkbookState.Of(fresh.Book), WorkbookState.Of(r.Book), "undone"));
        }
        for (var i = 0; i < steps; i++) r.Book.Editor.Redo();
        Fine(WorkbookState.Differs(Timeless(last), Timeless(WorkbookState.Of(r.Book)), "redone"));
        Assert.True(all.Length == 0, $"{all.Length} differences:\n" + string.Join("\n", all.Take(12)));
    });
}
