using System.IO.Compression;
using System.Text;
using BetterNotepad.Sheet;

namespace BetterNotepad.Office.Tests.Formulas;

/// <summary>Whole workbooks, changed step by step: every cell as in Excel after every step.</summary>
public class BookTests
{
    private static readonly string? Work = Asked.Work is null ? null : Path.Combine(Asked.Work, "books");

    public static TheoryData<string> Names() => [.. BookScript.All().Select(b => b.Name)];

    /// <summary>With FORMULA_ASK_WRITE set to "books" (or "books:name,name"): the workbooks and the job for the script that asks Excel.</summary>
    [Fact]
    public void WriteBooks()
    {
        if (Work is null || Environment.GetEnvironmentVariable("FORMULA_ASK_WRITE") is not { } which || !which.StartsWith("books")) return;
        Directory.CreateDirectory(Work);
        var job = new List<string>();
        foreach (var b in BookScript.All().Where(b => which == "books" || which[6..].Split(',').Contains(b.Name)))
        {
            File.WriteAllBytes(Path.Combine(Work, b.Name + ".xlsx"), b.Bytes());
            job.AddRange(b.Job(Work));
        }
        File.WriteAllLines(Path.Combine(Work, "job.txt"), job);
    }

    /// <summary>With FORMULA_ASK_KEEP set: the answers become the ones the tests keep.</summary>
    [Fact]
    public void KeepAnswers()
    {
        if (Work is null || Environment.GetEnvironmentVariable("FORMULA_ASK_KEEP") is null) return;
        foreach (var b in BookScript.All())
        {
            var files = Enumerable.Range(0, b.Steps.Count + 1).Select(i => Path.Combine(Work, $"{b.Name}.{i}.txt")).ToList();
            if (!files.TrueForAll(File.Exists)) continue;
            using var to = new BrotliStream(File.Create(Path.Combine(BookScript.Folder(), b.Name + ".answers.txt.br")), CompressionLevel.SmallestSize);
            to.Write(Encoding.UTF8.GetBytes(string.Join("\f", files.Select(File.ReadAllText))));
        }
    }

    private static List<string[]> Answers(BookScript b)
    {
        if (Work is not null && File.Exists(Path.Combine(Work, b.Name + ".0.txt"))) return [.. Enumerable.Range(0, b.Steps.Count + 1).Select(i => Path.Combine(Work, $"{b.Name}.{i}.txt")).Where(File.Exists).Select(File.ReadAllLines)];
        var kept = Path.Combine(BookScript.Folder(), b.Name + ".answers.txt.br");
        if (!File.Exists(kept)) return [];
        using var reader = new StreamReader(new BrotliStream(File.OpenRead(kept), CompressionMode.Decompress));
        return [.. reader.ReadToEnd().Split('\f').Select(t => t.Split('\n'))];
    }

    [Theory]
    [MemberData(nameof(Names))]
    public void EveryCellAsInExcel(string name)
    {
        var b = new BookScript(Path.Combine(BookScript.Folder(), name + ".book"));
        var answers = Answers(b);
        using var w = b.Open();
        w.FileName = name + ".xlsx";
        w.Editor.RecalculateAll();
        var report = new List<string>();
        var compared = 0;
        for (var i = 0; i < answers.Count; i++)
        {
            try
            {
                if (i > 0)
                    foreach (var c in b.Steps[i - 1].Commands) BookScript.Do(w, null, c);
            }
            catch (SheetEditException e)
            {
                report.Add($"{i} ({b.Steps[i - 1].Title}) is refused: {e.Message}");
                break;
            }
            Compare(i, i == 0 ? "at the start" : b.Steps[i - 1].Title);
        }
        // Computed from nothing the workbook is the same as after all the changes.
        var before = BookScript.Cells(w);
        w.Recalculator.Reset();
        w.Editor.RecalculateAll();
        foreach (var (at, v) in BookScript.Cells(w))
            if (!w.ManualCalculation && before.GetValueOrDefault(at) != v) report.Add($"{at} is {before.GetValueOrDefault(at)}, all computed again {v}");
        if (Work is not null) File.WriteAllLines(Path.Combine(Work, name + ".report.txt"), report.Prepend($"{compared} cells compared in {answers.Count} states, {report.Count} differ"));
        Assert.True(report.Count == 0, $"{report.Count} of {compared} differ:\n" + string.Join('\n', report.Take(40)));

        void Compare(int step, string title)
        {
            var expected = BookScript.Read(answers[step]);
            var actual = BookScript.Cells(w);
            foreach (var at in expected.Keys.Union(actual.Keys))
            {
                compared++;
                string x = expected.GetValueOrDefault(at, ""), y = actual.GetValueOrDefault(at, "");
                if (x == y || Asked.Matches(x, y) || b.Near.Contains(at) && CaseRunner.Matches(x, y, 1e-7)) continue;
                var cut = at.LastIndexOf('!');
                var cell = CellRef.Parse(at[(cut + 1)..])!.Value;
                report.Add($"{step} ({title}) {at}: {y}, Excel {x}   ={w.Sheet(at[..cut])?.Formula(cell.Row, cell.Column)}");
            }
        }
    }
}
