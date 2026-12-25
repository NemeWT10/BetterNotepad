using System.IO.Compression;
using System.Text;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Office.Tests.Formulas;

/// <summary>
/// Many thousand formulas entered into the real Excel, with what it answered ("asked-…​.txt.br": formula, result). With FORMULA_ASK set to
/// a folder the questions are written there (<see cref="AskedTests.WriteQuestions"/>) and its answers are read instead of the kept ones.
/// </summary>
internal static class Asked
{
    /// <summary>Every formula has a block of cells of its own on the sheet "F", so that it can spill.</summary>
    public const int BlockRows = 11, BlockColumns = 8, Down = 100, PartSize = 10000;

    public static readonly string? Work = Environment.GetEnvironmentVariable("FORMULA_ASK");

    public static string Folder([System.Runtime.CompilerServices.CallerFilePath] string here = "") => Path.GetDirectoryName(here)!;

    /// <summary>Where the n-th question stands; formulas of old files (one value, no spill) are packed next to the data's rows, so that ranges meet them.</summary>
    public static CellRef At(int n, bool dynamic) => dynamic ? new CellRef(n % PartSize % Down * BlockRows, n % PartSize / Down * BlockColumns) : new CellRef(n % PartSize % 12, n % PartSize / 12);

    /// <summary>The formulas written by hand, "asked.txt"; lines with "##" are left out, "<kind>" stands for every choice of a pool.</summary>
    public static List<string> Written() => [.. File.ReadLines(Path.Combine(Folder(), "asked.txt")).Where(l => l.Length > 0 && !l.StartsWith("##")).SelectMany(AskedCalls.Expand).Distinct()];

    public static List<string> Questions(string set) => set switch
    {
        "written" => Written(),
        "written-old" => Written(),
        "made" => AskedCalls.Make(28, 1),
        _ => [.. AskedCalls.Make(28, 1).Where((_, i) => i % 6 == 0)],
    };

    public static bool IsDynamic(string set) => !set.EndsWith("-old");

    public static List<(string Formula, string Result)> Answers(string set)
    {
        IEnumerable<string> lines;
        if (Work is not null && Directory.GetFiles(Work, $"answers-{set}-?.txt") is { Length: > 0 } files) lines = files.Order(StringComparer.Ordinal).SelectMany(File.ReadLines).Select(l => l[(l.IndexOf('\t') + 1)..]);
        else
        {
            var path = Path.Combine(Folder(), $"asked-{set}.txt.br");
            if (!File.Exists(path)) return [];
            using var reader = new StreamReader(new BrotliStream(File.OpenRead(path), CompressionMode.Decompress));
            lines = reader.ReadToEnd().Split('\n', StringSplitOptions.RemoveEmptyEntries);
        }
        return [.. lines.Select(l => l.Split('\t')).Select(f => (f[0], f[1]))];
    }

    /// <summary>As the script that asks writes texts: one line each, half an emoji and control characters by number.</summary>
    public static string Escape(string s)
    {
        s = TruthWorkbook.Escape(s);
        for (var i = 0; i < s.Length; i++)
            if (s[i] < 32 || s[i] is '\uFFFE' or '\uFFFF') s = s[..i] + $"\\u{(int)s[i]:X4}" + s[(i + 1)..];
        return s;
    }

    /// <summary>The same to 13 digits.</summary>
    public static bool Matches(string expected, string actual)
    {
        if (expected == actual) return true;
        if (expected.Length == 0 || actual.Length == 0 || expected[0] == '"' || expected[0] != '{' != (actual[0] != '{')) return false;
        if (expected[0] != '{') return Close(expected, actual);
        var e = expected.Split(',', ';', '{', '}');
        var a = actual.Split(',', ';', '{', '}');
        return e.Length == a.Length && string.Concat(expected.Where(c => c is ',' or ';')) == string.Concat(actual.Where(c => c is ',' or ';')) && e.Zip(a).All(p => p.First == p.Second || Close(p.First, p.Second));

        static bool Close(string e, string a) => double.TryParse(e, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var x)
            && double.TryParse(a, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var y) && Math.Abs(x - y) <= 1e-13 * Math.Max(Math.Abs(x), Math.Abs(y));
    }

    public static void Keep(string set)
    {
        using var to = new BrotliStream(File.Create(Path.Combine(Folder(), $"asked-{set}.txt.br")), CompressionLevel.SmallestSize);
        to.Write(Encoding.UTF8.GetBytes(string.Join('\n', Answers(set).Select(a => a.Formula + "\t" + a.Result)) + "\n"));
    }
}

/// <summary>What the engine gives for the asked formulas against what Excel gave.</summary>
public class AskedTests
{
    public static readonly string[] Sets = ["written", "written-old", "made", "made-old"];

    /// <summary>With FORMULA_ASK_WRITE set: the workbook, the questions and the job for the script that asks Excel.</summary>
    [Fact]
    public void WriteQuestions()
    {
        if (Asked.Work is null || Environment.GetEnvironmentVariable("FORMULA_ASK_WRITE") is not { Length: > 0 } which) return;
        using (var w = AskedBook.Make()) File.WriteAllBytes(Path.Combine(Asked.Work, "base.xlsx"), w.ToBytes());
        var job = new List<string>();
        foreach (var set in Sets.Where(s => which == "all" || which.Split(',').Contains(s)))
        {
            // Answers to questions that stay the same are kept: asking takes long.
            var parts = Asked.Questions(set).Chunk(Asked.PartSize).ToArray();
            foreach (var (part, i) in parts.Select((p, i) => (p, i)))
            {
                string text = string.Join('\n', part.Select((f, n) => $"{Asked.At(n, Asked.IsDynamic(set))}\t{f}")), path = Path.Combine(Asked.Work, $"questions-{set}-{i}.txt");
                if (!File.Exists(path) || File.ReadAllText(path) != text) File.Delete(Path.Combine(Asked.Work, $"answers-{set}-{i}.txt"));
                File.WriteAllText(path, text);
                job.Add(string.Join('\t', "ask", Path.Combine(Asked.Work, "base.xlsx"), Path.Combine(Asked.Work, $"questions-{set}-{i}.txt"), Path.Combine(Asked.Work, $"answers-{set}-{i}.txt"), Asked.IsDynamic(set) ? "dynamic" : "single"));
            }
        }
        File.WriteAllLines(Path.Combine(Asked.Work, "job.txt"), job);
    }

    /// <summary>With FORMULA_SHOW set to a file of formulas: what the engine gives for them, next to it.</summary>
    [Fact]
    public void ShowOurs()
    {
        if (Environment.GetEnvironmentVariable("FORMULA_SHOW") is not { Length: > 0 } file) return;
        using var book = AskedBook.Open();
        var engine = new CalcEngine(book, CaseRunner.Options);
        File.WriteAllLines(file + ".ours", File.ReadLines(file).Select(f => f + "\t" + Compute(engine, book.SheetIndex("F"), f, new CellRef(0, 0), true, out _)));
    }

    /// <summary>With FORMULA_ASK_KEEP set: the answers become the ones the tests keep.</summary>
    [Fact]
    public void KeepAnswers()
    {
        if (Asked.Work is null || Environment.GetEnvironmentVariable("FORMULA_ASK_KEEP") is null) return;
        foreach (var set in Sets) Asked.Keep(set);
    }

    [Theory]
    [InlineData("written")]
    [InlineData("written-old")]
    [InlineData("made")]
    [InlineData("made-old")]
    public void SameAnswersAsExcel(string set)
    {
        var known = File.Exists(Path.Combine(Asked.Folder(), "differences.txt")) ? File.ReadLines(Path.Combine(Asked.Folder(), "differences.txt")).Select(l => l.Split('\t')[0]).ToHashSet() : [];
        using var book = AskedBook.Open();
        var engine = new CalcEngine(book, CaseRunner.Options);
        var sheet = book.SheetIndex("F");
        var dynamic = Asked.IsDynamic(set);
        var differences = new List<string>();
        var failures = new List<string>();
        int n = 0, compared = 0;
        foreach (var (formula, expected) in Asked.Answers(set))
        {
            var at = Asked.At(n++, dynamic);
            if (expected == "!refused") continue;
            compared++;
            var actual = Compute(engine, sheet, formula, at, dynamic, out var tooLarge);
            if (expected == "#SPILL!" && tooLarge || Asked.Matches(expected, actual)) continue;
            differences.Add($"{formula}\t{actual}\t{expected}");
            if (!known.Contains(formula)) failures.Add($"{formula} => {actual}, Excel {expected}");
        }
        if (Asked.Work is not null) File.WriteAllLines(Path.Combine(Asked.Work, $"differences-{set}.txt"), differences.Prepend($"## {compared} compared, {differences.Count} differ"));
        Assert.True(failures.Count == 0, $"{failures.Count} of {compared} differ:\n" + string.Join('\n', failures.Take(60)));
    }

    private static string Compute(CalcEngine engine, int sheet, string formula, CellRef at, bool dynamic, out bool tooLarge)
    {
        tooLarge = false;
        try
        {
            var v = engine.Evaluate(formula, sheet, at.Row, at.Column, dynamic);
            if (v.Kind != ValueKind.Array) return Asked.Escape(CaseRunner.Show(v));
            var a = (CellValue[,])v.Array.Clone();
            tooLarge = a.GetLength(0) > Asked.BlockRows || a.GetLength(1) > Asked.BlockColumns;
            for (var r = 0; r < a.GetLength(0); r++)
                for (var c = 0; c < a.GetLength(1); c++)
                    if (a[r, c].IsEmpty) a[r, c] = CellValue.Of(0.0);
            return Asked.Escape(CaseRunner.Show(CellValue.Of(a)));
        }
        catch (Exception e) when (e is not OutOfMemoryException) { return e.GetType().Name + ": " + e.Message; }
    }
}
