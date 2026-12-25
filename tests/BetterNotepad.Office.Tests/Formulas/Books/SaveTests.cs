using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Office.Tests.Formulas;

/// <summary>A workbook saved after one small change: for Excel nothing else may be different, no value, no digit and no formula.</summary>
public class SaveTests
{
    private static readonly string? Work = Asked.Work is null ? null : Path.Combine(Asked.Work, "saves");

    /// <summary>Folders with workbooks, separated by ";", in FORMULA_SAVES.</summary>
    private static IEnumerable<string> Files() => (Environment.GetEnvironmentVariable("FORMULA_SAVES") ?? "").Split(';', StringSplitOptions.RemoveEmptyEntries)
        .SelectMany(f => Directory.EnumerateFiles(f, "*.xls?")).Where(f => Path.GetExtension(f) is ".xlsx" or ".xlsm" && !Path.GetFileName(f).StartsWith('~')).Order(StringComparer.Ordinal);

    /// <summary>A cell far from everything gets a number.</summary>
    private static string? Change(Workbook w)
    {
        foreach (var s in w.Sheets)
        {
            var used = ((ICellSource)w).Used(s.Index);
            int row = Math.Min((used?.Bottom ?? 0) + 3, CellRef.MaxRows - 1), column = Math.Min((used?.Right ?? 0) + 3, CellRef.MaxColumns - 1);
            try
            {
                w.Editor.SetValue(s, row, column, CellValue.Of(12345.0));
                return $"{s.Name}!{new CellRef(row, column)}";
            }
            catch (SheetEditException) { } // protected
        }
        return null;
    }

    /// <summary>With FORMULA_ASK_WRITE=saves: every workbook as it was and as saved after the change, and the job that lets Excel read both.</summary>
    [Fact]
    public void WriteSaves()
    {
        if (Work is null || Environment.GetEnvironmentVariable("FORMULA_ASK_WRITE") != "saves") return;
        Directory.CreateDirectory(Work);
        var job = new List<string>();
        var changes = new List<string>();
        var n = 0;
        foreach (var file in Files())
        {
            var name = $"{n++:000}-{Path.GetFileNameWithoutExtension(file)}";
            try
            {
                using var w = Sheet.SheetCorpus.Open(file);
                foreach (var s in w.Sheets) w.LoadAsync(s).GetAwaiter().GetResult();
                var place = Change(w);
                var saved = Path.Combine(Work, name + ".xlsx");
                File.WriteAllBytes(saved, w.ToBytes());
                changes.Add($"{name}\t{place}\t{file}");
                foreach (var (path, to) in ((string, string)[])[(file, name + ".before.txt"), (saved, name + ".after.txt")]) job.AddRange([$"open\t{path}", $"dump\t{Path.Combine(Work, to)}\tformulas", "close"]);
            }
            catch (Exception e) { changes.Add($"{name}\t!{e.GetType().Name} {e.Message}\t{file}"); }
        }
        File.WriteAllLines(Path.Combine(Work, "changes.txt"), changes);
        File.WriteAllLines(Path.Combine(Work, "job.txt"), job);
    }

    /// <summary>What Excel read from both.</summary>
    [Fact]
    public void ExcelReadsTheSame()
    {
        if (Work is null || !File.Exists(Path.Combine(Work, "changes.txt"))) return;
        var report = new List<string>();
        int files = 0, cells = 0;
        foreach (var f in File.ReadLines(Path.Combine(Work, "changes.txt")).Select(l => l.Split('\t')))
        {
            string before = Path.Combine(Work, f[0] + ".before.txt"), after = Path.Combine(Work, f[0] + ".after.txt");
            if (f[1].StartsWith('!') || !File.Exists(before) || !File.Exists(after))
            {
                report.Add($"{f[0]}: {(f[1].StartsWith('!') ? f[1] : "not read by Excel")}");
                continue;
            }
            files++;
            Dictionary<string, string> x = Cells(before), y = Cells(after);
            y.Remove(f[1]);
            foreach (var at in x.Keys.Union(y.Keys))
            {
                cells++;
                string a = x.GetValueOrDefault(at, ""), b = y.GetValueOrDefault(at, "");
                if (a != b) report.Add($"{f[0]} {at}: {a.Replace('\t', ' ')} -> {b.Replace('\t', ' ')}");
            }
        }
        File.WriteAllLines(Path.Combine(Work, "report.txt"), report.Prepend($"{files} workbooks, {cells} cells, {report.Count} findings"));

        static Dictionary<string, string> Cells(string path)
        {
            var cells = new Dictionary<string, string>();
            var sheet = "";
            foreach (var l in File.ReadLines(path))
                if (l.StartsWith('[') && l.EndsWith(']') && !l.Contains('\t')) sheet = l[1..^1];
                else if (l.IndexOf('\t') is > 0 and var tab) cells[sheet + "!" + l[..tab]] = l[(tab + 1)..];
            return cells;
        }
    }

    public static TheoryData<string> Names() => BookTests.Names();

    /// <summary>The same with our own reader, for the workbooks that are there without Excel: also computing everything again changes nothing.</summary>
    [Theory]
    [MemberData(nameof(Names))]
    public void OnlyTheChangedCellIsDifferent(string name)
    {
        using var w = new BookScript(Path.Combine(BookScript.Folder(), name + ".book")).Open();
        w.Editor.RecalculateAll();
        var before = All(w);
        var place = Change(w)!;
        using var saved = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture);
        foreach (var s in saved.Sheets) saved.LoadAsync(s).GetAwaiter().GetResult();
        Compare();
        saved.Editor.RecalculateAll();
        Compare();

        void Compare()
        {
            var after = All(saved);
            after.Remove(place);
            foreach (var at in before.Keys.Union(after.Keys)) Assert.Equal((at, before.GetValueOrDefault(at)), (at, after.GetValueOrDefault(at)));
        }

        static Dictionary<string, (string Value, string? Formula)> All(Workbook w) => BookScript.Cells(w).ToDictionary(c => c.Key, c =>
        {
            var cut = c.Key.LastIndexOf('!');
            var cell = CellRef.Parse(c.Key[(cut + 1)..])!.Value;
            return (c.Value, w.Sheet(c.Key[..cut])!.Formula(cell.Row, cell.Column));
        });
    }
}
