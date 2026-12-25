using System.Text;
using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;

namespace BetterNotepad.Office.Tests.Sheet;

/// <summary>
/// Random edits on the test workbooks and on small made ones: undoing all of them gives the first state back, redoing the last one,
/// and what is saved reads back the same — also when saving happens in the middle.
/// </summary>
public class FuzzTests
{
    private static readonly int Rounds = int.TryParse(Environment.GetEnvironmentVariable("BN_FUZZ"), out var n) ? n : 3;

    public static IEnumerable<object[]> Sources =>
        SheetCorpus.Files.Where(f => new FileInfo(f).Length < 200_000).Select(f => new object[] { Path.GetFileName(f) }).Concat(Enumerable.Range(1, 6).Select(i => new object[] { "made " + i }));

    [Theory, MemberData(nameof(Sources))]
    public void Random_edits_undo_redo_and_save(string source)
    {
        if (Environment.GetEnvironmentVariable("BN_FUZZ_ONE") is { Length: > 0 } one && one.Split('|') is [var name, var only] && name != source) return;
        else only = Environment.GetEnvironmentVariable("BN_FUZZ_ONE")?.Split('|')[^1] ?? "";
        for (var round = only.Length > 0 ? int.Parse(only) : 0; round < Rounds; round++)
        {
            var seed = Seed(source) * 31 + round;
            var steps = Enumerable.Range(0, 40).ToList();
            if (Run(source, seed, steps, out _) is null) continue;
            // the fewest steps that still fail say more than forty
            for (var size = 20; size > 0; size /= 2)
                for (var i = 0; i + size <= steps.Count;)
                {
                    var fewer = steps.ToList();
                    fewer.RemoveRange(i, size);
                    if (Run(source, seed, fewer, out _) is not null) steps = fewer;
                    else i += size;
                }
            var why = Run(source, seed, steps, out var log);
            Assert.Fail($"{source}, round {round}\n{log}{why}");
        }
    }

    /// <summary>
    /// Writes edited workbooks into the folder BN_EXCEL_OUT with what they should hold (sheet, cell, formula or value), for a check
    /// with the installed Excel. Does nothing without the variable.
    /// </summary>
    [Fact]
    public void Write_files_for_a_check_with_Excel()
    {
        if (Environment.GetEnvironmentVariable("BN_EXCEL_OUT") is not { Length: > 0 } to) return;
        Directory.CreateDirectory(to);
        foreach (var source in Sources.Select(x => (string)x[0]))
            for (var round = 0; round < Rounds; round++)
            {
                var seed = Seed(source) * 37 + round;
                using var w = source.StartsWith("made", StringComparison.Ordinal) ? Made(new Random(seed)) : SheetCorpus.Open(Path.Combine(SheetCorpus.Root!, "xlsx", source));
                foreach (var s in w.Sheets) s.EnsureLoaded();
                var log = new StringBuilder();
                var everyStep = Environment.GetEnvironmentVariable("BN_EXCEL_STEPS") is { Length: > 0 } one ? one : null; // "19-formulas.xlsx-0": that one after every step
                if (everyStep is not null && everyStep != $"{source}-{round}") continue;
                for (var i = 0; i < 12; i++)
                {
                    try
                    {
                        Step(w, new Random(unchecked(seed * 1009 + i)), log);
                    }
                    catch (SheetEditException) { }
                    if (everyStep is not null) File.WriteAllBytes(Path.Combine(to, $"{everyStep}-step{i:00}.xlsx"), w.ToBytes());
                }
                var name = Path.Combine(to, $"{Path.GetFileNameWithoutExtension(source).Replace(' ', '-')}-{round}");
                File.WriteAllBytes(name + ".xlsx", w.ToBytes());
                File.WriteAllText(name + ".log", log.ToString());
                var expected = new StringBuilder();
                foreach (var s in w.Sheets.Where(x => x.Kind == SheetKind.Worksheet))
                {
                    expected.Append($"#\t{s.Name}\t{s.Merges.Count}\t{s.Tables.Count}\t{s.Notes.Count(x => !x.IsConversation)}\t{s.Drawings.Count}\n");
                    foreach (var c in s.Comments.Where(x => x.ParentId is null)) expected.Append($"@\t{c.Cell}\t{c.Author}\t{c.Done}\t{s.ThreadAt(c.Cell.Row, c.Cell.Column).Count - 1}\t{c.Text}\n");
                    var n = 0;
                    s.ForEachCell(new CellRange(0, 0, CellRef.MaxRows - 1, CellRef.MaxColumns - 1), (in SheetCell c) =>
                    {
                        if (n >= 60 || c.Value.IsEmpty && !c.HasFormula) return;
                        n++;
                        var f = c.HasFormula ? "=" + s.Formula(c.Row, c.Column) : "";
                        expected.Append($"{new CellRef(c.Row, c.Column)}\t{f}\t{(c.Value.Kind == ValueKind.Text ? c.Value.Text.Replace("\n", "\\n").Replace("\t", "\\t") : c.Value.ToString())}\n");
                    });
                }
                File.WriteAllText(name + ".txt", expected.ToString());
            }
    }

    /// <summary>Null when all went well. Every step has its own random numbers, so leaving some out does not change the others much.</summary>
    private static string? Run(string source, int seed, List<int> steps, out string done)
    {
        using var w = source.StartsWith("made", StringComparison.Ordinal) ? Made(new Random(seed)) : SheetCorpus.Open(Path.Combine(SheetCorpus.Root!, "xlsx", source));
        foreach (var s in w.Sheets) s.EnsureLoaded();
        w.Editor.RecalculateAll();
        bool Circles() => w.Recalculator is BetterNotepad.Sheet.Editing.EngineRecalculator { Engine.CircularReferences.Count: > 0 };
        var (first, depth, log) = (WorkbookState.Of(w), w.Editor.UndoDepth, new StringBuilder());
        try
        {
            foreach (var i in steps)
            {
                var random = new Random(unchecked(seed * 1009 + i));
                if (i == 20)
                {
                    log.Append("   saved\n");
                    w.ToBytes(); // a saving in the middle changes nothing
                }
                try
                {
                    Step(w, random, log);
                }
                catch (SheetEditException e)
                {
                    log.Append("   refused: ").Append(e.Error).Append('\n');
                }
                if (random.Next(10) == 0 && w.Editor.UndoDepth > depth)
                {
                    w.Editor.Undo();
                    log.Append("   undo\n");
                    if (random.Next(2) == 0)
                    {
                        w.Editor.Redo();
                        log.Append("   redo\n");
                    }
                }
            }
            var last = WorkbookState.Of(w);
            // which cell of a circle is 0 depends on where the computing starts
            if (Circles()) return null;
            if (WorkbookState.Reopened(w, last, "saved") is { } a) return a;
            var undone = 0;
            for (; w.Editor.UndoDepth > depth; undone++) w.Editor.Undo();
            if (Circles()) return null;
            if (WorkbookState.Differs(first, WorkbookState.Of(w), "undone") is { } b) return b;
            if (WorkbookState.Reopened(w, first, "undone and saved") is { } c) return c;
            for (var i = 0; i < undone; i++) w.Editor.Redo();
            if ((WorkbookState.Differs(last, WorkbookState.Of(w), "redone") ?? WorkbookState.Reopened(w, last, "redone and saved")) is { } d) return d;
            // nothing that depends on a change was forgotten: computing everything gives the same
            w.Editor.RecalculateAll();
            return WorkbookState.Differs(last, WorkbookState.Of(w), "all computed anew");
        }
        catch (Exception e)
        {
            return $"{e.GetType().Name}: {e.Message}\n{string.Join('\n', (e.StackTrace ?? "").Split('\n').Take(7))}";
        }
        finally
        {
            done = log.ToString();
        }
    }

    private static int Seed(string s) => s.Aggregate(17, (h, c) => unchecked(h * 31 + c));

    private static Workbook Made(Random r)
    {
        var w = Workbook.New(r.Next(2) == 0 ? SheetCulture.Polish : SheetCulture.English);
        for (var i = r.Next(3); i > 0; i--) w.Editor.AddSheet(1);
        foreach (var s in w.Sheets)
            for (var i = 0; i < 40; i++) w.Editor.SetInput(s, r.Next(12), r.Next(6), Text(r, w));
        while (w.Editor.CanUndo && r.Next(8) > 0) w.Editor.Undo();
        return w;
    }

    private static string Text(Random r, Workbook w)
    {
        var separator = w.Culture.PolishTerms ? ";" : ",";
        string Cell() => new CellRef(r.Next(15), r.Next(7)).ToString();
        string Sheet() => r.Next(5) == 0 ? $"'{w.Sheets[r.Next(w.Sheets.Count)].Name.Replace("'", "''")}'!" : "";
        string If(string a, string b, string c) => $"={(w.Culture.PolishTerms ? "JEŻELI" : "IF")}({a}{separator}{b}{separator}{c})";
        var tables = w.Sheets.SelectMany(x => (IEnumerable<SheetTable>)x.Tables).ToArray();
        return r.Next(16) switch
        {
            0 => "=" + Sheet() + Cell() + "+" + Cell(), 1 => $"={(w.Culture.PolishTerms ? "SUMA" : "SUM")}({Sheet()}{new CellRange(r.Next(5), r.Next(3), 5 + r.Next(9), 3 + r.Next(4))}{separator}1)", 2 => $"=$A${1 + r.Next(12)}*2", 3 => "text " + r.Next(9),
            4 => "2024-0" + (1 + r.Next(9)) + "-15", 5 => r.Next(100) + "%", 6 => "TRUE", 7 => "a\nb", 8 => $"={(w.Culture.PolishTerms ? "WIERSZ" : "ROW")}()", 9 => "", 12 => If(Cell() + ">5", Cell(), "0"),
            13 when w.Names.Count > 0 => $"={w.Names[r.Next(w.Names.Count)].Name}+1",
            14 when tables.Length > 0 && tables[r.Next(tables.Length)] is var t => $"={(w.Culture.PolishTerms ? "SUMA" : "SUM")}({t.Name}[{System.Text.RegularExpressions.Regex.Replace(t.Columns[r.Next(t.Columns.Count)].Name, @"[\[\]#'@]", "'$0")}])",
            // two that want the same cells: who comes first gets them, and that is not in the history
            15 when w.Sheets.All(static x => x.Arrays.Count == 0) => $"={new CellRange(r.Next(6), 0, 6 + r.Next(6), r.Next(2))}*2", _ => r.Next(-50, 1000).ToString(System.Globalization.CultureInfo.InvariantCulture),
        };
    }

    private static void Step(Workbook w, Random r, StringBuilder log)
    {
        var e = w.Editor;
        var sheets = w.Sheets.Where(x => x.Kind == SheetKind.Worksheet).ToArray();
        if (sheets.Length == 0) return;
        var s = sheets[r.Next(sheets.Length)];
        var used = s.UsedRange ?? new CellRange(0, 0, 5, 5);
        int bottom = Math.Min(used.Bottom + 4, 80), right = Math.Min(used.Right + 3, 20);
        CellRange Range(int rows = 6, int columns = 4)
        {
            int top = r.Next(bottom + 1), left = r.Next(right + 1);
            return new CellRange(top, left, top + r.Next(rows), left + r.Next(columns));
        }
        var a = Range();
        var kind = r.Next(60);
        log.Append($"{kind} {s.Name} {a}\n");
        switch (kind)
        {
            case 0 or 1 or 2 or 3: e.SetInput(s, a.Top, a.Left, Text(r, w)); break;
            case 4: e.Clear(s, new[] { a }, (ClearParts)(1 + r.Next(15))); break;
            case 5: e.InsertRows(s, a.Top, a.Rows); break;
            case 6: e.DeleteRows(s, a.Top, a.Rows); break;
            case 7: e.InsertColumns(s, a.Left, a.Columns); break;
            case 8: e.DeleteColumns(s, a.Left, a.Columns); break;
            case 9: e.InsertCells(s, a, r.Next(2) == 0); break;
            case 10: e.DeleteCells(s, a, r.Next(2) == 0); break;
            case 11: e.ToggleBold(s, new[] { a }, a.TopLeft); break;
            case 12: e.SetFormat(s, new[] { r.Next(3) == 0 ? new CellRange(0, a.Left, CellRef.MaxRows - 1, a.Right) : a }, x => x with { Fill = CellFill.Solid(SheetColor.Theme(4 + r.Next(3) * 0, 0.5)) }); break;
            case 13: e.SetFormat(s, new[] { new CellRange(a.Top, 0, a.Bottom, CellRef.MaxColumns - 1) }, x => x with { Alignment = x.Alignment with { Horizontal = HorizontalAlign.Center } }); break;
            case 14: e.SetBorders(s, new[] { a }, (BorderEdges)(1 + r.Next(255)), new BorderLine((LineKind)r.Next(5), SheetColor.Auto)); break;
            case 15: e.Merge(s, a, r.Next(2) == 0, r.Next(3) == 0); break;
            case 16: e.Unmerge(s, a); break;
            case 17: e.Copy(s, a, sheets[r.Next(sheets.Length)], new CellRange(new CellRef(r.Next(bottom + 1), r.Next(right + 1))), (PasteParts)(1 + r.Next(511)), r.Next(4) == 0); break;
            case 18: e.Move(s, a, sheets[r.Next(sheets.Length)], new CellRef(r.Next(bottom + 1), r.Next(right + 1))); break;
            case 19: e.Sort(s, a, [new SortKey(a.Left, r.Next(2) == 0), new SortKey(a.Right)], r.Next(3) switch { 0 => null, 1 => true, _ => false }); break;
            case 20: e.ToggleFilter(s, a); break;
            case 21: if (s.Filter is not null) e.SetFilterCriteria(s, null, r.Next(s.Filter.Range.Columns), r.Next(3) switch { 0 => new CustomFilter(CompareOp.Greater, "10"), 1 => new Top10Filter(3, false, false), _ => new ValueFilter(new[] { "text 1", "5" }, true) }); break;
            case 22: e.Fill(s, a, a with { Bottom = a.Bottom + 1 + r.Next(5) }, (FillMode)r.Next(Enum.GetValues<FillMode>().Length)); break;
            case 23: e.Fill(s, a, a with { Right = a.Right + 1 + r.Next(3) }); break;
            case 24: e.RemoveDuplicates(s, a, [a.Left], r.Next(2) == 0); break;
            case 25: e.SetColumnPixels(s, a.Left, a.Right, r.Next(200)); break;
            case 26: e.SetRowHeight(s, a.Top, a.Bottom, r.Next(60)); break;
            case 27: e.SetRowsHidden(s, a.Top, a.Bottom, r.Next(2) == 0); break;
            case 28: e.SetColumnsHidden(s, a.Left, a.Right, r.Next(2) == 0); break;
            case 29: e.GroupRows(s, a.Top, a.Bottom, r.Next(3) == 0 ? -1 : 1); break;
            case 30: e.CreateTable(s, a, r.Next(2) == 0); break;
            case 31:
                if (s.Tables.Count == 0) break;
                var table = s.Tables[r.Next(s.Tables.Count)];
                if (r.Next(2) == 0) e.SetTotalsRow(s, table, !table.HasTotals);
                else e.SetHeaderRow(s, table, !table.HasHeader);
                break;
            case 32: e.SetNote(s, a.TopLeft, r.Next(3) == 0 ? null : "note " + r.Next(9), "Me"); break;
            case 33: e.SetHyperlink(s, new Hyperlink(a) { Target = "https://example.com/" + r.Next(5) }); break;
            case 34: e.SetValidation(s, new DataValidation(ValidationKind.List, new[] { a }) { Formula1 = "$A$1:$A$5", ShowError = true }); break;
            case 35: e.AddRule(s, new ConditionalFormat(RuleKind.Expression, new[] { a }) { Formulas = new[] { a.TopLeft + ">$B$3" }, Style = new DiffStyle { Italic = true } }); break;
            case 36:
                if (r.Next(2) == 0) e.RenameSheet(s, "New " + r.Next(100));
                else e.CopySheet(s, r.Next(w.Sheets.Count + 1));
                break;
            case 37:
                if (r.Next(2) == 0) e.MoveSheet(s, r.Next(w.Sheets.Count));
                else if (w.Sheets.Count > 1) e.DeleteSheet(s);
                break;
            case 38: e.CreateStyle("Style " + r.Next(20), s.Style(a.Top, a.Left) with { Font = s.Style(a.Top, a.Left).Font with { Size = 8 + r.Next(9) } }, r.Next(2) == 0 ? StyleParts.All : (StyleParts)(1 + r.Next(63))); break;
            case 39: e.ApplyNamedStyle(s, new[] { a }, r.Next(w.Styles.Named.Count)); break;
            case 40: e.ChangeStyle(r.Next(w.Styles.Named.Count), s.Style(a.Top, a.Left) with { Fill = CellFill.Solid(SheetColor.Theme(4 + r.Next(6))) }, r.Next(2) == 0 ? StyleParts.All : (StyleParts)(1 + r.Next(63))); break;
            case 41:
                var named = r.Next(w.Styles.Named.Count);
                if (r.Next(3) == 0) e.RenameStyle(named, "Style " + r.Next(20));
                else e.DeleteStyle(named);
                break;
            case 42: e.AddComment(s, a.TopLeft, "comment " + r.Next(9), r.Next(2) == 0 ? "" : "Me & you"); break;
            case 43:
                if (s.Comments.Count == 0) break;
                var c = s.Comments[r.Next(s.Comments.Count)];
                switch (r.Next(5))
                {
                    case 0: e.Reply(s, c.Id, "answer " + r.Next(9), "Somebody"); break;
                    case 1: e.SetDone(s, c.Id, !c.Done); break;
                    case 2: e.SetCommentText(s, c.Id, "other " + r.Next(9)); break;
                    case 3: e.DeleteComment(s, c.Id); break;
                    default: e.Copy(s, new CellRange(c.Cell), s, a with { Bottom = a.Top, Right = a.Left }); break;
                }
                break;
            case 44 or 45 when s.Tables.Count > 0:
                var t = s.Tables[r.Next(s.Tables.Count)];
                switch (r.Next(6))
                {
                    case 0: e.ResizeTable(s, t, t.Range with { Bottom = t.Range.Top + 1 + r.Next(8), Right = t.Range.Left + r.Next(5) }); break;
                    case 1: e.SetTotalsFunction(s, t, r.Next(t.Columns.Count), (TotalsFunction)r.Next(9)); break;
                    case 2: e.TableToRange(s, t); break;
                    case 3: e.RenameTable(s, t, "Data" + r.Next(30)); break;
                    case 4: e.SetInput(s, t.Range.Bottom + 1, t.Range.Left, Text(r, w)); break;
                    default: e.SetInput(s, t.Body.Top + r.Next(t.Body.Rows), t.Range.Left + r.Next(t.Columns.Count + 1), "=" + new CellRef(t.Body.Top, t.Range.Left) + "*2"); break;
                }
                break;
            case 46: e.SetName(new DefinedName("Name" + r.Next(5), WorkbookEditor.SheetRef(s, a))); break;
            case 47: if (w.Names.Count > 0) e.DeleteName(w.Names[r.Next(w.Names.Count)]); break;
            case 48 or 49: e.SetProtection(s, s.Protection is { Enabled: true } ? null : new SheetProtection { Enabled = true, FormatCells = r.Next(2) == 0, Sort = r.Next(2) == 0, InsertRows = r.Next(2) == 0, DeleteRows = r.Next(2) == 0, AutoFilter = r.Next(2) == 0 }); break;
            case 50: e.SetFormat(s, new[] { a }, static x => x with { Locked = !x.Locked }); break;
            case 51: e.TextToColumns(s, a, " ", r.Next(2) == 0); break;
            case 52: e.Sort(s, a, [new SortKey(a.Left) { Order = ["text 3", "text 1"] }], false, r.Next(2) == 0, r.Next(3) == 0); break;
            case 53: e.SetArrayFormula(s, a, new CellRange(r.Next(5), 0, 5, 1) + "+1"); break;
            case 54: e.FillDown(s, a); break;
            case 55: if (s.Filter is not null) e.ClearFilter(s); break;
            case 56: e.UnmergeAndFill(s, a); break;
            case 57 or 58 or 59: e.Copy(s, a, s, new CellRange(new CellRef(r.Next(bottom + 1), r.Next(right + 1)))); break;
        }
    }
}
