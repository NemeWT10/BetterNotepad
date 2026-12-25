using System.Text;
using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;

namespace BetterNotepad.Office.Tests.Pivots;

/// <summary>
/// Random work with pivot tables, slicers and charts over made data: the cells are always those a new computing gives, undoing all of it
/// gives the first state back, redoing the last one, and what is saved reads back the same.
/// </summary>
public class PivotFuzzTests
{
    private static readonly int Rounds = int.TryParse(Environment.GetEnvironmentVariable("BN_FUZZ"), out var n) ? n : 2;

    private static readonly string[] Towns = ["Gdańsk", "Kraków", "Łódź", "Żory", "Sopot", "gdańsk", "10", "Lis"], Products = ["Drzwi", "Okna", "\"Bramy\" & <c>"];

    [Theory, InlineData(1), InlineData(2), InlineData(3), InlineData(4), InlineData(5), InlineData(6), InlineData(7), InlineData(8)]
    public void Random_work_undo_redo_and_save(int source)
    {
        var only = Environment.GetEnvironmentVariable("BN_FUZZ_ONE") is { Length: > 0 } one ? int.Parse(one) : -1;
        for (var round = Math.Max(0, only); round < (only >= 0 ? only + 1 : Rounds); round++)
        {
            var seed = source * 7919 + round;
            var steps = Enumerable.Range(0, 30).ToList();
            if (Run(seed, steps, out _) is null) continue;
            for (var size = 15; size > 0; size /= 2)
                for (var i = 0; i + size <= steps.Count;)
                {
                    var fewer = steps.ToList();
                    fewer.RemoveRange(i, size);
                    if (Run(seed, fewer, out _) is not null) steps = fewer;
                    else i += size;
                }
            var why = Run(seed, steps, out var log);
            Assert.Fail($"source {source}, round {round}\n{log}{why}");
        }
    }

    /// <summary>Writes workbooks with a lot done to them into the folder BN_PIVOT_OURS, to open and refresh them in Excel.</summary>
    [Fact]
    public void Write_files_for_a_check_with_Excel()
    {
        if (Environment.GetEnvironmentVariable("BN_PIVOT_OURS") is not { Length: > 0 } to) return;
        Directory.CreateDirectory(Path.Combine(to, "random"));
        var from = int.TryParse(Environment.GetEnvironmentVariable("BN_FUZZ_FROM"), out var start) ? start : 100;
        for (var seed = from; seed < from + (int.TryParse(Environment.GetEnvironmentVariable("BN_FUZZ"), out var many) ? many : 30); seed++)
        {
            if (seed % 3 == 0) continue; // the words of an English workbook are not those of the program here
            using var w = Made(seed);
            w.Editor.CreatePivot(w.Editor.PivotSourceFor(w.Sheets[0], new CellRange(new CellRef(3, 3))), w.Sheet("Report")!, new CellRef(4, 1));
            var log = new StringBuilder();
            for (var i = 0; i < 25; i++)
                try
                {
                    Step(w, new Random(unchecked(seed * 1009 + i)), log);
                }
                catch (SheetEditException x)
                {
                    log.Append("   refused: ").Append(x.Message).Append('\n');
                }
            // among equal sums Excel's order after a refresh follows no rule that could be found
            foreach (var p in w.PivotTables.ToArray())
                for (var f = 0; f < p.Table.Fields.Count; f++)
                    if (w.Pivot(p.Table.Key)!.Table is var t && t.Fields[f].SortValue >= 0) w.Editor.SetPivot(t.Sort(f, PivotSortOrder.Ascending));
            // the source may have been changed since: then Excel's refresh would rightly differ
            w.Editor.PivotsMayCover = true;
            foreach (var (n, why) in w.Editor.RefreshPivots()) log.Append($"   last refresh {n}: {why}\n");
            File.WriteAllBytes(Path.Combine(to, "random", $"{seed}.xlsx"), w.ToBytes());
            File.WriteAllText(Path.Combine(to, "random", $"{seed}.log"), log.ToString());
        }
    }

    internal static Workbook Made(int seed, int rows = 45)
    {
        var r = new Random(seed);
        var w = Workbook.New(seed % 3 == 0 ? SheetCulture.English : SheetCulture.Polish);
        var s = w.Sheets[0];
        var e = w.Editor;
        string[] heads = ["Region", "Town", "Product", "Date", "Pieces", "Value", "Mixed"];
        for (var c = 0; c < heads.Length; c++) e.SetValue(s, 0, c, CellValue.Of(heads[c]));
        for (var i = 1; i <= rows; i++)
        {
            if (r.Next(12) > 0) e.SetValue(s, i, 0, CellValue.Of("R" + r.Next(4)));
            e.SetValue(s, i, 1, CellValue.Of(Towns[r.Next(Towns.Length)]));
            e.SetValue(s, i, 2, CellValue.Of(Products[r.Next(Products.Length)]));
            e.SetValue(s, i, 3, CellValue.Of(45300.0 + r.Next(500)));
            if (r.Next(10) > 0) e.SetValue(s, i, 4, CellValue.Of((double)r.Next(-3, 20)));
            e.SetValue(s, i, 5, CellValue.Of(r.Next(100000) / 100.0));
            if (r.Next(6) > 0) e.SetValue(s, i, 6, r.Next(4) switch { 0 => CellValue.Of(true), 1 => CellValue.Of(CellError.Div0), 2 => CellValue.Of("5"), _ => CellValue.Of(5.0) });
        }
        e.SetFormat(s, new[] { new CellRange(1, 3, rows, 3) }, x => x with { NumberFormat = "yyyy\\-mm\\-dd", BuiltInFormat = null });
        e.SetFormat(s, new[] { new CellRange(1, 5, rows, 5) }, x => x with { NumberFormat = "#,##0.00", BuiltInFormat = null });
        e.AddSheet(1, "Report");
        e.AddSheet(2, "Other");
        // as it is after a saving: numbers of formats are given
        var read = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture);
        foreach (var x in read.Sheets) x.EnsureLoaded();
        return read;
    }

    private static string? Run(int seed, List<int> steps, out string done)
    {
        using var w = Made(seed);
        var log = new StringBuilder();
        try
        {
            var sheet = w.Sheets[0];
            w.Editor.CreatePivot(w.Editor.PivotSourceFor(sheet, new CellRange(new CellRef(3, 3))), w.Sheet("Report")!, new CellRef(4, 1));
            var (first, depth) = (State(w), w.Editor.UndoDepth);
            foreach (var i in steps)
            {
                var random = new Random(unchecked(seed * 1009 + i));
                if (i == 15)
                {
                    log.Append("   saved\n");
                    w.ToBytes();
                }
                var before = State(w);
                try
                {
                    Step(w, random, log);
                }
                catch (SheetEditException x)
                {
                    log.Append("   refused: ").Append(x.Message).Append('\n');
                    // a refused step leaves nothing behind
                    if (Sheet.WorkbookState.Differs(before, State(w), "after a refusal") is { } left) return left;
                }
                if (Computed(w) is { } wrong) return wrong;
                if (random.Next(8) == 0 && w.Editor.UndoDepth > depth)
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
            var last = State(w);
            if (Reopened(w, last, "saved") is { } a) return a;
            var undone = 0;
            for (; w.Editor.UndoDepth > depth; undone++) w.Editor.Undo();
            if (Sheet.WorkbookState.Differs(first, State(w), "undone") is { } b) return b;
            if (Reopened(w, first, "undone and saved") is { } c) return c;
            for (var i = 0; i < undone; i++) w.Editor.Redo();
            return Sheet.WorkbookState.Differs(last, State(w), "redone") ?? Reopened(w, last, "redone and saved");
        }
        catch (Exception e)
        {
            return $"{e.GetType().Name}: {e.Message}\n{string.Join('\n', (e.StackTrace ?? "").Split('\n').Take(9))}";
        }
        finally
        {
            done = log.ToString();
        }
    }

    /// <summary>The cells and lines on the sheets are those a new computing gives.</summary>
    private static string? Computed(Workbook w)
    {
        var findings = new List<string>();
        var cells = 0;
        foreach (var s in w.Sheets)
            foreach (var p in (IEnumerable<PivotArea>)s.Pivots)
                ExcelTruthTests.Compare(findings, s, p, p.State!.Value!, PivotEngine.Compute(p.State.Value!.Table), ref cells);
        return findings.Count == 0 ? null : "computed anew: " + string.Join("\n  ", findings.Take(5));
    }

    private static string? Reopened(Workbook w, string state, string what)
    {
        using var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture);
        Sheet.SheetState.AssertWellFormed(again.Package);
        foreach (var s in again.Sheets) s.EnsureLoaded();
        return Sheet.WorkbookState.Differs(state, State(again), what) ?? Computed(again);
    }

    internal static string State(Workbook w)
    {
        var sb = new StringBuilder(Sheet.WorkbookState.Of(w)).Append('\n');
        foreach (var s in w.Sheets)
        {
            foreach (var p in (IEnumerable<PivotArea>)s.Pivots)
            {
                var (t, l) = (p.State!.Value!.Table, p.State.Value.Lines);
                sb.Append($"pivot {s.Name} {p.Name} {p.Range} {p.PageRows} {t.Name} {t.Options} {t.Style}\n");
                for (var i = 0; i < t.Fields.Count; i++)
                {
                    var (f, c) = (t.Fields[i], t.Cache.Fields[i]);
                    sb.Append($" {c.Name} [{c.Formula}] {c.Column} {c.Parent} {Group(c.Group)} ({string.Join('|', (IEnumerable<PivotValue>)c.Groups)}) {f.Caption} {f.Axis} {f.Sort} {f.SortValue} {Join(f.SortAt)} {f.Subtotals} {f.SubtotalCaption} {f.Compact} {f.Outline} {f.SubtotalOnTop} {f.BlankLine} {f.RepeatLabels} {f.SeveralPageItems} {f.ShowEmptyItems} {f.NumberFormat}: ");
                    sb.AppendJoin(' ', ((IEnumerable<PivotItem>)f.Items).Select(x => $"{x.Item}{(x.Hidden ? "h" : "")}{(x.Collapsed ? "c" : "")}{(x.Missing ? "m" : "")}{x.Caption}")).Append('\n');
                }
                sb.Append($" rows {Join(t.RowFields)} columns {Join(t.ColumnFields)} pages {string.Join(' ', ((IEnumerable<PivotPageField>)t.PageFields).Select(x => x.Field + ":" + x.Item))}\n");
                foreach (var v in (IEnumerable<PivotValueField>)t.ValueFields) sb.Append(' ').Append(v with { FormatId = null, BaseField = Math.Max(0, v.BaseField), BaseItem = v.ShowAs is PivotShowAs.PercentOf or PivotShowAs.Difference or PivotShowAs.PercentDifference ? v.BaseItem : 0 }).Append('\n');
                foreach (var f in (IEnumerable<PivotFilter>)t.Filters) sb.Append(' ').Append(f).Append(f.Timeline).Append('\n');
                foreach (var c in (IEnumerable<PivotCalculatedItem>)t.Cache.CalculatedItems) sb.Append(' ').Append(c).Append('\n');
                foreach (var x in l.Rows.Concat(l.Columns)) sb.Append($" {(x.Kind == PivotLineKind.Heading ? PivotLineKind.Item : x.Kind)}{Math.Max(0, x.Value)}{x.Function}{Join(x.Items)}");
                sb.Append($"\n {t.Cache.RecordCount} records\n");
            }
            foreach (var x in (IEnumerable<SheetSlicer>)s.Slicers) sb.Append($"slicer {s.Name} {x.Name} {x.Filter} {x.Caption} {x.Columns}: {string.Join(' ', w.SlicerButtons(x))}\n");
            foreach (var x in (IEnumerable<SheetTimeline>)s.Timelines) sb.Append($"timeline {s.Name} {x.Name} {x.Filter} {x.Caption} {x.Level}\n");
            foreach (var c in EditTruthTests.Charts(w, s)) sb.Append("chart ").AppendJoin(' ', c).Append('\n');
        }
        foreach (var f in (IEnumerable<SlicerFilter>)w.SlicerFilters) sb.Append($"filter {f.Name} {f.FieldName} {f.Descending} {f.CrossFilter}: {Names(w, f.Tables)}\n");
        foreach (var f in (IEnumerable<TimelineFilter>)w.TimelineFilters) sb.Append($"dates {f.Name} {f.FieldName} {f.From:d} {f.To:d} {f.First:d} {f.Last:d}: {Names(w, f.Tables)}\n");
        return sb.ToString();

        static string Join<T>(Seq<T> x) => string.Join(',', (IEnumerable<T>)x);
        static string Group(PivotGrouping? g) => g is PivotItemGrouping i ? $"by hand {i.Base} {Join(i.GroupOf)}" : g?.ToString() ?? "";
        static string Names(Workbook w, Seq<int> keys) => string.Join(' ', ((IEnumerable<int>)keys).Select(k => w.Pivot(k) is { } p ? p.Sheet.Name + "!" + p.Table.Name : "gone").Order());
    }

    private static void Step(Workbook w, Random r, StringBuilder log)
    {
        var e = w.Editor;
        var places = w.PivotTables.ToArray();
        var data = w.Sheets[0];
        if (places.Length == 0)
        {
            log.Append("create\n");
            e.CreatePivot(e.PivotSourceFor(data, new CellRange(new CellRef(3, 3))), w.Sheets[1], new CellRef(r.Next(6), r.Next(4)));
            return;
        }
        var place = places[r.Next(places.Length)];
        var (t, on) = (place.Table, place.Sheet);
        int Field() => r.Next(t.Fields.Count);
        int Placed() => ((IEnumerable<int>)t.RowFields).Concat(t.ColumnFields).Where(f => f >= 0).ToArray() is { Length: > 0 } all ? all[r.Next(all.Length)] : Field();
        IReadOnlySet<int> Some(int f) => t.ItemsOf(f).Where(_ => r.Next(3) > 0).Select(x => x.Item).ToHashSet();
        int Item(int f) => t.ItemsOf(f) is { Count: > 0 } items ? items[r.Next(items.Count)].Item : 0;
        var kind = r.Next(46);
        int field = Field(), placed = Placed(), value = r.Next(Math.Max(1, t.ValueFields.Count));
        log.Append($"{kind} {t.Name} on {on.Name} {place.Range} field {field} placed {placed} value {value}\n");
        if (kind is 18 or 19 or 20 && t.ValueFields.Count == 0) return;
        switch (kind)
        {
            case 0 or 1 or 2: e.SetPivot(t.Place(field, r.Next(3) == 0 ? PivotAxis.Column : PivotAxis.Row, r.Next(3) - 1)); break;
            case 3: e.SetPivot(t.Place(field, PivotAxis.Page)); break;
            case 4 or 5: e.SetPivot(t.AddValue(r.Next(3) switch { 0 => 5, 1 => t.Fields.Count - 1, _ => field }, function: r.Next(3) == 0 ? (PivotFunction)r.Next(11) : null)); break;
            case 6: e.SetPivot(t.Place(placed, PivotAxis.None)); break;
            case 7: if (t.ValueFields.Count > 1) e.SetPivot(t.Place(PivotTable.Values, r.Next(2) == 0 ? PivotAxis.Row : PivotAxis.Column, r.Next(3) - 1)); break;
            case 8 or 9: e.SetPivot(t.ShowItems(placed, Some(placed))); break;
            case 10: e.SetPivot(t.SetForm((PivotForm)r.Next(3))); break;
            case 11: e.SetPivot(t.SetSubtotals(r.Next(3) > 0, r.Next(2) == 0)); break;
            case 12: e.SetPivot(t.With(placed, f => f with { Subtotals = r.Next(3) switch { 0 => PivotSubtotals.None, 1 => PivotSubtotals.Automatic, _ => PivotSubtotals.Count | PivotSubtotals.Max } })); break;
            case 13: e.SetPivot(t.Sort(placed, (PivotSortOrder)r.Next(3), t.ValueFields.Count > 0 && r.Next(2) == 0 ? value : -1)); break;
            case 14: e.SetPivot(t.MoveItem(placed, Item(placed), r.Next(4))); break;
            case 15: e.SetPivot(t.Expand(placed, Item(placed), r.Next(2) == 0)); break;
            case 16: if (placed != 3) e.SetPivot(t.AddFilter(new PivotFilter(placed, PivotFilterKind.CaptionContains) { Value1 = "a" })); break;
            case 17: if (t.ValueFields.Count > 0) e.SetPivot(t.AddFilter(new PivotFilter(placed, PivotFilterKind.Count) { Value1 = "2", ValueField = value, Bottom = r.Next(2) == 0 })); break;
            case 18: e.SetPivot(t.ShowAs(value, (PivotShowAs)r.Next(14), placed, r.Next(2) == 0 ? PivotValueField.Previous : Item(placed))); break;
            case 19: e.SetPivot(t.RemoveValue(value)); break;
            case 20: e.SetPivot(t.Summarize(value, (PivotFunction)r.Next(11))); break;
            case 21: e.SetPivot(t with { Options = t.Options with { RowGrandTotals = r.Next(2) == 0, ColumnGrandTotals = r.Next(2) == 0, MergeLabels = r.Next(4) == 0, PageOverThenDown = r.Next(2) == 0, PageWrap = r.Next(3), Indent = r.Next(3) } }); break;
            case 22: e.SetPivot(t.ClearFilters()); break;
            case 23: e.SetPivot(t.RepeatLabels(r.Next(2) == 0).BlankLines(r.Next(3) == 0)); break;
            case 24:
                e.SetValue(data, 1 + r.Next(45), r.Next(7), r.Next(4) switch { 0 => CellValue.Of("New " + r.Next(9)), 1 => default, 2 => CellValue.Of(45300.0 + r.Next(900)), _ => CellValue.Of((double)r.Next(100)) });
                break;
            case 25: e.RefreshPivot(t); break;
            case 26: foreach (var (n, why) in e.RefreshPivots()) log.Append($"   {n}: {why}\n"); break;
            case 27: e.CopyPivot(t, w.Sheets[r.Next(1, w.Sheets.Count)], new CellRef(r.Next(50), r.Next(20))); break;
            case 28: e.MovePivot(t, w.Sheets[r.Next(1, w.Sheets.Count)], new CellRef(r.Next(30), r.Next(10))); break;
            case 29: if (r.Next(3) == 0) e.DeletePivot(t); break;
            case 30: e.RenamePivot(t, "Name " + r.Next(4)); break;
            case 31: e.GroupPivotDates(t, 3, new PivotDateGrouping(3, (PivotDateUnits)(1 << r.Next(3, 7)) | (PivotDateUnits)(1 << r.Next(3, 7)), 0, 0) { AutoStart = true, AutoEnd = true, Days = 1 + r.Next(9) }); break;
            case 32: e.GroupPivotNumbers(t, 4, new PivotNumberGrouping(4, 0, 0, 1 + r.Next(6)) { AutoStart = true, AutoEnd = true }); break;
            case 33: e.GroupPivotItems(t, placed, t.ItemsOf(placed).Where(_ => r.Next(2) == 0).Select(x => x.Item).ToArray()); break;
            case 34: e.UngroupPivot(t, r.Next(2) == 0 ? field : Math.Max(0, t.Fields.Count - 1), r.Next(2) == 0 ? null : [0]); break;
            case 35: e.SetPivotCalculatedField(t, "Calc" + r.Next(2), r.Next(2) == 0 ? "=Value/Pieces" : "=Value*2"); break;
            case 36: e.SetPivotCalculatedItem(t, 2, "Sum" + r.Next(2), "=Drzwi+Okna"); break;
            case 37: if (t.Fields.Count > 7) e.DeletePivotCalculatedField(t, t.Fields.Count - 1); break;
            case 38: e.AddSlicer(t, field, on, new DrawingAnchor(AnchorKind.OneCell, new AnchorPoint(20, 0, 2, 0), default, 1828800, 2381250)); break;
            case 39:
            {
                var all = w.Sheets.SelectMany(s => (IEnumerable<SheetSlicer>)s.Slicers).ToArray();
                if (all.Length > 0 && all[r.Next(all.Length)] is var x) e.SelectInSlicer(x, [.. w.SlicerButtons(x).Where(_ => r.Next(3) > 0).Select(b => b.Item)]);
                break;
            }
            case 40: e.AddTimeline(t, 3, on, new DrawingAnchor(AnchorKind.OneCell, new AnchorPoint(20, 0, 2, 0), default, 3333750, 1333500)); break;
            case 41:
            {
                var all = w.Sheets.SelectMany(s => (IEnumerable<SheetTimeline>)s.Timelines).ToArray();
                if (all.Length > 0) e.SelectInTimeline(all[r.Next(all.Length)], r.Next(4) == 0 ? null : new DateTime(2024, 1 + r.Next(12), 1), new DateTime(2025, 1 + r.Next(5), 28));
                break;
            }
            case 42: e.AddPivotChart(t, on, new DrawingAnchor(AnchorKind.OneCell, new AnchorPoint(20, 0, 2, 0), default, 4572000, 2743200), r.Next(2) == 0 ? "columnClustered" : "pie"); break;
            case 43: e.CopySheet(on, w.Sheets.Count); break;
            case 44: e.InsertRows(w.Sheets[r.Next(w.Sheets.Count)], r.Next(8), 1 + r.Next(2)); break;
            case 45:
                if (r.Next(3) == 0 && w.Sheets.Count > 2 && on != data) e.DeleteSheet(on);
                else if (r.Next(2) == 0) e.RenameSheet(on, "Sheet '" + r.Next(5));
                else e.Clear(on, new[] { place.Range });
                break;
        }
    }
}
