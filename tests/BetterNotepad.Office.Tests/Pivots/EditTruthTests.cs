using System.Text;
using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;

namespace BetterNotepad.Office.Tests.Pivots;

/// <summary>
/// The same change made by Excel and by us: each step starts from the file Excel saved before it, is written, read again and compared with
/// the file Excel saved after it — cells, lines and the settings of the fields. Our files are kept for opening them in Excel.
/// </summary>
public class EditTruthTests
{
    private static readonly PivotAxis R = PivotAxis.Row, C = PivotAxis.Column, P = PivotAxis.Page;

    private delegate PivotTable Change(PivotTable t);

    private static int F(PivotTable t, string name) => t.Cache.FieldIndex(name) is >= 0 and var i ? i : throw new ArgumentException(name);

    private static int Item(PivotTable t, string field, string text) => t.ItemsOf(F(t, field)).First(i => i.Text == text).Item;

    private static IReadOnlySet<int> Without(PivotTable t, string field, params string[] texts) => t.ItemsOf(F(t, field)).Where(i => i.Shown && !texts.Contains(i.Text)).Select(i => i.Item).ToHashSet();

    private static PivotTable Hide(PivotTable t, string field, params string[] texts) => t.ShowItems(F(t, field), Without(t, field, texts));

    private static PivotTable Fold(PivotTable t, string field, string item, bool open = false) => t.Expand(F(t, field), Item(t, field, item), open);

    private static PivotFilter Filter(PivotTable t, string field, PivotFilterKind kind, string a, string? b = null, int value = -1, bool bottom = false) => new(F(t, field), kind) { Value1 = a, Value2 = b, ValueField = value, Bottom = bottom };

    private static PivotTable Only(PivotTable t, PivotFilter f) => t.ClearFilter(f.Field).AddFilter(f);

    private static PivotTable BlankLines(PivotTable t, bool on) => t.With(F(t, "Region"), f => f with { BlankLine = on }).With(F(t, "Miasto"), f => f with { BlankLine = on });

    private static readonly Dictionary<string, Change> Steps = new()
    {
        ["fields/02-row"] = t => t.Place(F(t, "Region"), R),
        ["fields/03-value"] = t => t.AddValue(F(t, "Wartość")),
        ["fields/04-column"] = t => t.Place(F(t, "Produkt"), C),
        ["fields/05-second-row"] = t => t.Place(F(t, "Miasto"), R),
        ["fields/06-page"] = t => t.Place(F(t, "Handlowiec"), P),
        ["fields/07-second-value"] = t => t.AddValue(F(t, "Sztuk"), function: PivotFunction.Average),
        ["fields/08-same-value-again"] = t => t.AddValue(F(t, "Wartość")),
        ["fields/09-count-of-text"] = t => t.AddValue(F(t, "Uwagi")),
        ["fields/10-count-of-dates"] = t => t.AddValue(F(t, "Data")),
        ["fields/11-values-in-rows"] = t => t.Place(PivotTable.Values, R),
        ["fields/12-values-first-in-rows"] = t => t.Place(PivotTable.Values, R, 0),
        ["fields/13-values-second-in-rows"] = t => t.Place(PivotTable.Values, R, 1),
        ["fields/14-values-first-in-columns"] = t => t.Place(PivotTable.Values, C, 0),
        ["fields/15-number-format"] = t => t.WithValue(0, v => v with { NumberFormat = "#,##0.0\\ \"szt.\"" }),
        ["fields/16-rename-value"] = t => t.WithValue(0, v => v with { Name = "Obrót" }),
        ["fields/17-rename-field"] = t => t.With(F(t, "Region"), f => f with { Caption = "Obszar" }),
        ["fields/18-remove-values"] = t => t.RemoveValue(4).RemoveValue(3).RemoveValue(2).RemoveValue(1),
        ["fields/19-date-row"] = t => t.Place(F(t, "Data"), R),
        ["fields/21-row-out"] = t => t.Place(F(t, "Miasto"), PivotAxis.None),
        ["fields/22-clear"] = t => t.Emptied(),
        ["fields/23-only-columns"] = t => t.Place(F(t, "Produkt"), C),
        ["fields/24-only-page"] = t => t.Place(F(t, "Produkt"), P),
        ["fields/25-only-value"] = t => t.Place(F(t, "Produkt"), PivotAxis.None).AddValue(F(t, "Wartość")),
        ["fields/26-two-values-alone"] = t => t.AddValue(F(t, "Sztuk")),
        ["fields/27-two-values-in-rows"] = t => t.Place(PivotTable.Values, R),
        ["fields/28-columns-and-values-in-rows"] = t => t.Place(F(t, "Produkt"), C),
        ["forms/02-outline"] = t => t.SetForm(PivotForm.Outline),
        ["forms/03-outline-subtotals-bottom"] = t => t.SetSubtotals(true, false),
        ["forms/04-outline-subtotals-top"] = t => t.SetSubtotals(true),
        ["forms/05-outline-repeat"] = t => t.RepeatLabels(true),
        ["forms/06-outline-repeat-off"] = t => t.RepeatLabels(false),
        ["forms/07-outline-blank-lines"] = t => BlankLines(t, true),
        ["forms/08-outline-blank-lines-bottom"] = t => t.SetSubtotals(true, false),
        ["forms/09-outline-blank-lines-off"] = t => BlankLines(t, false).SetSubtotals(true),
        ["forms/10-tabular"] = t => t.SetForm(PivotForm.Tabular),
        ["forms/13-tabular-repeat"] = t => t.RepeatLabels(true),
        ["forms/15-tabular-blank-lines"] = t => BlankLines(t, true),
        ["forms/18-compact"] = t => t.SetForm(PivotForm.Compact),
        ["forms/26-two-values"] = t => t.AddValue(F(t, "Sztuk")),
        ["forms/29-two-column-fields"] = t => t.Place(F(t, "Handlowiec"), C),
        ["forms/32-values-in-the-middle"] = t => t.Place(PivotTable.Values, C, 1),
        ["forms/34-values-in-rows-last"] = t => t.Place(PivotTable.Values, R),
        ["forms/41-no-row-totals"] = t => t with { Options = t.Options with { RowGrandTotals = false } },
        ["forms/42-no-totals"] = t => t with { Options = t.Options with { ColumnGrandTotals = false } },
        ["forms/44-no-headers"] = t => t with { Options = t.Options with { ShowHeaders = false } },
        ["forms/46-merge-labels"] = t => t.SetForm(PivotForm.Tabular) with { Options = t.Options with { MergeLabels = true } },
        ["forms/47-merge-labels-off"] = t => t with { Options = t.Options with { MergeLabels = false } },
        ["forms/48-indent-3"] = t => t.SetForm(PivotForm.Compact) with { Options = t.Options with { Indent = 3 } },
        ["forms/51-style"] = t => t with { Style = new PivotStyle("PivotStyleMedium4") { RowStripes = true, ColumnStripes = true } },
        ["subtotals/01-none"] = t => t.With(F(t, "Region"), f => f with { Subtotals = PivotSubtotals.None }),
        ["subtotals/02-sum"] = t => t.With(F(t, "Region"), f => f with { Subtotals = PivotSubtotals.Sum }),
        ["subtotals/03-several"] = t => t.With(F(t, "Region"), f => f with { Subtotals = PivotSubtotals.Sum | PivotSubtotals.Count | PivotSubtotals.Average | PivotSubtotals.Max | PivotSubtotals.Min }),
        ["subtotals/09-column-field"] = t => t.Place(F(t, "Miasto"), C, 0).With(F(t, "Region"), f => f with { Subtotals = PivotSubtotals.Automatic }),
        ["subtotals/10-caption"] = t => t.SetForm(PivotForm.Outline).SetSubtotals(true, false).With(F(t, "Region"), f => f with { SubtotalCaption = "Razem w regionie" }),
        ["functions/02-column"] = t => t.Place(F(t, "Produkt"), C, 0),
        ["functions/05-change-function"] = t => t.Summarize(0, PivotFunction.Max),
        ["showas/02-of-column"] = t => t.ShowAs(0, PivotShowAs.PercentOfColumn),
        ["showas/04-index"] = t => t.ShowAs(0, PivotShowAs.Index),
        ["showas/05-of-parent-row"] = t => t.ShowAs(0, PivotShowAs.PercentOfParentRow),
        ["showas/08-running-Reg"] = t => t.ShowAs(0, PivotShowAs.RunningTotal, F(t, "Region")),
        ["showas/10-rank-up-Reg"] = t => t.ShowAs(0, PivotShowAs.RankAscending, F(t, "Region")),
        ["showas/87-normal"] = t => t.ShowAs(0, PivotShowAs.Normal),
        ["sorting/01-descending"] = t => t.Sort(F(t, "Region"), PivotSortOrder.Descending),
        ["sorting/02-ascending"] = t => t.Sort(F(t, "Region"), PivotSortOrder.Ascending),
        ["sorting/03-by-value-descending"] = t => t.Sort(F(t, "Region"), PivotSortOrder.Descending, 0),
        ["sorting/04-inner-by-value"] = t => t.Sort(F(t, "Miasto"), PivotSortOrder.Ascending, 0),
        ["sorting/05-by-value-in-column"] = t => t.Sort(F(t, "Region"), PivotSortOrder.Descending, 0, [new PivotCoordinate(F(t, "Produkt"), Item(t, "Produkt", "Okna"))]),
        ["sorting/06-columns-by-value"] = t => t.Sort(F(t, "Produkt"), PivotSortOrder.Descending, 0),
        ["filters/01-hide-item"] = t => Hide(t, "Region", "Wschód"),
        ["filters/02-hide-inner"] = t => Hide(t, "Miasto", "Sopot", "Kraków"),
        ["filters/03-hide-column"] = t => Hide(t, "Produkt", "Okna"),
        ["filters/04-page-one"] = t => t.SelectPage(F(t, "Handlowiec"), Item(t, "Handlowiec", "Lis")),
        ["filters/05-page-several"] = t => Hide(t.ClearFilter(F(t, "Handlowiec")), "Handlowiec", "Lis", "Nowak"),
        ["filters/06-cleared"] = t => t.ClearFilters(),
        ["filters/08-label-2"] = t => Only(t, Filter(t, "Region", PivotFilterKind.CaptionNotEqual, "Wschód")),
        ["filters/13-label-7"] = t => Only(t, Filter(t, "Region", PivotFilterKind.CaptionContains, "ó")),
        ["filters/19-label-13"] = t => Only(t, Filter(t, "Region", PivotFilterKind.CaptionBetween, "P", "W")),
        ["filters/25-value-3"] = t => Only(t, Filter(t, "Region", PivotFilterKind.ValueGreaterThan, "8000", value: 0)),
        ["filters/31-top-1"] = t => Only(t, Filter(t, "Region", PivotFilterKind.Count, "3", value: 0)),
        ["filters/34-top-4"] = t => Only(t, Filter(t, "Region", PivotFilterKind.Percent, "40", value: 0, bottom: true)),
        ["filters/36-top-6"] = t => Only(t, Filter(t, "Region", PivotFilterKind.Sum, "20000", value: 0, bottom: true)),
        ["folding/02-one-folded"] = t => Fold(t, "Region", "Północ"),
        ["folding/03-inner-folded"] = t => Fold(t, "Miasto", "Kraków"),
        ["folding/04-column-folded"] = t => Fold(t, "Produkt", "Drzwi"),
        ["folding/07-field-folded"] = t => t.ExpandAll(F(t, "Region"), false),
        ["folding/08-field-open"] = t => t.ExpandAll(F(t, "Region"), true),
        ["folding/11-item-renamed"] = t => t.With(F(t, "Region"), f => f with { Items = f.Items.Map(i => i.Item == Item(t, "Region", "Wschód") ? i with { Caption = "Wschód kraju" } : i) }),
        ["folding/13-captions"] = t => t with { Options = t.Options with { GrandTotalCaption = "Ogółem", RowCaption = "Gdzie", ColumnCaption = "Co" } },
        ["odd/02-cases"] = t => t.Place(F(t, "Nazwa"), R).AddValue(F(t, "Kwota [zł] \"netto\"")),
        ["odd/03-mixed-rows"] = t => t.Place(F(t, "Nazwa"), PivotAxis.None).Place(F(t, "Mieszane"), R),
        ["odd/14-empty-text"] = t => t with { Options = t.Options with { EmptyText = "–", ShowEmptyText = true } },
        ["odd/15-empty-text-off"] = t => t with { Options = t.Options with { ShowEmptyText = false } },
        ["odd/20-show-empty-items"] = t => t.Emptied().Place(F(t, "Nazwa"), R).Place(F(t, "Prawda"), R).Place(F(t, "Mieszane"), C).AddValue(F(t, "Kwota [zł] \"netto\""), name: "K").With(F(t, "Prawda"), f => f with { ShowEmptyItems = true }),
        ["wide/01-fields"] = t => t,
        ["moving/02-page-without-room"] = t => t.Place(F(t, "Handlowiec"), P),
        ["moving/03-two-pages"] = t => t.Place(F(t, "Uwagi"), P, 0),
        ["moving/04-pages-out"] = t => t.Place(F(t, "Uwagi"), PivotAxis.None).Place(F(t, "Handlowiec"), PivotAxis.None),
        ["groups/01-plain-numbers"] = t => t,
    };

    private static PivotTable T(Workbook w, string? name = null) => w.PivotTables.First(p => name is null || p.Table.Name == name).Table;

    private static void Group(Workbook w, string field, PivotDateUnits units, int days = 1, double from = 0, double to = 0) =>
        w.Editor.GroupPivotDates(T(w), F(T(w), field), new PivotDateGrouping(0, units, from, to) { Days = days, AutoStart = from == 0, AutoEnd = to == 0 });

    private static void Numbers(Workbook w, string field, double step, double from = double.NaN, double to = double.NaN) =>
        w.Editor.GroupPivotNumbers(T(w), F(T(w), field), new PivotNumberGrouping(0, double.IsNaN(from) ? 0 : from, double.IsNaN(to) ? 0 : to, step) { AutoStart = double.IsNaN(from), AutoEnd = double.IsNaN(to) });

    /// <summary>The report of a file made by Excel once more, from nothing: its sheet is emptied first.</summary>
    private static void Anew(Workbook w, string field, Action more, string value = "Wartość", string name = "W")
    {
        var place = w.PivotTables.First();
        var source = w.SourceNow(place.Table.Cache);
        w.Editor.DeletePivot(place.Table);
        var t = w.Editor.CreatePivot(source, place.Sheet, new CellRef(2, 0), x => x.SetNoFormChosen().Place(F(x, field), R).AddValue(F(x, value), name: name), place.Table.Name);
        _ = t;
        more();
    }

    /// <summary>The numbers of a report ungrouped and grouped again.</summary>
    private static void Again(Workbook w, string name, double from, double to, double step = 5)
    {
        w.Editor.UngroupPivot(T(w, name), F(T(w, name), "Sztuk"));
        w.Editor.GroupPivotNumbers(T(w, name), F(T(w, name), "Sztuk"), new PivotNumberGrouping(0, from, to, step) { AutoStart = to == 0, AutoEnd = to == 0 });
    }

    private static void Type(Workbook w, string cell, CellValue v) => w.Editor.SetValue(w.Sheet("Dane")!, CellRef.Parse(cell)!.Value.Row, CellRef.Parse(cell)!.Value.Column, v);

    private static readonly Dictionary<string, Action<Workbook>> Actions = new()
    {
        ["groups/02-numbers-auto"] = w => Numbers(w, "Sztuk", 5),
        ["groups/03-numbers-limits"] = w => Numbers(w, "Sztuk", 4, 4, 15),
        ["groups/04-numbers-fraction"] = w => Numbers(w, "Sztuk", 2.5, 0, 20),
        ["groups/05-numbers-ungrouped"] = w => w.Editor.UngroupPivot(T(w), F(T(w), "Sztuk")),
        ["groups/09-months"] = w => Group(w, "Data", PivotDateUnits.Months),
        ["groups2/01-quarters-years!"] = w => Anew(w, "Data", () => Group(w, "Data", PivotDateUnits.Quarters | PivotDateUnits.Years)),
        ["times/03-hours"] = w => Group(w, "Czas", PivotDateUnits.Hours),
        ["calculated/02-field-of-sums"] = w =>
        {
            var f = w.Editor.SetPivotCalculatedField(T(w), "Na sztukę", "='Wartość'/Sztuk");
            w.Editor.SetPivot(T(w).AddValue(f));
        },
        ["calculated/06-field-changed"] = w => w.Editor.SetPivotCalculatedField(T(w), "Podatek", "=Wartość*0,5"),
        ["calculated2/01-item"] = w => w.Editor.SetPivotCalculatedItem(T(w), 0, "Góra i dół", "=Północ+Południe"),
        ["calculated2/02-item-other-field"] = w => w.Editor.SetPivotCalculatedItem(T(w), 2, "Udział okien", "=Okna/(Okna+Drzwi)"),
        ["calculated2/03-item-by-place"] = w => w.Editor.SetPivotCalculatedItem(T(w), 0, "Pierwszy razy dwa", "=Region[1]*2"),
        ["calculated2/14-item-deleted"] = w => w.Editor.DeletePivotCalculatedItem(T(w), 0, 5),
        ["calculated2/16-field-deleted"] = w => w.Editor.DeletePivotCalculatedField(T(w), F(T(w), "Na sztukę")),
        ["refresh/02-values"] = w =>
        {
            Type(w, "G2", CellValue.Of(100000));
            Type(w, "G3", CellValue.Of("tekst"));
            w.Editor.RefreshPivot(T(w));
        },
        ["refresh/05-came-back"] = w =>
        {
            Type(w, "A5", CellValue.Of("Wschód"));
            w.Editor.RefreshPivot(T(w));
        },
        ["refresh/06-case-changed"] = w =>
        {
            Type(w, "A5", CellValue.Of("WSCHÓD"));
            w.Editor.RefreshPivot(T(w));
        },
        ["charts/02-second-row-field"] = w => w.Editor.SetPivot(T(w).Place(F(T(w), "Miasto"), R, 1)),
        ["charts/03-filtered"] = w => w.Editor.SetPivot(Fold(Hide(T(w), "Produkt", "Okna"), "Region", "Północ")),
        ["charts/04-two-values"] = w => w.Editor.SetPivot(T(w).AddValue(F(T(w), "Sztuk"), name: "S", function: PivotFunction.Sum)),
        ["rules/05-more-rows"] = w => w.Editor.SetPivot(T(w).Place(F(T(w), "Handlowiec"), R)),
        ["rules/06-sorted"] = w => w.Editor.SetPivot(T(w).Sort(F(T(w), "Region"), PivotSortOrder.Descending)),
        ["rules/08-field-format-after"] = w => w.Editor.SetPivot(T(w).Place(F(T(w), "Handlowiec"), PivotAxis.None)),
        ["hand/02-second"] = w => w.Editor.GroupPivotItems(T(w), F(T(w), "Miasto"), [Item(T(w), "Miasto", "Lublin"), Item(T(w), "Miasto", "Łódź")]),
        ["hand/03-names"] = w => w.Editor.SetPivot(T(w).With(F(T(w), "Miasto2"), f => f with { Items = f.Items.Map(i => i.Item == Item(T(w), "Miasto2", "Grupuj1") ? i with { Caption = "Moja grupa" } : i) })),
        ["hand/05-group-of-groups"] = w =>
        {
            w.Editor.SetPivot(T(w).SetForm(PivotForm.Tabular).ExpandAll(F(T(w), "Miasto2"), false));
            w.Editor.GroupPivotItems(T(w), F(T(w), "Miasto2"), [Item(T(w), "Miasto2", "Chełm"), Item(T(w), "Miasto2", "Moja grupa")]);
        },
        ["hand/06-group-of-groups-off"] = w => w.Editor.UngroupPivot(T(w), F(T(w), "Miasto3")),
        ["hand/07-one-off"] = w => w.Editor.UngroupPivot(T(w), F(T(w), "Miasto2"), [Item(T(w), "Miasto2", "Grupuj2")]),
        ["hand/08-last-off"] = w => w.Editor.UngroupPivot(T(w), F(T(w), "Miasto2"), [Item(T(w), "Miasto2", "Moja grupa")]),
        ["hand/04-new-town"] = w =>
        {
            Type(w, "B3", CellValue.Of("Hel"));
            w.Editor.RefreshPivot(T(w));
        },
        ["slicers2/02-sheet-copied~"] = w => w.Editor.CopySheet(w.Sheet("Raport")!, 2),
        ["slicers2/03-copy-chosen"] = w => w.Editor.SelectInSlicer(w.Sheet("Raport (2)")!.Slicers[0], [.. w.SlicerButtons(w.Sheet("Raport (2)")!.Slicers[0]).Where(b => b.Selected && b.Text != "Wschód").Select(b => b.Item)]),
        ["slicers2/04-sheet-deleted"] = w => w.Editor.DeleteSheet(w.Sheet("Raport")!),
        ["groups3/05-grouped-with-blank!"] = w => Again(w, "P2", 0, 0),
        ["groups3/06-limits-with-blank!"] = w => Again(w, "P3", 3, 12, 4),
        ["charts2/02-columns-only"] = w => w.Editor.SetPivot(T(w).Place(F(T(w), "Produkt"), C)),
        ["charts2/03-values-in-rows"] = w => w.Editor.SetPivot(T(w).AddValue(F(T(w), "Sztuk"), name: "S").Place(PivotTable.Values, R)),
        ["charts2/05-renamed"] = w =>
        {
            w.Editor.RenamePivot(T(w), "Inna 'nazwa'");
            w.Editor.RenameSheet(w.Sheet("Mój raport 1")!, "Raport");
        },
        ["charts2/06-cleared"] = w => w.Editor.SetPivot(T(w).Emptied()),
        ["slicers/03-on-free-field"] = w => w.Editor.AddSlicer(T(w, "Raport1"), F(T(w), "Handlowiec"), w.Sheet("Raport")!, w.Sheet("Raport")!.Drawings[0].Anchor),
        ["slicers/04-free-chosen"] = w => w.Editor.SelectInSlicer(w.Sheet("Raport")!.Slicers[1], [.. Without(T(w, "Raport1"), "Handlowiec", "Lis", "Nowak")]),
        ["slicers/10-timeline-chosen"] = w => w.Editor.SelectInTimeline(w.Sheet("Raport")!.Timelines[0], new DateTime(2024, 3, 1), new DateTime(2024, 8, 31)),
        ["slicers/12-timeline-second-table"] = w => w.Editor.SetTimelineFilter(w.TimelineFilters[0] with { Tables = [T(w, "Raport1").Key, T(w, "Raport2").Key] }),
        ["slicers/13-timeline-cleared"] = w => w.Editor.SelectInTimeline(w.Sheet("Raport")!.Timelines[0], null, null),
        ["slicers/14-slicer-deleted"] = w => w.Editor.DeleteSlicer(w.Sheet("Raport")!, "Handlowiec"),
    };

    /// <summary>Where our files go (BN_PIVOT_OURS: to open them in Excel later).</summary>
    public static string Ours => Environment.GetEnvironmentVariable("BN_PIVOT_OURS") ?? Path.Combine(ExcelTruthTests.Output, "ours");

    [ExcelFact]
    public void Edits_come_out_as_in_Excel()
    {
        var folder = ExcelTruthTests.Folder!;
        var only = Environment.GetEnvironmentVariable("BN_PIVOT_ONLY");
        var report = new StringBuilder();
        int good = 0, bad = 0, cells = 0;
        var all = Steps.Select(x => (x.Key, Do: (Action<Workbook>)(w =>
        {
            var place = w.PivotTables.First();
            var next = x.Value(place.Table);
            if (next != place.Table) w.Editor.SetPivot(next);
        }))).Concat(Actions.Select(x => (x.Key, Do: x.Value)));
        foreach (var (key, change) in all)
        {
            // "!": from the same file, not from the one before; "~": Excel loses the marks of the filter buttons
            var step = key.TrimEnd('!', '~');
            if (only is not null && !only.Split(',').Any(o => step.Contains(o, StringComparison.OrdinalIgnoreCase))) continue;
            var (dir, name) = (step.Split('/')[0], step.Split('/')[1]);
            var after = Path.Combine(folder, dir, name + ".xlsx");
            var files = Directory.GetFiles(Path.Combine(folder, dir), "*.xlsx").Order(StringComparer.Ordinal).ToArray();
            var at = Array.IndexOf(files, after);
            if (at < 0) throw new InvalidOperationException(step);
            var findings = new List<string>();
            try
            {
                Step(files[key.EndsWith('!') ? at : Math.Max(0, at - 1)], after, change, Path.Combine(Ours, dir, name + ".xlsx"), findings, ref cells);
            }
            catch (Exception e)
            {
                findings.Add($"{e.GetType().Name} {e.Message} {e.StackTrace?.Split('\n').FirstOrDefault(l => l.Contains("Pivot"))?.Trim()}");
            }
            if (key.EndsWith('~')) findings.RemoveAll(f => f.EndsWith(" button", StringComparison.Ordinal) && f.Contains(" | ours ") && !f.StartsWith("undo", StringComparison.Ordinal));
            if (findings.Count == 0) good++;
            else
            {
                bad++;
                report.AppendLine($"== {step}: {findings.Count}");
                foreach (var f in findings.Take(int.TryParse(Environment.GetEnvironmentVariable("BN_PIVOT_TAKE"), out var take) ? take : 6)) report.AppendLine("   " + f);
            }
        }
        report.Insert(0, $"{good} good, {bad} with differences, {cells} cells\n");
        File.WriteAllText(Path.Combine(ExcelTruthTests.Output, "truth.txt"), report.ToString());
        Assert.True(bad == 0, report.ToString());
    }

    /// <summary>Excel refreshed these files last: reading the sources again must change nothing.</summary>
    [ExcelFact]
    public void Refreshing_changes_nothing() => ExcelFiles.Compare("refresh", (string file, ref int cells) =>
    {
        var findings = new List<string>();
        using var w = Sheet.SheetCorpus.Open(file);
        using var excel = Sheet.SheetCorpus.Open(file);
        try
        {
            w.Editor.PivotsMayCover = true;
            w.Editor.PivotsToday = File.GetLastWriteTime(file).Date;
            foreach (var (table, reason) in w.Editor.RefreshPivots()) findings.Add($"{table}: {reason}");
            Same(excel, w, findings, ref cells);
        }
        catch (Exception e)
        {
            findings.Add($"{e.GetType().Name} {e.Message} {e.StackTrace?.Split('\n').FirstOrDefault(l => l.Contains("Pivot"))?.Trim()}");
        }
        return findings;
    });

    private static void Step(string before, string after, Action<Workbook> change, string to, List<string> findings, ref int cells)
    {
        using var w = Sheet.SheetCorpus.Open(before);
        foreach (var s in w.Sheets) s.EnsureLoaded();
        change(w);
        Directory.CreateDirectory(Path.GetDirectoryName(to)!);
        File.WriteAllBytes(to, w.ToBytes());
        using var ours = Sheet.SheetCorpus.Open(to);
        using var excel = Sheet.SheetCorpus.Open(after);
        Same(excel, ours, findings, ref cells);
        if (!w.Editor.CanUndo) return;
        // and back again: the cells Excel had saved before
        while (w.Editor.CanUndo) w.Editor.Undo();
        using var first = Sheet.SheetCorpus.Open(before);
        var undone = new List<string>();
        Same(first, w, undone, ref cells);
        findings.AddRange(undone.Select(f => "undo: " + f));
    }

    /// <summary>All pivot tables of two workbooks: cells, lines, settings.</summary>
    internal static void Same(Workbook excel, Workbook ours, List<string> findings, ref int cells)
    {
        foreach (var s in excel.Sheets.Concat(ours.Sheets)) s.EnsureLoaded();
        string[] filtersX = [.. Slicers(excel)], filtersY = [.. Slicers(ours)];
        findings.AddRange(filtersX.Except(filtersY).Select(x => "slicers: " + x + " | not ours").Concat(filtersY.Except(filtersX).Select(x => "slicers: only ours " + x)));
        foreach (var s in excel.Sheets)
        {
            s.EnsureLoaded();
            var o = ours.Sheet(s.Name);
            if (o is null)
            {
                findings.Add($"no sheet {s.Name}");
                continue;
            }
            o.EnsureLoaded();
            foreach (var (a, b) in Charts(excel, s).Zip(Charts(ours, o)))
                foreach (var (x, y) in a.Zip(b))
                    if (x != y) findings.Add($"{s.Name} chart: {x} | ours {y}");
            foreach (var r in (IEnumerable<ConditionalFormat>)s.Rules)
                if (r.Pivot && (o.Rules.IndexOf(x => x.Priority == r.Priority) is var at && at < 0 ? "none" : string.Join(' ', (IEnumerable<CellRange>)o.Rules[at].Ranges)) is var mine && mine != string.Join(' ', (IEnumerable<CellRange>)r.Ranges)) findings.Add($"{s.Name} rule {r.Priority}: {string.Join(' ', (IEnumerable<CellRange>)r.Ranges)} | ours {mine}");
            if (s.Pivots.Count != o.Pivots.Count) findings.Add($"{s.Name}: {s.Pivots.Count} pivot tables, ours {o.Pivots.Count}");
            foreach (var p in (IEnumerable<PivotArea>)s.Pivots)
            {
                if (o.Pivots.IndexOf(x => x.Name == p.Name) is not (>= 0 and var i) || p.State?.Value is not { } x || o.Pivots[i].State?.Value is not { } y)
                {
                    findings.Add($"{p.Name}: not there");
                    continue;
                }
                if (o.Pivots[i].Range != p.Range) findings.Add($"{p.Name}: at {p.Range}, ours at {o.Pivots[i].Range}");
                foreach (var d in Settings(x.Table, y.Table)) findings.Add($"{p.Name}: {d}");
                var area = p.Range with { Right = Math.Max(p.Range.Right, o.Pivots[i].Range.Right) + 4, Bottom = Math.Max(p.Range.Bottom, o.Pivots[i].Range.Bottom) + 3 };
                for (var row = area.Top; row <= area.Bottom; row++)
                    for (var column = area.Left; column <= area.Right; column++)
                    {
                        cells++;
                        string a = ExcelTruthTests.Show(s, row, column), b = ExcelTruthTests.Show(o, row, column);
                        if (a != b && !ExcelTruthTests.Close(s.Value(row, column), o.Value(row, column), a, b)) findings.Add($"{p.Name} {new CellRef(row, column)}: {a} | ours {b}");
                    }
            }
        }
    }

    /// <summary>What the charts of a sheet show: every formula and point, one text each.</summary>
    internal static IEnumerable<List<string>> Charts(Workbook w, Worksheet s)
    {
        foreach (var d in (IEnumerable<SheetDrawing>)s.Drawings)
        {
            if (d.Kind != DrawingKind.Chart || d.Target is not { } part) continue;
            var list = new List<string> { PivotCharts.SourceOf(w.ChartXml(part)).ToString()! };
            foreach (var ser in Xml.XmlParser.Parse(w.ChartXml(part)).Descendants().Where(e => e.Name == "c:ser"))
            {
                list.Add($"series {ser.Child("c:idx")!["val"]} {ser.Child("c:order")!["val"]} {ser.Child("c:spPr")?.Descendants().FirstOrDefault(e => e.Name is "a:schemeClr" or "a:srgbClr")?["val"]} {ser.ChildrenNamed("c:dPt").Count()}");
                foreach (var e in ser.Descendants())
                    if (e.Name is "c:f" or "c:formatCode") list.Add(e.Text);
                    else if (e.Name == "c:ptCount") list.Add("points " + e["val"]);
                    else if (e.Name == "c:lvl") list.Add("level");
                    else if (e.Name == "c:pt") list.Add(e["idx"] + ": " + (double.TryParse(e.Child("c:v")!.Text, System.Globalization.CultureInfo.InvariantCulture, out var n) ? n.ToString("G11", System.Globalization.CultureInfo.InvariantCulture) : e.Child("c:v")!.Text));
            }
            yield return list;
        }
    }

    private static IEnumerable<string> Slicers(Workbook w)
    {
        string Tables(Seq<int> keys) => string.Join(' ', ((IEnumerable<int>)keys).Select(k => w.Pivot(k) is { } p ? p.Sheet.Name + "!" + p.Table.Name : "gone").Order());
        foreach (var s in w.Sheets)
        {
            foreach (var x in (IEnumerable<SheetSlicer>)s.Slicers) yield return $"{s.Name} {x.Name} {x.Filter}: {string.Join(' ', w.SlicerButtons(x).Select(b => b.Text + (b.Selected ? "+" : "-") + (b.HasData ? "" : "0")))}";
            foreach (var x in (IEnumerable<SheetTimeline>)s.Timelines) yield return $"{s.Name} {x.Name} {x.Level}";
        }
        foreach (var f in (IEnumerable<SlicerFilter>)w.SlicerFilters) yield return $"{f.Name} {f.FieldName} {f.CrossFilter} {f.Descending}: {Tables(f.Tables)}";
        foreach (var f in (IEnumerable<TimelineFilter>)w.TimelineFilters) yield return $"{f.FieldName} {f.From:d} {f.To:d}: {Tables(f.Tables)}";
    }

    private static IEnumerable<string> Settings(PivotTable x, PivotTable y)
    {
        if (x.Fields.Count != y.Fields.Count) yield return $"{x.Fields.Count} fields, ours {y.Fields.Count}";
        for (var i = 0; i < Math.Min(x.Fields.Count, y.Fields.Count); i++)
            if (Text(x, i) is var a && Text(y, i) is var b && a != b) yield return $"field {x.NameOf(i)}: {Difference(a, b)}";
        if (x.RowFields != y.RowFields || x.ColumnFields != y.ColumnFields || x.PageFields != y.PageFields) yield return "axes differ";
        if (x.ValueFields.Map(v => v with { BaseField = Math.Max(0, v.BaseField), BaseItem = 0, FormatId = null }) != y.ValueFields.Map(v => v with { BaseField = Math.Max(0, v.BaseField), BaseItem = 0, FormatId = null })) yield return $"values: {string.Join("; ", (IEnumerable<PivotValueField>)x.ValueFields)} | ours {string.Join("; ", (IEnumerable<PivotValueField>)y.ValueFields)}";
        if (x.Filters != y.Filters) yield return $"filters: {string.Join("; ", (IEnumerable<PivotFilter>)x.Filters)} | ours {string.Join("; ", (IEnumerable<PivotFilter>)y.Filters)}";
        if (x.Options != y.Options) yield return $"options: {x.Options} | ours {y.Options}";
        if (x.Style != y.Style) yield return $"style: {x.Style} | ours {y.Style}";
        // formats of parts: the same places in the lists of items (those of charts Excel writes for every series)
        string[] marksX = [.. x.Marks.Where(m => m.List != "x:chartFormats").Select(m => m.Write(x) ?? "gone")], marksY = [.. y.Marks.Where(m => m.List != "x:chartFormats").Select(m => m.Write(y) ?? "gone")];
        if (marksX.Length != marksY.Length) yield return $"{marksX.Length} formats of parts, ours {marksY.Length}";
        else if (marksX.Zip(marksY).FirstOrDefault(m => m.First != m.Second) is { First: not null } other) yield return $"format of a part: {other.First} | ours {other.Second}";
        if (x.Form != y.Form) yield return $"form: {x.Form} | ours {y.Form}";

        static string Difference(string a, string b)
        {
            var at = a.Zip(b).TakeWhile(x => x.First == x.Second).Count();
            return $"…{a[Math.Max(0, at - 25)..Math.Min(a.Length, at + 60)]} | ours …{b[Math.Max(0, at - 25)..Math.Min(b.Length, at + 60)]}";
        }

        static string Text(PivotTable t, int i)
        {
            var f = t.Fields[i];
            return $"{f.Caption} {f.Axis} {f.Sort} {f.SortValue} {string.Join(',', ((IEnumerable<PivotCoordinate>)f.SortAt).Select(c => t.ItemText(c.Field, c.Item)))} {f.Subtotals} {f.SubtotalCaption} {(f.Axis is PivotAxis.None ? "" : $"{f.Compact} {f.Outline} {f.SubtotalOnTop} {f.BlankLine} {f.RepeatLabels} {f.SeveralPageItems}")} {f.ShowEmptyItems} {f.NumberFormat} "
                + string.Join(' ', ((IEnumerable<PivotItem>)f.Items).Select(x => $"{t.Cache.Items(i)[x.Item].Cell}{(x.Hidden ? "h" : "")}{(x.Collapsed ? "c" : "")}{(x.Missing ? "m" : "")}{x.Caption}"));
        }
    }
}
