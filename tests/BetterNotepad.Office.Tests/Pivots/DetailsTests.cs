using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;

namespace BetterNotepad.Office.Tests.Pivots;

/// <summary>From a report to its data, compared with the sheets Excel makes.</summary>
public class DetailsTests
{
    private static List<string> Rows(Worksheet s, bool sorted)
    {
        s.EnsureLoaded();
        var used = s.UsedRange!.Value;
        var rows = Enumerable.Range(0, used.Bottom + 1).Select(r => string.Join('|', Enumerable.Range(0, used.Right + 1).Select(c => s.Value(r, c) is { Kind: ValueKind.Number } v ? v.Number.ToString("G12", System.Globalization.CultureInfo.InvariantCulture) + s.Style(r, c).NumberFormat : s.Text(r, c).Text))).ToList();
        if (sorted) rows.Sort(1, rows.Count - 1, StringComparer.Ordinal);
        return rows;
    }

    [ExcelTheory]
    [InlineData("01-one-value", "Arkusz1", 0, 0)]
    [InlineData("02-row-total", "Arkusz2", 1, 4)]
    [InlineData("03-filtered-total", "Arkusz3", -1, 4)]
    public void Details_are_those_of_Excel(string file, string sheet, int row, int column)
    {
        var folder = ExcelTruthTests.Folder!;
        using var w = Sheet.SheetCorpus.Open(Path.Combine(folder, "details", file + ".xlsx"));
        foreach (var x in w.Sheets) x.EnsureLoaded();
        var place = w.PivotTables.First();
        var report = w.PivotReport(place.Table.Key)!;
        var at = report.Table;
        row = at.Top + report.HeaderRows + (row < 0 ? report.Rows.Count - 1 : row);
        var ours = w.Editor.ShowPivotDetails(place.Sheet, row, at.Left + report.LabelColumns + column);
        Assert.Equal(Rows(w.Sheet(sheet)!, true), Rows(ours, true));
        Assert.Equal(1, ours.Tables.Count);
        w.Editor.Undo();
        Assert.DoesNotContain(ours, w.Sheets);
    }

    [ExcelFact]
    public void Pages_are_those_of_Excel()
    {
        var folder = ExcelTruthTests.Folder!;
        using var excel = Sheet.SheetCorpus.Open(Path.Combine(folder, "details", "05-pages.xlsx"));
        using var w = Sheet.SheetCorpus.Open(Path.Combine(folder, "details", "04-empty-value.xlsx"));
        foreach (var x in w.Sheets) x.EnsureLoaded();
        w.Editor.SetPivot(w.PivotTables.First().Table.ClearFilters());
        var t = w.PivotTables.First().Table;
        var made = w.Editor.ShowPivotPages(t, t.Cache.FieldIndex("Handlowiec"));
        Assert.Equal(["Lis", "Kowalska", "Król", "Nowak", "Zając"], made.Select(s => s.Name));
        foreach (var s in made) Assert.Equal(Rows(excel.Sheet(s.Name)!, false), Rows(s, false));
    }
}
