using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;

namespace BetterNotepad.Office.Tests.Sheet;

/// <summary>All of a workbook as text, to compare it with itself after undoing, redoing, saving and opening.</summary>
internal static class WorkbookState
{
    public static string? Reopened(Workbook w, string state, string what)
    {
        using var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture);
        again.DigitWidth = w.DigitWidth;
        SheetState.AssertWellFormed(again.Package);
        var names = again.Sheets.SelectMany(s => ((IEnumerable<SheetTable>)s.Tables).Select(t => t.Name)).Concat(((IEnumerable<DefinedName>)again.Names).Where(n => n.Sheet is null).Select(n => n.Name)).ToArray();
        Assert.Equal(names.Distinct(StringComparer.OrdinalIgnoreCase), names);
        foreach (var s in again.Sheets)
        {
            var areas = ((IEnumerable<SheetTable>)s.Tables).Select(t => t.Range).Concat(((IEnumerable<PivotArea>)s.Pivots).Select(p => p.Range)).Concat(s.Filter is { } f ? [f.Range] : []).ToArray();
            for (var i = 0; i < areas.Length; i++)
                for (var k = 0; k < i; k++) Assert.False(areas[i].Intersects(areas[k]), $"{s.Name}: {areas[i]} and {areas[k]} overlap");
        }
        foreach (var s in again.Sheets)
            foreach (var t in s.Tables)
            {
                // what Excel insists on: header cells and column names are the same, there is a row of data, totals cells say what the table says
                for (var i = 0; t.HasHeader && i < t.Columns.Count; i++) Assert.Equal(CellValue.Of(t.Columns[i].Name), s.Value(t.Range.Top, t.Range.Left + i));
                Assert.True(t.HasHeader || t.Filter is null, $"{s.Name}: a filter without a heading at {t.Range}");
                Assert.True(t.Body.Rows > 0 && t.Columns.Count == t.Range.Columns, $"{s.Name}: table {t.Range} with {t.Columns.Count} columns");
                for (var i = 0; t.HasTotals && i < t.Columns.Count; i++)
                {
                    Assert.True(s.HasFormula(t.Range.Bottom, t.Range.Left + i) == (t.Columns[i].Totals != TotalsFunction.None), $"{s.Name}: totals of {t.Columns[i].Name}");
                    if (t.Columns[i].Totals is not (TotalsFunction.None or TotalsFunction.Custom)) Assert.Contains($",{t.Name}[", s.Formula(t.Range.Bottom, t.Range.Left + i));
                }
            }
        return Differs(state, Of(again), what);
    }

    public static string? Differs(string a, string b, string what)
    {
        if (a == b) return null;
        string[] l = a.Split('\n'), r = b.Split('\n');
        var at = 0;
        while (at < l.Length && at < r.Length && l[at] == r[at]) at++;
        return $"{what}: line {at} differs\n  {(at < l.Length ? l[at] : "(end)")}\n  {(at < r.Length ? r[at] : "(end)")}";
    }

    public static string Of(Workbook w) => string.Concat(((IEnumerable<NamedStyle>)w.Styles.Named).Select(n => $"named {n.Name} {n.BuiltIn} {n.Applies} {n.Style.GetHashCode():X}\n")) + string.Join('\n', w.Sheets.Select(SheetState.Of)) + string.Join('\n', ((IEnumerable<DefinedName>)w.Names).Select(n => $"{n.Name} {n.Formula} {n.Sheet?.Name}").Order(StringComparer.Ordinal));
}
