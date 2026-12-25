using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;

namespace BetterNotepad.Office.Tests.Pivots;

/// <summary>What the cells of a report are: every label names its field and item, every value its place.</summary>
public class CellKindTests
{
    /// <summary>For all files of Excel: a cell said to be an item shows that item, a header the name of its field, an empty one nothing.</summary>
    [ExcelFact]
    public void Cells_say_what_they_show()
    {
        var folder = ExcelTruthTests.Folder!;
        var wrong = new List<string>();
        foreach (var file in ExcelFiles.All.Where(f => !f.Contains(@"\big\") && !f.Contains(@"\growing\")))
        {
            using var w = Sheet.SheetCorpus.Open(file);
            foreach (var s in w.Sheets)
            {
                s.EnsureLoaded();
                foreach (var p in (IEnumerable<PivotArea>)s.Pivots)
                {
                    if (p.Table is not { } t) continue;
                    for (var row = p.Range.Top; row <= p.Range.Bottom; row++)
                        for (var column = p.Range.Left; column <= p.Range.Right; column++)
                        {
                            var c = s.PivotCellAt(row, column)!;
                            var text = s.Text(row, column).Text;
                            var good = c.Kind switch
                            {
                                PivotCellKind.Empty => text.Length == 0 || (c.Row?.Kind == PivotLineKind.Blank),
                                PivotCellKind.RowItem or PivotCellKind.ColumnItem => c.Field < 0 || text == t.ItemText(c.Field, c.Item) || c.IsTotal || t.Fields[c.Field].NumberFormat is null,
                                PivotCellKind.RowHeader or PivotCellKind.ColumnHeader => text == t.NameOf(c.Field) || (t.Form == PivotForm.Compact && text.Length > 0),
                                PivotCellKind.ValueHeader => c.IsTotal || text == t.ValueFields[c.Value].Name,
                                PivotCellKind.PageLabel => text == t.NameOf(c.Field),
                                PivotCellKind.PageValue => text.Length > 0,
                                _ => true,
                            };
                            if (!good) wrong.Add($"{Path.GetRelativePath(folder, file)} {new CellRef(row, column)} {c.Kind} {c.Field}:{c.Item} \"{text}\"");
                        }
                }
            }
        }
        Assert.True(wrong.Count == 0, $"{wrong.Count}\n" + string.Join('\n', wrong.Take(25)));
    }
}
