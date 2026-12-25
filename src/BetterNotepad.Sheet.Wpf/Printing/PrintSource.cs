using BetterNotepad.Sheet.Storage;
using BetterNotepad.Sheet.Wpf.Geometry;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Sheet.Wpf.Printing;

/// <summary>
/// A sheet as the print view needs it again and again while settings change: what is costly to find out (where the sheet ends, what
/// is hidden) is found once. Good for as long as the cells are not edited.
/// </summary>
public sealed class PrintSource
{
    private readonly Lazy<CellRange?> _everything;
    private readonly Lazy<(List<AxisRun> Rows, List<AxisRun> Columns)> _hidden;

    public PrintSource(Worksheet sheet)
    {
        sheet.WaitLoaded();
        Sheet = sheet;
        sheet.Workbook.DigitWidth = Drawing.CellMetrics.DigitWidth(sheet.Workbook.Styles.NormalFont); // as a view sets it; there may be none
        Content = new SheetContent(sheet, 1);
        _everything = new(() => PrintedRange.Everything(sheet) is { } all ? all with { Right = PrintedRange.Overflow(Content, all.Top, all.Bottom, all.Right) } : null);
        _hidden = new(FindHidden);
    }

    public Worksheet Sheet { get; }

    internal SheetContent Content { get; }

    /// <summary>From A1 to the end of what can be seen, with text that runs over; null = an empty sheet.</summary>
    public CellRange? Everything => _everything.Value;

    /// <summary>Rows hidden by hand (not by a filter) inside a range, and hidden columns.</summary>
    internal (int Rows, int Columns) HiddenIn(CellRange r) => (Count(_hidden.Value.Rows, r.Top, r.Bottom), Count(_hidden.Value.Columns, r.Left, r.Right));

    private static int Count(List<AxisRun> runs, int first, int last) => runs.Sum(r => Math.Max(0, Math.Min(last, r.Last) - Math.Max(first, r.First) + 1));

    private (List<AxisRun>, List<AxisRun>) FindHidden()
    {
        List<AxisRun> rows = [], columns = [];
        for (var i = 0; i < Sheet.Store.ChunkCount; i++)
        {
            var c = Sheet.Store.Chunks[i];
            for (var k = 0; k < c.RowCount; k++)
            {
                if (!c.Rows[k].Has(RowFlags.Hidden) || c.Rows[k].Has(RowFlags.Filtered)) continue;
                var row = c.Start + k;
                double size = Worksheet.PixelsOf(Sheet.RowHeight(row));
                if (rows.Count > 0 && rows[^1].Last == row - 1 && rows[^1].Size == size) rows[^1] = rows[^1] with { Last = row };
                else rows.Add(new AxisRun(row, row, size));
            }
        }
        var digit = Sheet.Workbook.DigitWidth;
        foreach (var c in Sheet.Columns)
            if (c.Hidden) columns.Add(new AxisRun(c.First, c.Last, c.Width is > 0 and var w ? ColumnWidths.ToPixels(w, digit) : Sheet.DefaultColumnPixels));
        return (rows, columns);
    }

    /// <summary>The rows / columns that have another size on paper than on the sheet: left out, or hidden ones that are printed.</summary>
    internal List<AxisRun> Own(PrintSetup setup, bool column)
    {
        var skipped = column ? setup.SkippedColumns : setup.SkippedRows;
        var own = setup.ShowsHidden ? (column ? _hidden.Value.Columns : _hidden.Value.Rows).ToList() : [];
        foreach (var s in skipped)
        {
            // left out wins over shown again
            for (var i = own.Count - 1; i >= 0; i--)
            {
                var o = own[i];
                if (o.Last < s.First || o.First > s.Last) continue;
                own.RemoveAt(i);
                if (o.Last > s.Last) own.Insert(i, o with { First = s.Last + 1 });
                if (o.First < s.First) own.Insert(i, o with { Last = s.First - 1 });
            }
            own.Add(new AxisRun(s.First, s.Last, 0));
        }
        own.Sort((a, b) => a.First.CompareTo(b.First));
        return own;
    }
}
