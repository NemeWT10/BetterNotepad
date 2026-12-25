using System.Windows.Media;
using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Sheet.Wpf.Drawing;

/// <summary>Automatic row heights and column widths from real fonts, laid out exactly as cells are drawn. The workbook asks it after every edit.</summary>
public sealed class SheetMeasurer : ISheetMeasurer
{
    private const double MaxRow = 409.5;

    public double RowHeight(Worksheet sheet, int row)
    {
        var styles = sheet.Workbook.Styles;
        double px = Worksheet.PixelsOf(sheet.Defaults.RowHeight), normal = px;
        var cells = sheet.Store.Row(row);
        for (var i = 0; i < cells.Length; i++)
        {
            var cell = cells[i];
            var style = styles[cell.Style];
            var a = style.Alignment;
            // an empty cell counts with its font too, a merged one not at all
            var line = CellMetrics.LineHeight(style.Font);
            if (cell.Kind == CellKind.Blank || sheet.MergeAt(row, cell.Column) is not null)
            {
                if (style.Font.Size > styles.NormalFont.Size) px = Math.Max(px, line);
                continue;
            }
            var runs = Runs(sheet, row, cell, style);
            var width = sheet.ColumnPixels(cell.Column) - 2 * CellMetrics.Padding - 1 - (a.Indent > 0 ? a.Indent * CellMetrics.IndentStep(styles.NormalFont) : 0);
            var wraps = (a.Wrap || a.Horizontal is HorizontalAlign.Justify or HorizontalAlign.Distributed || a.Vertical is VerticalAlign.Justify or VerticalAlign.Distributed)
                && cell.Kind == CellKind.Text;
            if (a.Rotation == CellAlignment.Stacked)
            {
                px = Math.Max(px, line * runs.Sum(r => new System.Globalization.StringInfo(r.Text).LengthInTextElements));
                continue;
            }
            if (a.Rotation != 0)
            {
                var t = CellText.Layout(runs, double.PositiveInfinity, false, 1);
                var angle = Math.Abs(a.Rotation) * Math.PI / 180;
                px = Math.Max(px, Math.Ceiling(t.Width * Math.Sin(angle) + t.Height * Math.Cos(angle)) + 2 * CellMetrics.Padding + 1);
                continue;
            }
            if (sheet.ColumnPixels(cell.Column) == 0) continue;
            px = Math.Max(px, CellText.Layout(runs, wraps ? Math.Max(1, width) : double.PositiveInfinity, wraps, 1).Height);
        }
        px += BorderRoom(sheet, row);
        return px == normal ? sheet.Defaults.RowHeight : Math.Min(MaxRow, px * 72 / 96);
    }

    /// <summary>Thick lines above and below take room of their own: what they are wider than a gridline.</summary>
    private static int BorderRoom(Worksheet sheet, int row)
    {
        int below = 0, above = 0;
        foreach (var c in sheet.Store.Row(row))
        {
            var b = sheet.Workbook.Styles[c.Style].Border;
            below = Math.Max(below, LinePainter.Reach(b.Bottom.Kind, 1).Before - 1);
            above = Math.Max(above, LinePainter.Reach(b.Top.Kind, 1).Behind);
        }
        if (row + 1 < CellRef.MaxRows) foreach (var c in sheet.Store.Row(row + 1)) below = Math.Max(below, LinePainter.Reach(sheet.Workbook.Styles[c.Style].Border.Top.Kind, 1).Before - 1);
        if (row > 0) foreach (var c in sheet.Store.Row(row - 1)) above = Math.Max(above, LinePainter.Reach(sheet.Workbook.Styles[c.Style].Border.Bottom.Kind, 1).Behind);
        return Math.Max(0, below) + above;
    }

    public double ColumnWidth(Worksheet sheet, int column, int fromRow, int toRow)
    {
        double widest = 0;
        var styles = sheet.Workbook.Styles;
        for (var row = sheet.Store.NextRow(fromRow); row >= 0 && row <= toRow; row = sheet.Store.NextRow(row + 1))
        {
            if (!sheet.Store.TryGet(row, column, out var cell) || cell.Kind == CellKind.Blank || sheet.IsRowHidden(row)) continue;
            if (sheet.Merges.Count > 0 && sheet.MergeAt(row, column) is { } m && m.Left != m.Right) continue;
            var style = styles[cell.Style];
            double w = 0;
            if (sheet.Pivots.Count > 0 && sheet.PivotCellAt(row, column) is { } part)
            {
                // reports are bold and stepped in by their style, and have buttons
                var own = style;
                style = sheet.Look(row, column).Style;
                if (part.Expanded is not null) style = CellMarks.WithFoldRoom(style, own);
                // Excel leaves some room beside the numbers of a report: "Grand Total" is 5 pixels wider than its letters
                w = part.HasFilterButton ? 18 + 5 : 5;
            }
            var extra = w;
            w = 0;
            foreach (var line in Lines(Runs(sheet, row, cell, style), style.Alignment.Wrap)) w = Math.Max(w, line);
            if (style.Alignment.Rotation is not 0 and not CellAlignment.Stacked)
            {
                var angle = Math.Abs(style.Alignment.Rotation) * Math.PI / 180;
                w = Math.Ceiling(w * Math.Cos(angle) + CellMetrics.LineHeight(style.Font) * Math.Sin(angle));
            }
            if (style.Alignment.Indent > 0) w += style.Alignment.Indent * CellMetrics.IndentStep(styles.NormalFont);
            if (sheet.TableAt(row, column) is { HasHeader: true, Filter: not null } t && t.Range.Top == row || sheet.Filter is { } f && f.Range.Top == row
                && f.Range.Contains(row, column)) w += 17; // the arrow
            if (w > 0) w += extra;
            widest = Math.Max(widest, w);
        }
        return Math.Ceiling(widest);
    }

    /// <summary>Widths of the lines as they are typed (Alt + Enter), without wrapping.</summary>
    private static IEnumerable<double> Lines(StyledText[] runs, bool breaks)
    {
        double w = 0;
        foreach (var r in runs)
        {
            var from = 0;
            while (breaks && r.Text.IndexOf('\n', from) is var nl and >= 0)
            {
                yield return w + CellMetrics.CountedWidth(r.Text.AsSpan(from, nl - from), r.Style.Face, r.Style.Em);
                w = 0;
                from = nl + 1;
            }
            w += CellMetrics.CountedWidth(r.Text.AsSpan(from), r.Style.Face, r.Style.Em);
        }
        yield return w;
    }

    private static StyledText[] Runs(Worksheet sheet, int row, in Cell cell, CellStyle style)
    {
        if (cell.Kind == CellKind.Text && sheet.RichText(row, cell.Column) is { } rich) return [.. ((IEnumerable<TextRun>)rich.Runs).Select(r => new StyledText(r.Text, Of(r.Font ?? style.Font)))];
        var text = sheet.Workbook.Styles.FormatOf(cell.Style).Format(sheet.ValueOf(cell), sheet.Workbook.Culture, sheet.Workbook.Date1904).Text;
        return [new StyledText(text, Of(style.Font))];
    }

    private static TextStyle Of(CellFont f) => new(CellMetrics.Face(f), CellMetrics.Px(f.Size), Brushes.Black, f.Underline, f.Strike, f.Script);
}
