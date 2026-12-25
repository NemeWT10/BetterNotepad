using BetterNotepad.Sheet.Storage;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Sheet.Wpf.Printing;

/// <summary>Which cells of a sheet are printed: the print areas, or from A1 to the last thing that can be seen.</summary>
internal static class PrintedRange
{
    /// <summary>A range of whole rows or columns ends where the sheet does.</summary>
    public static CellRange Clipped(PrintSource source, CellRange r)
    {
        if (r.Bottom < CellRef.MaxRows - 1 && r.Right < CellRef.MaxColumns - 1) return r;
        var used = source.Everything ?? new CellRange(0, 0, 0, 0);
        return new CellRange(r.Top, r.Left, r.Bottom == CellRef.MaxRows - 1 ? Math.Max(r.Top, used.Bottom) : r.Bottom, r.Right == CellRef.MaxColumns - 1 ? Math.Max(r.Left, used.Right) : r.Right);
    }

    /// <summary>Rows and columns repeated on every page.</summary>
    public static (Band? Rows, Band? Columns) Titles(Worksheet sheet)
    {
        Band? rows = null, columns = null;
        foreach (var r in Named(sheet, DefinedName.PrintTitles))
            if (r is { Left: 0, Right: CellRef.MaxColumns - 1 }) rows = new Band(r.Top, r.Bottom);
            else if (r is { Top: 0, Bottom: CellRef.MaxRows - 1 }) columns = new Band(r.Left, r.Right);
        return (rows, columns);
    }

    /// <summary>The ranges a built-in name stands for.</summary>
    public static List<CellRange> Named(Worksheet sheet, string name)
    {
        var found = new List<CellRange>();
        var formula = ((IEnumerable<DefinedName>)sheet.Workbook.Names).FirstOrDefault(n => n.Sheet == sheet && string.Equals(n.Name, name, StringComparison.OrdinalIgnoreCase))?.Formula ?? "";
        for (int i = 0, from = 0, quotes = 0; i <= formula.Length; i++)
        {
            if (i < formula.Length && formula[i] == '\'') quotes++;
            if (i < formula.Length && (formula[i] != ',' || quotes % 2 != 0)) continue;
            var part = formula.AsSpan(from, i - from);
            if (CellRange.Parse(part[(part.LastIndexOf('!') + 1)..].Trim()) is { } r) found.Add(r);
            from = i + 1;
        }
        return found;
    }

    /// <summary>From A1 to the last cell with content, a fill or a line, the last drawing, and the end of text that runs over; null when the sheet is empty.</summary>
    public static CellRange? Everything(Worksheet sheet)
    {
        int bottom = -1, right = -1;
        void Reach(int row, int column) => (bottom, right) = (Math.Max(bottom, row), Math.Max(right, column));

        if (sheet.UsedRange is { } used) Reach(used.Bottom, used.Right);
        var styles = sheet.Workbook.Styles;
        var visible = new Dictionary<int, bool>();
        var store = sheet.Store;
        for (var i = 0; i < store.ChunkCount; i++)
            for (var row = store.Chunks[i].Start; row < store.Chunks[i].End; row++)
            {
                var cells = store.Row(row);
                for (var k = cells.Length - 1; k >= 0 && (row > bottom || cells[k].Column > right); k--)
                {
                    int id = cells[k].Style;
                    if (!visible.TryGetValue(id, out var seen)) visible[id] = seen = !styles[id].Border.IsNone || !styles[id].Fill.IsNone;
                    if (seen) Reach(row, cells[k].Column);
                }
            }
        foreach (var t in sheet.Tables) Reach(t.Range.Bottom, t.Range.Right);
        foreach (var g in sheet.Sparklines)
            foreach (var s in g.Items) Reach(s.Cell.Row, s.Cell.Column);
        foreach (var m in sheet.Merges)
            if (m.Top <= bottom && m.Left <= right) Reach(m.Bottom, m.Right);
        foreach (var d in sheet.Drawings)
        {
            if (d.Hidden) continue;
            var a = d.Anchor;
            if (a.Kind == AnchorKind.TwoCell)
            {
                Reach(a.To.Row - (a.To.Y == 0 && a.To.Row > a.From.Row ? 1 : 0), a.To.Column - (a.To.X == 0 && a.To.Column > a.From.Column ? 1 : 0));
                continue;
            }
            double x = Office.Units.EmuPerPixel, left = a.Kind == AnchorKind.Absolute ? a.From.X / x : sheet.ColumnLeft(a.From.Column) + a.From.X / x, top = a.Kind == AnchorKind.Absolute ? a.From.Y / x : sheet.RowTop(a.From.Row) + a.From.Y / x;
            Reach(sheet.RowAt(Math.Max(0, top + a.Height / x - 1)), sheet.ColumnAt(Math.Max(0, left + a.Width / x - 1)));
        }
        return bottom < 0 ? null : new CellRange(0, 0, bottom, right);
    }

    /// <summary>The last column text of a row flows into on paper, starting in or before <paramref name="last"/>.</summary>
    public static int Overflow(SheetContent content, int top, int bottom, int last)
    {
        var furthest = last;
        for (var row = content.Sheet.Store.NextRow(top); row >= 0 && row <= bottom; row = content.Sheet.Store.NextRow(row + 1))
            if (content.Filled(row, last + 1, -1) is >= 0 and var column) furthest = Math.Max(furthest, End(content, row, column));
        return furthest;
    }

    /// <summary>The last column the text of a cell needs on paper when nothing stands in its way: its own unless it runs over.</summary>
    public static int End(SheetContent content, int row, int column)
    {
        var sheet = content.Sheet;
        if (!sheet.Store.TryGet(row, column, out var cell) || cell.Kind != CellKind.Text) return column;
        var style = sheet.Workbook.Styles[cell.Style];
        if (style.Alignment is not { Wrap: false, ShrinkToFit: false, Rotation: 0, Horizontal: HorizontalAlign.General or HorizontalAlign.Left } || sheet.IsRowHidden(row) || sheet.MergeAt(row, column) is not null) return column;
        if (content.Look(row, column) is not { ShowsText: true } look) return column;
        // in dots of the printer: what sticks out on the screen may well fit on paper
        var ratio = PrintGrid.ColumnRatio(content);
        var need = CellText.Measure(look.Text, new TextStyle(CellMetrics.Face(style.Font), Math.Round(CellMetrics.Px(style.Font.Size) * PrintGrid.Pixel), System.Windows.Media.Brushes.Black)) + CellMetrics.Padding * PrintGrid.Pixel;
        need -= Math.Round(sheet.ColumnPixels(column) * ratio);
        while (need > 0 && column + 1 < CellRef.MaxColumns) need -= Math.Round(sheet.ColumnPixels(++column) * ratio);
        return column;
    }

    /// <summary>Whether nothing can be seen in some cells: no content, fill, line or drawing, and no text running in from the left.</summary>
    public static bool IsBlank(SheetContent content, CellRange r)
    {
        var sheet = content.Sheet;
        var styles = sheet.Workbook.Styles;
        for (var row = sheet.Store.NextRow(r.Top); row >= 0 && row <= r.Bottom; row = sheet.Store.NextRow(row + 1))
        {
            var cells = sheet.Store.Row(row);
            for (var i = CellStore.LowerBound(cells, r.Left); i < cells.Length && cells[i].Column <= r.Right; i++)
                if (cells[i].Kind != CellKind.Blank || !styles[cells[i].Style].Border.IsNone || !styles[cells[i].Style].Fill.IsNone) return false;
            if (content.Filled(row, r.Left, -1) is >= 0 and var before && End(content, row, before) >= r.Left) return false;
        }
        foreach (var t in sheet.Tables)
            if (t.Range.Intersects(r)) return false;
        foreach (var g in sheet.Sparklines)
            foreach (var s in g.Items)
                if (r.Contains(s.Cell.Row, s.Cell.Column)) return false;
        foreach (var m in sheet.Merges)
            if (m.Intersects(r) && content.Look(m.Top, m.Left) is not null) return false;
        foreach (var d in sheet.Drawings)
        {
            if (d.Hidden) continue;
            var a = d.Anchor;
            if (a.Kind != AnchorKind.TwoCell || new CellRange(a.From.Row, a.From.Column, a.To.Row, a.To.Column).Intersects(r)) return false;
        }
        return true;
    }
}
