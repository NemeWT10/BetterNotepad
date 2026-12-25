using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View.Input;
using BetterNotepad.Slides.Wpf.View.Objects;

namespace BetterNotepad.Slides.Wpf.View;

// Tables: selecting cells, rows and columns, dragging the lines between them.
public sealed partial class SlidesView
{
    /// <summary>The line of a table that is being dragged: across or upright, where it is now; points of the slide.</summary>
    internal (Point From, Point To)? BorderLine { get; set; }

    /// <summary>The table the caret or the selection is in, with the cells that count.</summary>
    private (TableShape Shape, CellRange Cells)? TableHere
    {
        get
        {
            if (Front is not { } page) return null;
            if (Editor.Selection.Text is { Text: { InCell: true } t } && page.Find(t.Shape) is TableShape a) return (a, new CellRange(t.Row, t.Column));
            return OnlyShape is TableShape s ? (s, Editor.Selection.Cells ?? new CellRange(0, 0, s.Table.Rows.Length - 1, s.Table.Columns.Length - 1)) : null;
        }
    }

    /// <summary>The cell of a table at a place of the slide (the first one of merged cells).</summary>
    internal (int Row, int Column)? CellAt(int table, Point page)
    {
        if (_scene?.Find(table) is not { Table: { } cells, Shape: TableShape t } piece || ShapeHits.ToLocal(piece, page) is not { } p) return null;
        // beside the table: the closest cell
        p = new Point(Math.Clamp(p.X, 0.5, Math.Max(0.5, piece.Width - 0.5)), Math.Clamp(p.Y, 0.5, Math.Max(0.5, piece.Height - 0.5)));
        return cells.HitTest(p) is { } c ? t.Table.Owner(c.Row, c.Column) : null;
    }

    /// <summary>Where in a table the pointer is: on a line between columns or rows, or at the edge where whole rows and columns are chosen.</summary>
    private (int Column, int Row, bool ChoosesColumn, bool ChoosesRow)? TableEdge(ShapeHit hit)
    {
        if (hit.Piece is not { Table: { } t } piece) return null;
        var near = 3.5 / _surface.Geometry.Scale;
        var p = hit.Local;
        if (CanEdit)
        {
            double x = 0, y = 0;
            for (var c = 0; c < t.ColumnWidths.Count; c++)
            {
                x += t.ColumnWidths[c];
                // the outermost line belongs to the frame of the selected table
                if (Math.Abs(p.X - x) <= near && t.HitTest(new Point(Math.Max(0, x - near - 0.5), p.Y)) != t.HitTest(new Point(Math.Min(piece.Width - 0.1, x + near + 0.5), p.Y))) return (c, -1, false, false);
            }
            for (var r = 0; r < t.RowHeights.Count; r++)
            {
                y += t.RowHeights[r];
                if (Math.Abs(p.Y - y) <= near && t.HitTest(new Point(p.X, Math.Max(0, y - near - 0.5))) != t.HitTest(new Point(p.X, Math.Min(piece.Height - 0.1, y + near + 0.5)))) return (-1, r, false, false);
            }
        }
        var edge = 5 / _surface.Geometry.Scale;
        if (!SelectedIds.Contains(piece.Shape.Id) || t.HitTest(p) is not { } cell) return null;
        if (p.Y < edge && p.X > edge) return (cell.Column, -1, true, false);
        if (p.X < edge && p.Y > edge) return (-1, cell.Row, false, true);
        return null;
    }

    private Cursor? TableCursor(ShapeHit hit) => hit.Piece.Shape is not TableShape || TableEdge(hit) is not { } e ? null : e.ChoosesColumn ? Cursors.ScrollS : e.ChoosesRow ? Cursors.ScrollE : e.Column >= 0 ? Cursors.SizeWE : Cursors.SizeNS;

    private bool PressTable(ShapeHit hit, Point at, ModifierKeys mods)
    {
        var table = (TableShape)hit.Piece.Shape;
        if (TableEdge(hit) is { } e)
        {
            if (e.ChoosesColumn || e.ChoosesRow)
            {
                SelectCells(table.Id, e.ChoosesColumn ? new CellRange(0, e.Column, table.Table.Rows.Length - 1, e.Column) : new CellRange(e.Row, 0, e.Row, table.Table.Columns.Length - 1));
                Begin(new LineChoiceDrag(this, at, table.Id, e.Column, e.Row));
            }
            else Begin(new TableLineDrag(this, at, hit.Piece, e.Column, e.Row));
            return true;
        }
        // at the outer edge the table as a whole is taken
        if (IsAtEdge(hit)) return false;
        // Shift goes on from the cell the caret is in
        if (!mods.HasFlag(ModifierKeys.Shift) || TableHere is not { } here || here.Shape.Id != table.Id || CellAt(table.Id, ToPage(at)) is not { } cell) return false;
        SelectCells(table.Id, CellRange.Between(here.Cells.FirstRow, here.Cells.FirstColumn, cell.Row, cell.Column));
        return true;
    }

    private Point ToPage(Point surface) => _surface.Geometry.ToPage(surface);

    internal void SelectCells(int table, CellRange cells)
    {
        if (Front is not { } page) return;
        if (Editor.Selection.Page != page.Part || Editor.Selection.Shapes is not [var one] || one != table) SelectShapes([table]);
        Editor.SelectCells(table, cells);
    }

    /// <summary>Arrow keys with cells selected: the caret goes back into one; with Shift the area grows.</summary>
    private bool MoveCells(Key key, bool extend)
    {
        if (Editor.Selection.Cells is not { } c || OnlyShape is not TableShape { Table: var t } s) return false;
        var (x, y) = Direction(key);
        if (extend)
        {
            SelectCells(s.Id, CellRange.Between(c.FirstRow, c.FirstColumn, Math.Clamp(c.LastRow + y, 0, t.Rows.Length - 1), Math.Clamp(c.LastColumn + x, 0, t.Columns.Length - 1)));
            return true;
        }
        var (row, column) = t.Owner(Math.Clamp(c.FirstRow + y, 0, t.Rows.Length - 1), Math.Clamp(c.FirstColumn + x, 0, t.Columns.Length - 1));
        Select(new TextRange(TextWalk.Start(new TextRef(Front!.Part, s.Id, row, column))));
        return true;
    }

    private void PaintBorderLine(DrawingContext dc, Skin skin)
    {
        if (BorderLine is not { } b) return;
        foreach (var pen in new[] { Handles.Edge(skin, Brushes.White, 1.5), skin.Pen(skin.Accent, 1.5) }) dc.DrawLine(pen, _surface.Geometry.ToView(b.From), _surface.Geometry.ToView(b.To));
    }

    /// <summary>Choosing several rows or columns by dragging along the edge.</summary>
    private sealed class LineChoiceDrag(SlidesView view, Point start, int table, int column, int row) : SlideDrag(view, start)
    {
        protected override void Move(Point at, ModifierKeys mods)
        {
            if (View.CellAt(table, ToPage(at)) is not { } cell || View.Front?.Find(table) is not TableShape { Table: var t }) return;
            View.SelectCells(table, column >= 0 ? CellRange.Between(0, column, t.Rows.Length - 1, cell.Column) : CellRange.Between(row, 0, cell.Row, t.Columns.Length - 1));
        }

        public override void Finish(Point at, ModifierKeys mods)
        {
        }
    }

    /// <summary>A line between two columns or under a row. The neighbor gives or takes the room; with Shift the whole table grows instead.</summary>
    private sealed class TableLineDrag(SlidesView view, Point start, IShapePiece piece, int column, int row) : SlideDrag(view, start)
    {
        private const double Least = 9;

        private double? _size;
        private bool _keeps;

        protected override bool ScrollsAtEdge => false;

        protected override void Move(Point at, ModifierKeys mods)
        {
            if (piece.Table is not { } t || ShapeHits.ToLocal(piece, ToPage(at)) is not { } p) return;
            if (column >= 0)
            {
                var left = t.ColumnWidths.Take(column).Sum();
                // the last column has no neighbor
                _keeps = !mods.HasFlag(ModifierKeys.Shift) && column + 1 < t.ColumnWidths.Count;
                var most = _keeps ? t.ColumnWidths[column] + t.ColumnWidths[column + 1] - Least : 10000;
                _size = Math.Clamp(p.X - left, Least, Math.Max(Least, most));
                Line(new Point(left + _size.Value, 0), new Point(left + _size.Value, piece.Height));
            }
            else
            {
                var top = t.RowHeights.Take(row).Sum();
                _size = Math.Max(Least, p.Y - top);
                Line(new Point(0, top + _size.Value), new Point(piece.Width, top + _size.Value));
            }
            View.Tip = (View.LengthText(_size.Value), new Point(at.X, at.Y + 30));
            View.Surface.RedrawTop();

            void Line(Point a, Point b) => View.BorderLine = (piece.ToPage.Transform(a), piece.ToPage.Transform(b));
        }

        public override void Finish(Point at, ModifierKeys mods)
        {
            View.BorderLine = null;
            if (_size is not { } s) View.Choose(piece.Shape.Id, false);
            else if (column >= 0) View.Edit(() => View.Editor.SetColumnWidth(piece.Shape.Id, column, ShapeFrame.Emu(s), _keeps));
            else View.Edit(() => View.Editor.SetRowHeight(piece.Shape.Id, row, ShapeFrame.Emu(s)));
        }

        public override void Cancel() => View.BorderLine = null;
    }
}
