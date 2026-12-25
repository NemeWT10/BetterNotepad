using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.View.Input;
using BetterNotepad.Word.Wpf.View.Objects;

namespace BetterNotepad.Word.Wpf.View;

// Tables with the mouse: borders to drag, strips beside and above for selecting rows and columns, a plus between two of them.
public sealed partial class WordView
{
    internal enum TableZone { None, ColumnBorder, RowBorder, Row, Column, AddRow, AddColumn, Whole }

    /// <summary>What the pointer is on. <see cref="Index"/>: the row or column, for borders and pluses the line in front of it.</summary>
    internal readonly record struct TableSpot(TableZone Zone, int Index, TableBox Table, int Page);

    // the strips around a table, in screen units
    private const double Strip = 20, Grab = 4, PlusReach = 7;

    private TableSpot? _tableSpot;

    private TableSpot? TableAt(Point at)
    {
        if (Layout is not { } l || l.Document != Document || _options.Compact) return null;
        var (page, p) = _surface.ToPage(at);
        if (page < 0 || page >= l.Pages.Count) return null;
        var headers = InHeader;
        var tables = l.Pages[page].AllTables as IReadOnlyList<TableBox> ?? [.. l.Pages[page].AllTables];
        var k = _surface.Scale;
        // inner tables come later in the list and win
        for (var i = tables.Count - 1; i >= 0; i--)
        {
            var t = tables[i];
            // borders of tables in turned text are not for grabbing
            if (t.Map is not null || t.Rows.Count == 0 || Document.Outside(t.Story).Kind is StoryKind.Header or StoryKind.Footer != headers) continue;
            double left = (t.Bounds.Left - p.X) * k, top = (t.Bounds.Top - p.Y) * k;
            bool insideX = p.X >= t.Bounds.Left && p.X <= t.Bounds.Right, insideY = p.Y >= t.Bounds.Top && p.Y <= t.Bounds.Bottom;
            if (left is > 0 and < Strip + 4 && top is > 0 and < Strip + 4) return new TableSpot(TableZone.Whole, 0, t, page);
            if (left is > Grab and < Strip && p.Y >= t.Bounds.Top - PlusReach / k && p.Y <= t.Bounds.Bottom + PlusReach / k)
            {
                if (CanEdit)
                    foreach (var r in t.Rows)
                    {
                        if (r.Repeated) continue;
                        if (Math.Abs(p.Y - r.Bottom) * k < PlusReach && r.HasEnd) return new TableSpot(TableZone.AddRow, r.Row + 1, t, page);
                        if (r.Row == 0 && Math.Abs(p.Y - r.Top) * k < PlusReach) return new TableSpot(TableZone.AddRow, 0, t, page);
                    }
                foreach (var r in t.Rows)
                    if (!r.Repeated && p.Y >= r.Top && p.Y <= r.Bottom) return new TableSpot(TableZone.Row, r.Row, t, page);
            }
            if (top is > Grab and < Strip && t.Rows[0] is { Row: 0, HasStart: true } && p.X >= t.Bounds.Left - PlusReach / k && p.X <= t.Bounds.Right + PlusReach / k)
            {
                if (CanEdit)
                    for (var c = 0; c < t.ColumnEdges.Length; c++)
                        if (Math.Abs(p.X - t.ColumnEdges[c]) * k < PlusReach) return new TableSpot(TableZone.AddColumn, c, t, page);
                for (var c = 0; c + 1 < t.ColumnEdges.Length; c++)
                    if (p.X >= t.ColumnEdges[c] && p.X <= t.ColumnEdges[c + 1]) return new TableSpot(TableZone.Column, c, t, page);
            }
            if (!CanEdit) continue;
            if (insideY || top is >= 0 and < Grab)
                for (var c = 1; c < t.ColumnEdges.Length; c++)
                    if (Math.Abs(p.X - t.ColumnEdges[c]) * k < Grab && HasBorder(t, c, p.Y)) return new TableSpot(TableZone.ColumnBorder, c, t, page);
            if (insideX)
                foreach (var r in t.Rows)
                    if (!r.Repeated && r.HasEnd && Math.Abs(p.Y - r.Bottom) * k < Grab) return new TableSpot(TableZone.RowBorder, r.Row, t, page);
        }
        return null;

        // a cell over several columns has no border to grab in the middle
        static bool HasBorder(TableBox t, int edge, double y)
        {
            foreach (var r in t.Rows)
                foreach (var c in r.Cells)
                    if (y >= c.Bounds.Top && y <= c.Bounds.Bottom && c.Column < edge && c.Column + c.Span > edge) return false;
            return true;
        }
    }

    private Cursor? HoverTable(Point at)
    {
        var spot = TableAt(at);
        if (spot != _tableSpot)
        {
            _tableSpot = spot;
            _surface.RedrawTop();
        }
        return spot?.Zone switch
        {
            TableZone.ColumnBorder => Cursors.SizeWE, TableZone.RowBorder => Cursors.SizeNS, TableZone.AddRow or TableZone.AddColumn or TableZone.Whole => Cursors.Hand, TableZone.Row or TableZone.Column => Cursors.Arrow, _ => null,
        };
    }

    private void ForgetHover()
    {
        if (_tableSpot is not null)
        {
            _tableSpot = null;
            _surface.RedrawTop();
        }
        HideLinkCard();
    }

    private bool PressTable(Point at, int clicks)
    {
        if (TableAt(at) is not { } spot) return false;
        _page = spot.Page;
        var t = spot.Table;
        switch (spot.Zone)
        {
            case TableZone.ColumnBorder when clicks == 2:
                FitColumn(t, spot.Index - 1);
                break;
            case TableZone.ColumnBorder: Begin(new ColumnDrag(this, at, spot)); break;
            case TableZone.RowBorder: Begin(new RowDrag(this, at, spot)); break;
            case TableZone.AddRow: InsertAt(t, spot.Index, row: true); break;
            case TableZone.AddColumn: InsertAt(t, spot.Index, row: false); break;
            case TableZone.Whole: SelectCells(t, 0, t.Table.Rows.Length - 1, 0, int.MaxValue); break;
            case TableZone.Row or TableZone.Column: Begin(new CellsDrag(this, at, spot)); break;
        }
        return true;
    }

    /// <summary>Selects a rectangle of cells by rows and grid columns.</summary>
    internal void SelectCells(TableBox box, int top, int bottom, int left, int right)
    {
        if (Document.BlockAt(box.Story, box.Path) is not Table t) return;
        var grid = new TableGrid(t);
        if (CellIn(grid, Math.Min(top, bottom), left, first: true) is not { } a || CellIn(grid, Math.Max(top, bottom), right, first: false) is not { } b) return;
        var from = Document.FirstIn(box.Story, box.Path.CellOf(a.Row, a.Cell));
        var to = Document.LastIn(box.Story, box.Path.CellOf(b.Row, b.Cell));
        Select(new DocRange(from, to));
    }

    private static (int Row, int Cell)? CellIn(TableGrid grid, int row, int column, bool first)
    {
        var cells = grid.Table.Rows[Math.Clamp(row, 0, grid.Table.Rows.Length - 1)].Cells;
        var at = grid.Table.Rows[Math.Clamp(row, 0, grid.Table.Rows.Length - 1)].Props.GridBefore;
        for (var c = 0; c < cells.Length; c++)
        {
            at += cells[c].Props.Span;
            if (at > column || c == cells.Length - 1) return (Math.Clamp(row, 0, grid.Table.Rows.Length - 1), c);
        }
        return null;
    }

    private void InsertAt(TableBox box, int index, bool row)
    {
        if (!Writable()) return;
        var count = row ? box.Table.Rows.Length : box.ColumnEdges.Length - 1;
        var after = index > 0;
        var at = Math.Min(after ? index - 1 : 0, count - 1);
        ForgetHover();
        Edit(() => Editor.Group(EditKind.Table, () =>
        {
            var grid = new TableGrid((Table)Document.BlockAt(box.Story, box.Path));
            if ((row ? CellIn(grid, at, 0, true) : CellIn(grid, 0, at, false)) is not { } cell) return;
            Editor.Select(Document.FirstIn(box.Story, box.Path.CellOf(cell.Row, cell.Cell)));
            if (row) Editor.InsertRows(after);
            else Editor.InsertColumns(after);
        }));
    }

    /// <summary>A double click on a border makes the column as wide as its longest line.</summary>
    private void FitColumn(TableBox box, int column)
    {
        double need = 0;
        foreach (var row in box.Rows)
            foreach (var c in row.Cells)
                if (c.Column == column && c.Span == 1)
                    foreach (var line in _host.Pages[_page].AllLines)
                        if (ReferenceEquals(line.Paragraph.Cell, c)) need = Math.Max(need, line.Right - line.Paragraph.ColumnLeft + c.Bounds.Width - c.Content.Width);
        if (need < 8) return;
        var widths = WidthsOf(box);
        widths[column] = need + 1;
        SetWidths(box, widths);
    }

    internal static double[] WidthsOf(TableBox box)
    {
        var w = new double[box.ColumnEdges.Length - 1];
        for (var i = 0; i < w.Length; i++) w[i] = box.ColumnEdges[i + 1] - box.ColumnEdges[i];
        return w;
    }

    internal void SetWidths(TableBox box, double[] widths)
    {
        if (!Writable()) return;
        // the table may stand in another text than the caret
        if (Editor.Selection.Story != box.Story) Editor.Select(Document.FirstIn(box.Story, box.Path.CellOf(0, 0)));
        Edit(() => Editor.SetColumnWidths(box.Path, widths));
    }

    private void PaintTableParts(DrawingContext dc, Skin skin)
    {
        if (_drag is not null || _tableSpot is not { } s || s.Page >= _surface.Stack.Count || Layout?.Document != Document) return;
        var t = _surface.ToSurface(s.Page, s.Table.Bounds);
        switch (s.Zone)
        {
            case TableZone.AddRow:
                var row = s.Table.Rows.FirstOrDefault(r => !r.Repeated && r.Row == Math.Max(0, s.Index - 1));
                if (row is null) return;
                var y = Math.Round(_surface.ToSurface(s.Page, new Point(0, s.Index == 0 ? row.Top : row.Bottom)).Y);
                dc.DrawRectangle(skin.Accent, null, new Rect(t.Left - 6, y - 1, t.Width + 6, 2));
                Plus(new Point(t.Left - 13, y));
                break;
            case TableZone.AddColumn:
                var x = Math.Round(_surface.ToSurface(s.Page, new Point(s.Table.ColumnEdges[s.Index], 0)).X);
                dc.DrawRectangle(skin.Accent, null, new Rect(x - 1, t.Top - 6, 2, t.Height + 6));
                Plus(new Point(x, t.Top - 13));
                break;
            case TableZone.Row when s.Table.Rows.FirstOrDefault(r => !r.Repeated && r.Row == s.Index) is { } r:
                var a = _surface.ToSurface(s.Page, new Rect(0, r.Top, 1, r.Bottom - r.Top));
                dc.DrawRoundedRectangle(skin.Accent, null, new Rect(t.Left - 9, a.Y + 2, 4, Math.Max(2, a.Height - 4)), 2, 2);
                break;
            case TableZone.Column:
                var b = _surface.ToSurface(s.Page, new Rect(s.Table.ColumnEdges[s.Index], 0, s.Table.ColumnEdges[s.Index + 1] - s.Table.ColumnEdges[s.Index], 1));
                dc.DrawRoundedRectangle(skin.Accent, null, new Rect(b.X + 2, t.Top - 9, Math.Max(2, b.Width - 4), 4), 2, 2);
                break;
            case TableZone.Whole:
                var corner = new Rect(Math.Round(t.Left - 20), Math.Round(t.Top - 20), 16, 16);
                var own = Skin.Of(this); // a small plate of the theme, not of the page
                dc.DrawRoundedRectangle(own.Surface, own.Pen(own.Accent, 1.2), corner, 4, 4);
                Office.Wpf.Icons.IconArt.Draw(dc, "table", new Point(corner.X + 2, corner.Y + 2), 12, own, TextScale.Of(this).Dpi, own.Accent);
                break;
        }

        void Plus(Point at)
        {
            at = new Point(Math.Round(at.X) + 0.5, Math.Round(at.Y) + 0.5);
            dc.DrawEllipse(skin.AccentFill, skin.Pen(skin.Surface, 1.5), at, 8, 8);
            var pen = skin.Pen(skin.OnAccent, 1.6);
            dc.DrawLine(pen, new Point(at.X - 3.5, at.Y), new Point(at.X + 3.5, at.Y));
            dc.DrawLine(pen, new Point(at.X, at.Y - 3.5), new Point(at.X, at.Y + 3.5));
        }
    }

    /// <summary>Selecting whole rows or columns by dragging over the strip beside or above the table.</summary>
    private sealed class CellsDrag(WordView view, Point start, TableSpot spot) : Drag(view, start)
    {
        public override void Start() => Select(spot.Index);

        private void Select(int to)
        {
            if (spot.Zone == TableZone.Row) View.SelectCells(spot.Table, spot.Index, to, 0, int.MaxValue);
            else View.SelectCells(spot.Table, 0, spot.Table.Table.Rows.Length - 1, Math.Min(spot.Index, to), Math.Max(spot.Index, to));
        }

        protected override void Move(Point at, ModifierKeys mods)
        {
            if (View.Shown is not { } l) return;
            var (page, p) = View.Surface.ToPage(at);
            if (page < 0 || page >= l.Pages.Count) return;
            var t = l.Pages[page].AllTables.FirstOrDefault(x => x.Path == spot.Table.Path && x.Story == spot.Table.Story);
            if (t is null) return;
            if (spot.Zone == TableZone.Row) Select((t.Rows.LastOrDefault(r => !r.Repeated && r.Top <= p.Y) ?? t.Rows[0]).Row);
            else Select(Math.Clamp(Array.FindLastIndex(t.ColumnEdges, e => e <= p.X), 0, t.ColumnEdges.Length - 2));
        }

        public override void Finish(Point at) => View.SelectionDone();
    }

    /// <summary>Moving a column border: the neighbor gives or takes the room; with Shift the table grows instead.</summary>
    private sealed class ColumnDrag(WordView view, Point start, TableSpot spot) : Drag(view, start)
    {
        private const double Least = 10;

        private readonly double[] _was = WidthsOf(spot.Table);
        private double[]? _now;

        protected override bool ScrollsAtEdge => false;

        protected override void Move(Point at, ModifierKeys mods)
        {
            var by = (at.X - From.X) / View.Surface.Scale;
            var w = (double[])_was.Clone();
            var i = spot.Index - 1;
            var last = i == w.Length - 1 || mods.HasFlag(ModifierKeys.Shift);
            by = Math.Clamp(by, Least - w[i], last ? 2000 : w[i + 1] - Least);
            if (last)
            {
                // the edge sticks to the margin
                var body = View.Shown!.Pages[spot.Page].Body.Right;
                var right = spot.Table.ColumnEdges[spot.Index] + by;
                if (i == w.Length - 1 && Math.Abs(right - body) * View.Surface.Scale < 6) by += body - right;
            }
            w[i] += by;
            if (!last) w[i + 1] -= by;
            _now = w;
            View.GuidePage = spot.Page;
            View.Guides.Clear();
            View.Guides.Add(new Guide(true, spot.Table.ColumnEdges[spot.Index] + by, 0, View.Shown!.Pages[spot.Page].Height));
            View.Tip = (string.Format(View.Labels.Culture, "{0:0.0#} cm", w[i] / 72 * 2.54), new Point(at.X, at.Y - 26));
            View.Preview(e =>
            {
                e.Select(e.Document.FirstIn(spot.Table.Story, spot.Table.Path.CellOf(0, 0)));
                e.SetColumnWidths(spot.Table.Path, w);
                return e.Caret;
            });
            View.Surface.RedrawTop();
        }

        public override void Finish(Point at)
        {
            Clear();
            View.EndPreview(show: _now is null);
            if (_now is not null) View.SetWidths(spot.Table, _now);
        }

        public override void Cancel()
        {
            Clear();
            View.EndPreview();
        }

        private void Clear()
        {
            View.Tip = null;
            View.Guides.Clear();
        }
    }

    /// <summary>Moving the lower border of a row; it never gets lower than its text.</summary>
    private sealed class RowDrag(WordView view, Point start, TableSpot spot) : Drag(view, start)
    {
        private double? _height;

        protected override bool ScrollsAtEdge => false;

        protected override void Move(Point at, ModifierKeys mods)
        {
            var row = spot.Table.Rows.First(r => !r.Repeated && r.Row == spot.Index);
            var h = Math.Max(4, row.Bottom - row.Top + (at.Y - From.Y) / View.Surface.Scale);
            _height = h;
            View.GuidePage = spot.Page;
            View.Guides.Clear();
            View.Guides.Add(new Guide(false, row.Top + h, 0, View.Shown!.Pages[Math.Min(spot.Page, View.Shown.Pages.Count - 1)].Width));
            View.Tip = (string.Format(View.Labels.Culture, "{0:0.0#} cm", h / 72 * 2.54), new Point(at.X + 44, at.Y - 18));
            View.Preview(e =>
            {
                Set(e, h);
                return e.Caret;
            });
            View.Surface.RedrawTop();
        }

        private void Set(DocumentEditor e, double h)
        {
            e.Select(e.Document.FirstIn(spot.Table.Story, spot.Table.Path.CellOf(spot.Index, 0)));
            e.SetRowHeight(h);
        }

        public override void Finish(Point at)
        {
            Clear();
            View.EndPreview(show: _height is null);
            if (_height is { } h)
                View.Commit(EditKind.Table, e =>
                {
                    var was = e.Selection;
                    Set(e, h);
                    e.Select(was);
                });
        }

        public override void Cancel()
        {
            Clear();
            View.EndPreview();
        }

        private void Clear()
        {
            View.Tip = null;
            View.Guides.Clear();
        }
    }
}
