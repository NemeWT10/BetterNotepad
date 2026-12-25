using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Sheet.Wpf.Drawing;

namespace BetterNotepad.Sheet.Wpf.View;

/// <summary>Notes that are always shown, beside their cells, and circles around values that are not allowed.</summary>
internal sealed partial class SheetSurface
{
    private static readonly Brush NoteBrush = Ink.Brush(Rgba.From(0xFF, 0xFF, 0xFF, 0xE1)), NoteInk = Ink.Brush(Rgba.Black);
    private static readonly Rgba NoteLine = Rgba.From(0xFF, 0x76, 0x76, 0x6A), Circle = Rgba.From(0xFF, 0xE0, 0x31, 0x31);
    private HashSet<CellRef> _circles = [];

    /// <summary>Cells whose values their validation does not allow.</summary>
    public HashSet<CellRef> Circles
    {
        get => _circles;
        set
        {
            _circles = value;
            InvalidateOver();
        }
    }

    /// <summary>The place of a note's box: as its file says, else a little to the right of its cell. Pixels of the sheet.</summary>
    internal Rect NoteBox(CellNote n)
    {
        if (n.Anchor.Count == 8)
        {
            double X(int i) => Layout.Columns.Offset(Math.Clamp(n.Anchor[i], 0, CellRef.MaxColumns)) + n.Anchor[i + 1] * Scale;
            double Y(int i) => Layout.Rows.Offset(Math.Clamp(n.Anchor[i], 0, CellRef.MaxRows)) + n.Anchor[i + 1] * Scale;
            var (left, top, right, bottom) = (X(0), Y(2), X(4), Y(6));
            if (right > left && bottom > top) return new Rect(left, top, right - left, bottom - top);
        }
        return new Rect(Layout.Columns.Offset(n.Cell.Column + 1) + 12 * Scale, Math.Max(0, Layout.Rows.Offset(n.Cell.Row) - 8 * Scale), 144 * Scale, 79 * Scale);
    }

    private void DrawNotes(DrawingContext dc, Pane p)
    {
        foreach (var n in _content!.Sheet.Notes)
        {
            if (!n.Visible || n.IsConversation) continue;
            var box = OnScreen(p, NoteBox(n));
            var cell = RectIn(new CellRange(n.Cell), p.Rows, p.Columns);
            if (!box.IntersectsWith(p.Area) && !Mirror(cell).IntersectsWith(p.Area)) continue;
            var pen = Frozen(new Pen(Ink.Brush(NoteLine), Math.Max(1, Math.Round(_ppd))));
            var corner = Mirrored ? Mirror(cell).TopLeft : cell.TopRight;
            dc.DrawLine(pen, corner, new Point(Mirrored ? box.Right : box.Left, box.Y + Math.Min(box.Height / 2, 10 * Scale)));
            dc.DrawRectangle(NoteBrush, pen, box);
            var room = Math.Round(4 * Scale);
            var runs = new StyledText[n.Text.Runs.Count];
            for (var i = 0; i < runs.Length; i++)
            {
                var f = n.Text.Runs[i].Font ?? new CellFont { Name = "Tahoma", Size = 9 };
                var ink = _content.Palette.Resolve(f.Color) is { } c ? Ink.Brush(c) : NoteInk;
                runs[i] = new StyledText(n.Text.Runs[i].Text, new TextStyle(CellMetrics.Face(f), CellMetrics.Px(f.Size) * Scale, ink, f.Underline, f.Strike, f.Script));
            }
            if (runs.Length == 0 || box.Width <= 2 * room) continue;
            dc.PushClip(Frozen(new RectangleGeometry(box)));
            CellText.Layout(runs, box.Width - 2 * room, true, Scale).Draw(dc, box.X + room, box.Y + room, box.Width - 2 * room, 0);
            dc.Pop();
        }
    }

    private void DrawCircles(DrawingContext dc, Pane p)
    {
        if (_circles.Count == 0) return;
        var pen = Frozen(new Pen(Ink.Brush(Circle), Math.Max(1, 1.6 * _ppd)));
        foreach (var c in _circles)
        {
            var r = Mirror(RectIn(_content!.MergeAt(c.Row, c.Column) ?? new CellRange(c), p.Rows, p.Columns));
            if (r.Width <= 0 || r.Height <= 0 || !r.IntersectsWith(p.Area)) continue;
            dc.DrawEllipse(null, pen, new Point(r.X + r.Width / 2, r.Y + r.Height / 2), r.Width / 2 + 2 * _ppd, r.Height / 2 + 1.5 * _ppd);
        }
    }
}
