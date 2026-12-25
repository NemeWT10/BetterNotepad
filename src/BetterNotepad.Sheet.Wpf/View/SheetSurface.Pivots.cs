using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Sheet.Wpf.Drawing;

namespace BetterNotepad.Sheet.Wpf.View;

/// <summary>Where a dragged item of a report would go: a line before a row (or column), along the cells of the report.</summary>
internal readonly record struct InsertMark(bool Row, int Index, CellRange Along);

/// <summary>What is drawn over the cells for pivot tables: the frame of an empty report with a hint, and the line where a dragged item would go.</summary>
internal sealed partial class SheetSurface
{
    private InsertMark? _insertAt;

    public InsertMark? InsertAt
    {
        get => _insertAt;
        set
        {
            if (_insertAt == value) return;
            _insertAt = value;
            InvalidateOver();
        }
    }

    /// <summary>Empty reports: name, range, and what to do.</summary>
    public IReadOnlyList<(CellRange Range, string Title, string Hint)> EmptyReports { get; set; } = [];

    private void DrawEmptyReports(DrawingContext dc, Pane p)
    {
        foreach (var (range, title, hint) in EmptyReports)
        {
            var r = RectIn(range, p.Rows, p.Columns);
            if (r.Width <= 0 || r.Height <= 0) continue;
            var ink = Theme;
            var line = Math.Max(1, Math.Round(_ppd));
            var box = Mirror(new Rect(r.X - line / 2, r.Y - line / 2, r.Width, r.Height));
            dc.DrawRectangle(_paper.PaperBrush, ink.Pen(ink.Faint, line), box);
            if (box.Width < 60 * _ppd || box.Height < 40 * _ppd) continue;
            var scale = new TextScale(1, TextFormattingMode.Ideal);
            var room = box.Width - 24 * Scale;
            var text = _paper.IsDark ? Ink.Brush(_paper.Text) : Brushes.Black;
            var head = Txt.Make(title, 13 * Scale, text, scale, semi: true, maxWidth: room, align: TextAlignment.Center);
            var body = Txt.Make(hint, 12 * Scale, text, scale, align: TextAlignment.Center);
            (body.MaxTextWidth, body.MaxLineCount) = (Math.Max(1, room), 6);
            dc.PushClip(Frozen(new RectangleGeometry(box)));
            dc.PushOpacity(0.72);
            dc.DrawText(head, new Point(box.X + 12 * Scale, box.Y + 28 * Scale));
            dc.DrawText(body, new Point(box.X + 12 * Scale, box.Y + 28 * Scale + head.Height + 8 * Scale));
            dc.Pop();
            dc.Pop();
        }
    }

    private void DrawInsertMark(DrawingContext dc, Pane p)
    {
        if (_insertAt is not { } at) return;
        var area = RectIn(at.Along, p.Rows, p.Columns);
        var thick = Math.Round(3 * _ppd);
        var place = at.Row ? new Rect(area.X, p.Rows.ScreenOf(at.Index) - thick / 2, area.Width, thick) : new Rect(p.Columns.ScreenOf(at.Index) - thick / 2, area.Y, thick, area.Height);
        if (place.Width > 0 && place.Height > 0) dc.DrawRoundedRectangle(Theme.Mark, null, Mirror(place), thick / 2, thick / 2);
    }
}
