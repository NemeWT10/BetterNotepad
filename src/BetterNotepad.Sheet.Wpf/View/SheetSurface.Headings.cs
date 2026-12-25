using System.Globalization;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Fonts;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.Geometry;
using BetterNotepad.Sheet.Wpf.Selecting;

namespace BetterNotepad.Sheet.Wpf.View;

/// <summary>Column letters, row numbers, the corner, the outline of grouped rows and columns, freeze and split lines.</summary>
internal sealed partial class SheetSurface
{
    private const double HeadHeight = 20, HeadFont = 12, OutlineStep = 13;

    /// <summary>The heading under the mouse (0-based), -1 = none.</summary>
    public (int Row, int Column) HoverHeading
    {
        get => _hoverHeading;
        set
        {
            if (_hoverHeading == value) return;
            _hoverHeading = value;
            InvalidateHeadings();
        }
    }

    private (int Row, int Column) _hoverHeading = (-1, -1);

    /// <summary>Headings grow with the zoom, but stay readable and never eat the view.</summary>
    private double HeadScale => Math.Clamp(Zoom, 0.7, 1.7) * _ppd;

    private void MeasureHeadings()
    {
        if (_content is null) return;
        if (!_content.Headings)
        {
            if (Layout.HeadingWidth != 0 || Layout.HeadingHeight != 0) Layout.SetHeadings(0, 0, 0, 0);
            return;
        }
        var last = Layout.RowTracks.Max(t => t.LastVisible) + 1;
        var digits = Math.Max(2, last.ToString(CultureInfo.InvariantCulture).Length);
        var s = HeadScale;
        int rowOutline = _content.MaxRowOutline > 0 ? (int)Math.Round((_content.MaxRowOutline + 1) * OutlineStep * _ppd + 4 * _ppd) : 0;
        int columnOutline = _content.MaxColumnOutline > 0 ? (int)Math.Round((_content.MaxColumnOutline + 1) * OutlineStep * _ppd + 4 * _ppd) : 0;
        int width = rowOutline + (int)Math.Round((digits * 7 + 12) * s), height = columnOutline + (int)Math.Round(HeadHeight * s);
        if (width == Layout.HeadingWidth && height == Layout.HeadingHeight && rowOutline == Layout.RowOutline && columnOutline == Layout.ColumnOutline) return;
        Layout.SetHeadings(width, height, rowOutline, columnOutline);
        _overDirty = _headDirty = true;
    }

    /// <summary>The name of a table's column whose header row was scrolled out of view, while its cells are still seen: it stands in for the letter.</summary>
    internal string? HeaderOver(int column)
    {
        if (_content!.Sheet.Tables.Count == 0) return null;
        var first = Layout.MainRows.FirstVisible;
        var kept = Layout.RowTracks is [{ Fixed: true } top, _] ? top : null;
        foreach (var t in _content.Sheet.Tables)
            if (t.HasHeader && column >= t.Range.Left && column <= t.Range.Right && t.Range.Top < first && t.Range.Bottom >= first
                && !(kept is not null && t.Range.Top >= kept.FirstVisible && t.Range.Top <= kept.To) && column - t.Range.Left < t.Columns.Count)
                return t.Columns[column - t.Range.Left].Name.ReplaceLineEndings(" ");
        return null;
    }

    private void DrawHeadings()
    {
        var ink = Theme;
        using var dc = _headings.RenderOpen();
        double line = Math.Max(1, Math.Round(_ppd));
        if (_content!.Headings)
        {
            int hw = Layout.HeadingWidth, hh = Layout.HeadingHeight, left = Layout.RowOutline, top = Layout.ColumnOutline;
            Box(dc, ink.Head, 0, 0, Layout.Width, hh);
            Box(dc, ink.Head, 0, 0, hw, Layout.Height);
            var face = FontLibrary.Get("Segoe UI");
            var bold = FontLibrary.Get("Segoe UI Semibold");
            var em = HeadFont * HeadScale;
            foreach (var t in Layout.ColumnTracks) Heads(dc, t, true, top, hh - top, face, bold, em, line);
            foreach (var t in Layout.RowTracks) Heads(dc, t, false, left, hw - left, face, bold, em, line);
            if (left > 0) foreach (var t in Layout.RowTracks) Outline(dc, t, rows: true, left, line);
            if (top > 0) foreach (var t in Layout.ColumnTracks) Outline(dc, t, rows: false, top, line);
            // the corner: a quiet triangle that selects everything
            Box(dc, ink.Head, 0, 0, hw, hh);
            if (left > 0 || top > 0) LevelButtons(dc, line);
            var size = Math.Round(9 * HeadScale);
            var d = Math.Round(4 * HeadScale);
            dc.PushOpacity(HoverHeading == (-2, -2) ? 0.9 : 0.5);
            Point a = new(hw - d, hh - d - size), b = new(hw - d, hh - d), c = new(hw - d - size, hh - d);
            if (Mirrored) (a, b, c) = (new(Layout.Width - a.X, a.Y), new(Layout.Width - b.X, b.Y), new(Layout.Width - c.X, c.Y));
            CellMarks.Triangle(dc, ink.Dim, a, b, c);
            dc.Pop();
            Box(dc, ink.LineStrong, 0, hh - line, Layout.Width, line);
            Box(dc, ink.LineStrong, hw - line, 0, line, Layout.Height);
        }
        if (_overlay is not null && _content.Headings)
            foreach (var p in _panes)
            {
                var pane = PaneFor(p);
                var both = new GeometryGroup { FillRule = FillRule.Nonzero, Children = { new RectangleGeometry(pane.ColumnHeading), new RectangleGeometry(pane.RowHeading) } };
                dc.PushClip(Frozen(both));
                _overlay.DrawHeadings(dc, pane);
                dc.Pop();
            }
        // where the frozen part ends, and the bars of a split
        if (Layout.RowTracks is [{ } r0, { } r1])
            if (r0.Fixed) Box(dc, ink.Dim, 0, r1.Start - line, Layout.Width, line);
            else SplitBar(dc, 0, r0.End, Layout.Width, PaneLayout.SplitBar);
        if (Layout.ColumnTracks is [{ } c0, { } c1])
            if (c0.Fixed) Box(dc, ink.Dim, c1.Start - line, 0, line, Layout.Height);
            else SplitBar(dc, c0.End, 0, PaneLayout.SplitBar, Layout.Height);

        void SplitBar(DrawingContext d, double x, double y, double w, double h)
        {
            Box(d, ink.Head, x, y, w, h);
            if (w > h)
            {
                Box(d, ink.LineStrong, x, y, w, line);
                Box(d, ink.LineStrong, x, y + h - line, w, line);
            }
            else
            {
                Box(d, ink.LineStrong, x, y, line, h);
                Box(d, ink.LineStrong, x + w - line, y, line, h);
            }
        }
    }

    private void Box(DrawingContext dc, Brush b, double x, double y, double w, double h)
    {
        if (w > 0 && h > 0) dc.DrawRectangle(b, null, new Rect(MirrorX(x, w), y, w, h));
    }

    /// <summary>The letters or numbers of one strip.</summary>
    private void Heads(DrawingContext dc, Track t, bool columns, int across, int thick, FontFace face, FontFace bold, double em, double line)
    {
        if (t.Length <= 0) return;
        var ink = Theme;
        var clip = columns ? new Rect(MirrorX(t.Start, t.Length), 0, t.Length, across + thick) : new Rect(MirrorX(0, across + thick), t.Start, across + thick, t.Length);
        dc.PushClip(Frozen(new RectangleGeometry(clip)));
        var selection = SelectedObject is null && _overlay is null ? Selection : null;
        var last = t.LastVisible;
        for (var i = t.FirstVisible; i >= 0 && i <= last; i = t.Axis.Next(i))
        {
            double at = t.ScreenOf(i), size = t.Axis.Size(i);
            var (touched, whole) = Selected(selection, i, columns);
            var hover = (columns ? HoverHeading.Column : HoverHeading.Row) == i;
            if (whole) Cell(ink.Accent, 0, thick);
            else if (touched) Cell(ink.AccentSoft, 0, thick);
            if (hover && !whole) Cell(ink.Hover, 0, thick, 0.7);
            if (touched && !whole) Cell(ink.Accent, thick - line - Math.Max(1, Math.Round(1.5 * _ppd)), Math.Max(1, Math.Round(1.5 * _ppd)));
            // hidden neighbours show as a doubled line
            var hiddenNext = t.Axis.Next(i) is var n && n > i + 1 || n < 0 && i < t.To;
            Edge(at + size - line, hiddenNext ? ink.Dim : ink.Line);
            if (hiddenNext) Edge(at + size - 3 * line, ink.Dim);
            if (columns && HeaderOver(i) is { } name)
            {
                var title = CellText.Single(name, new TextStyle(bold, em, whole ? ink.OnAccent : ink.AccentText), 0);
                var edge = Math.Round(4 * HeadScale);
                dc.PushClip(Frozen(new RectangleGeometry(new Rect(MirrorX(at, size), across, Math.Max(0, size - line), thick))));
                title.Draw(dc, MirrorX(at, size) + edge, Math.Round(across + (thick - title.Height) / 2), Math.Max(size - 2 * edge, title.Width), Mirrored ? 1 : 0);
                dc.Pop();
                continue;
            }
            var text = columns ? CellRef.ColumnName(i) : (i + 1).ToString(CultureInfo.InvariantCulture);
            var label = CellText.Single(text, new TextStyle(touched ? bold : face, em, whole ? ink.OnAccent : touched ? ink.AccentText : ink.Dim), 0);
            double w = columns ? size : thick, h = columns ? thick : size;
            if ((columns ? w : h) < label.Height * 0.6 && !columns || columns && w < label.Width - 2) continue;
            double x = columns ? MirrorX(at, size) : MirrorX(across, thick), y = columns ? across : at;
            var room = columns ? w : w - Math.Round(6 * HeadScale);
            label.Draw(dc, columns ? x : Mirrored ? x + Math.Round(6 * HeadScale) : x, Math.Round(y + (h - label.Height) / 2), room, columns ? 0.5 : Mirrored ? 0 : 1);

            void Cell(Brush b, double from, double thickness, double opacity = 1)
            {
                if (opacity < 1) dc.PushOpacity(opacity);
                if (columns) Box(dc, b, at, across + from, size, thickness);
                else Box(dc, b, across + from, at, thickness, size);
                if (opacity < 1) dc.Pop();
            }

            void Edge(double p, Brush b)
            {
                if (columns) Box(dc, b, p, across, line, thick);
                else Box(dc, b, across, p, thick, line);
            }
        }
        dc.Pop();
    }

    private static (bool Touched, bool Whole) Selected(SelectionModel? s, int i, bool columns)
    {
        if (s is null) return default;
        var touched = false;
        foreach (var r in s.Ranges)
        {
            if (columns ? i < r.Left || i > r.Right : i < r.Top || i > r.Bottom) continue;
            touched = true;
            if (columns ? SelectionModel.IsWholeColumns(r) : SelectionModel.IsWholeRows(r)) return (true, true);
        }
        return (touched, false);
    }

    // ───────────── grouped rows and columns ─────────────

    /// <summary>Outline buttons on the screen, for the mouse: the place, the group's level and the row / column that carries the button.</summary>
    internal readonly List<(Rect Area, bool Rows, int Level, int Index, bool Collapsed)> OutlineButtons = [];

    private int LevelOf(int i, bool rows) => rows ? _content!.Sheet.RowOutline(i) : _content!.Sheet.Column(i)?.Outline ?? 0;

    private void Outline(DrawingContext dc, Track t, bool rows, int thick, double line)
    {
        OutlineButtons.RemoveAll(b => b.Rows == rows && b.Index >= 0 && b.Index >= t.From && b.Index <= t.To);
        var ink = Theme;
        var clip = rows ? new Rect(MirrorX(0, thick), t.Start, thick, t.Length) : new Rect(MirrorX(t.Start, t.Length), 0, t.Length, thick);
        dc.PushClip(Frozen(new RectangleGeometry(clip)));
        var step = OutlineStep * _ppd;
        var behind = rows ? _content!.Sheet.SummaryBelow : _content!.Sheet.SummaryRight;
        var max = rows ? _content.MaxRowOutline : _content.MaxColumnOutline;
        int first = t.FirstVisible, last = t.LastVisible;
        for (var level = 1; level <= max; level++)
        {
            var x = Math.Round((level - 0.5) * step + 2 * _ppd);
            for (var i = first; i >= 0 && i <= last; i = t.Axis.Next(i))
            {
                double at = t.ScreenOf(i), size = t.Axis.Size(i);
                var here = LevelOf(i, rows);
                if (here >= level)
                {
                    Bar(x, at, line * 1.5, size);
                    var end = behind ? i == 0 || LevelOf(i - 1, rows) < level : LevelOf(i + 1, rows) < level;
                    if (end) Bar(x, behind ? at + line : at + size - 2 * line, 5 * _ppd, line * 1.5);
                }
                // the row beside the group carries its button
                var neighbour = behind ? i - 1 : i + 1;
                if (here >= level || neighbour < 0 || neighbour > t.To || LevelOf(neighbour, rows) < level) continue;
                var box = Math.Round(Math.Min(11 * _ppd, Math.Max(5, size - 2)));
                var b = rows ? new Rect(MirrorX(Math.Round(x - box / 2), box), Math.Round(at + (size - box) / 2), box, box)
                    : new Rect(MirrorX(Math.Round(at + (size - box) / 2), box), Math.Round(x - box / 2), box, box);
                var collapsed = t.Axis.IsHidden(neighbour);
                Button(dc, b, collapsed ? "+" : "-", line);
                OutlineButtons.Add((b, rows, level, i, collapsed));
            }
        }
        dc.Pop();

        void Bar(double x, double at, double w, double h)
        {
            if (rows) Box(dc, ink.Dim, x, at, w, h);
            else Box(dc, ink.Dim, at, x, h, w);
        }
    }

    private void Button(DrawingContext dc, Rect b, string sign, double line)
    {
        var ink = Theme;
        dc.DrawRoundedRectangle(ink.Surface, ink.Pen(ink.LineStrong, line), new Rect(b.X + line / 2, b.Y + line / 2, b.Width - line, b.Height - line), 2 * _ppd, 2 * _ppd);
        if (sign is "+" or "-")
        {
            double cx = Math.Round(b.X + b.Width / 2 - line / 2), cy = Math.Round(b.Y + b.Height / 2 - line / 2), arm = Math.Round(b.Width * 0.27);
            dc.DrawRectangle(ink.Text, null, new Rect(cx - arm, cy, 2 * arm + line, line));
            if (sign == "+") dc.DrawRectangle(ink.Text, null, new Rect(cx, cy - arm, line, 2 * arm + line));
            return;
        }
        var t = CellText.Single(sign, new TextStyle(FontLibrary.Get("Segoe UI"), 9 * _ppd, ink.Dim), 0);
        t.Draw(dc, b.X, Math.Round(b.Y + (b.Height - t.Height) / 2), b.Width, 0.5);
    }

    /// <summary>1, 2, 3 in the corner: show the outline down to that level.</summary>
    private void LevelButtons(DrawingContext dc, double line)
    {
        OutlineButtons.RemoveAll(b => b.Index == -1);
        var step = OutlineStep * _ppd;
        var box = Math.Round(11 * _ppd);
        foreach (var rows in new[] { true, false })
        {
            var max = rows ? _content!.MaxRowOutline : _content!.MaxColumnOutline;
            if (max == 0) continue;
            for (var level = 1; level <= max + 1; level++)
            {
                double along = Math.Round((level - 0.5) * step + 2 * _ppd - box / 2);
                double x = rows ? along : Layout.HeadingWidth - box - Math.Round(5 * _ppd), y = rows ? Layout.HeadingHeight - box - Math.Round(4 * _ppd) : along;
                var b = new Rect(MirrorX(x, box), y, box, box);
                Button(dc, b, level.ToString(CultureInfo.InvariantCulture), line);
                OutlineButtons.Add((b, rows, level, -1, false));
            }
        }
    }
}
