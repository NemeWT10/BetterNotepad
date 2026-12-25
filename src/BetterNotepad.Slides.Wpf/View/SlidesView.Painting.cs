using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View.Objects;

namespace BetterNotepad.Slides.Wpf.View;

// Everything that is painted over the slide: selected text, marks, frames, handles, guides.
public sealed partial class SlidesView
{
    private static readonly Brush Yellow = Skin.Solid(Color.FromRgb(0xFF, 0xC8, 0x2E)), YellowEdge = Handles.Amber, Guide = Skin.Solid(Color.FromRgb(0xE1, 0x4B, 0x5A));

    // ───────────── in points of the slide ─────────────

    private void PaintOver(DrawingContext dc)
    {
        var skin = Skin.Of(this).OnAny;
        PaintFinds(dc, skin);
        PaintCells(dc, skin);
        PaintSelection(dc, skin);
        PaintSpelling(dc);
    }

    /// <summary>The selection stays readable on white and on dark slides: a clear veil in the accent color.</summary>
    private Brush SelectionBrush(Skin skin)
    {
        var active = _surface.IsKeyboardFocused || ShowsCaretAlways || IsKeyboardFocusWithin;
        var c = Skin.ColorOf(active ? skin.Accent : skin.Faint);
        return Skin.Solid(Color.FromArgb(active ? (byte)0x55 : (byte)0x44, c.R, c.G, c.B));
    }

    /// <summary>Around the veil: not seen on white, but on a ground in the color of the veil itself.</summary>
    private Pen SelectionEdge => new(Skin.Solid(Color.FromArgb(0xB0, 0xFF, 0xFF, 0xFF)), 1 / _surface.Geometry.Scale);

    private void PaintSelection(DrawingContext dc, Skin skin)
    {
        if (!IsWriting || Editor.Selection.Text is not { IsEmpty: false } t || PlaceOf(t.Text) is not { } place) return;
        PaintBoxes(dc, place, t, SelectionBrush(skin), SelectionEdge);
    }

    /// <summary>One area for all lines, so that overlapping boxes do not get darker.</summary>
    private static void PaintBoxes(DrawingContext dc, TextPlace place, TextRange range, Brush brush, Pen? edge = null)
    {
        var boxes = place.Flow.BoxesOf(PointOf(range.Start), PointOf(range.End));
        if (boxes.Count == 0) return;
        var g = new StreamGeometry { FillRule = FillRule.Nonzero };
        using (var c = g.Open())
            foreach (var b in boxes)
            {
                c.BeginFigure(b.TopLeft, true, true);
                c.PolyLineTo([b.TopRight, b.BottomRight, b.BottomLeft], false, false);
            }
        g.Freeze();
        dc.PushTransform(new MatrixTransform(place.To));
        dc.DrawGeometry(brush, edge, edge is null ? g : g.GetOutlinedPathGeometry());
        dc.Pop();
    }

    private void PaintCells(DrawingContext dc, Skin skin)
    {
        if (Editor.Selection.Cells is not { } cells || SelectedIds is not [var id] || _scene?.Find(id) is not { Table: { } t, Shape: TableShape { Table: var table } } piece) return;
        var (brush, edge) = (SelectionBrush(skin), SelectionEdge);
        dc.PushTransform(new MatrixTransform(piece.ToPage));
        for (var r = cells.FirstRow; r <= cells.LastRow && r < table.Rows.Length; r++)
            for (var c = cells.FirstColumn; c <= cells.LastColumn && c < table.Columns.Length; c++)
                if (table.Owner(r, c) == (r, c)) dc.DrawRectangle(brush, edge, t.CellBox(r, c));
        dc.Pop();
    }

    // ───────────── in units of the surface ─────────────

    private void PaintTop(DrawingContext dc)
    {
        var skin = Skin.Of(this).OnAny;
        var scale = TextScale.Of(this);
        if (_scene is null || _mode == SlidesViewMode.Sorter) return;
        if (_options.Gridlines && !IsPlaying) PaintGrid(dc);
        if (_options.Guides && !IsPlaying) PaintGuideLines(dc, skin, scale);
        PaintMarks(dc, skin, scale);
        PaintFrames(dc, skin);
        PaintSites(dc, skin);
        PaintSnapped(dc);
        PaintDrawn(dc, skin);
        PaintBorderLine(dc, skin);
        PaintDropMark(dc, skin);
        PaintRulerGuide(dc, skin);
        if (Marquee is { } m)
        {
            var c = Skin.ColorOf(skin.Accent);
            var line = Math.Max(1, Math.Round(scale.Dpi)) / scale.Dpi; // whole pixels of the screen, also at 125 and 150 %
            var box = Sharp(_surface.Geometry.ToView(m), scale, line);
            dc.DrawRectangle(null, Handles.Edge(skin, Brushes.White, line), box);
            dc.DrawRectangle(Skin.Solid(Color.FromArgb(0x1E, c.R, c.G, c.B)), skin.Pen(skin.Accent, line), box);
        }
        if (Tip is { } tip) Handles.DrawTip(dc, tip.Text, tip.At, _surface.RenderSize, skin, scale);
    }

    private static Rect Sharp(Rect r, TextScale scale, double line) => new(scale.Snap(r.X) + line / 2, scale.Snap(r.Y) + line / 2, Math.Max(0, scale.Snap(r.Width)), Math.Max(0, scale.Snap(r.Height)));

    private void PaintFrames(DrawingContext dc, Skin skin)
    {
        if (_crop is { } crop)
        {
            crop.Paint(dc, skin);
            return;
        }
        if (Front is not { } page || IsPlaying) return;
        // the group around a selected member: a quiet dashed frame
        foreach (var g in SelectedIds.SelectMany(page.GroupsAround).Select(static g => g.Id).Distinct())
            if (FrameOf(g) is { } around) Handles.Draw(dc, _surface.Geometry.ToView(around.Box), around.Angle, false, false, skin, Brushes.White, dashed: true);
        foreach (var id in SelectedIds)
        {
            if ((Turned is { } turned && turned.TryGetValue(id, out var now) ? now : FrameOf(id)) is not { } f || page.Find(id) is not { } s) continue;
            f = f.Moved(Carried);
            var g = _surface.Geometry;
            if (IsLine(s))
            {
                PaintEnds(dc, f, s, skin);
                PaintAdjusts(dc, id, f, skin);
                continue;
            }
            Handles.Draw(dc, g.ToView(f.Box), f.Angle, CanEdit && !s.Locks.HasFlag(ShapeLocks.Resize), CanEdit && CanTurn(s) && Turned is null, skin, Brushes.White, dashed: IsWriting);
            if (_drag is null or Input.AdjustDrag) PaintAdjusts(dc, id, f, skin);
        }
    }

    private void PaintEnds(DrawingContext dc, ShapeFrame f, Shape s, Skin skin)
    {
        var g = _surface.Geometry;
        var c = s as ConnectorShape;
        foreach (var (p, glued) in new[] { (f.ToPage.Transform(new Point(0, 0)), c?.Start is not null), (f.ToPage.Transform(new Point(f.Width, f.Height)), c?.End is not null) })
            // an end that sticks to a shape is filled
            dc.DrawEllipse(glued ? skin.Accent : Brushes.White, skin.Pen(glued ? Brushes.White : skin.Accent, 1.5), g.ToView(p), 5, 5);
    }

    private void PaintAdjusts(DrawingContext dc, int id, ShapeFrame f, Skin skin)
    {
        if (!CanEdit || IsWriting || SelectedIds.Count != 1 || AdjustsOf(id) is not { } look) return;
        var pen = skin.Pen(YellowEdge, 1);
        foreach (var h in ShapeHandles.Of(look.Preset, f.Width, f.Height, look.Adjusts))
        {
            var p = _surface.Geometry.ToView(f.ToPage.Transform(new Point(h.X, h.Y)));
            dc.DrawEllipse(Yellow, pen, p, 4.5, 4.5);
        }
    }

    private void PaintSites(DrawingContext dc, Skin skin)
    {
        if (_sitesOf == 0 || _scene?.Find(_sitesOf) is not { } piece) return;
        var sites = SitesOf(piece);
        for (var i = 0; i < sites.Count; i++)
        {
            var near = _nearSite == (_sitesOf, i);
            dc.DrawEllipse(near ? skin.Success : Brushes.White, skin.Pen(near ? Brushes.White : skin.Dim, 1.2), _surface.Geometry.ToView(sites[i]), near ? 6 : 3.8, near ? 6 : 3.8);
        }
    }

    private void PaintSnapped(DrawingContext dc)
    {
        if (Snapped.Lines.Count + Snapped.Gaps.Count == 0) return;
        var g = _surface.Geometry;
        var line = Handles.Dashed(Guide, 1);
        foreach (var l in Snapped.Lines)
        {
            Point a = g.ToView(l.Vertical ? new Point(l.At, l.From) : new Point(l.From, l.At)), b = g.ToView(l.Vertical ? new Point(l.At, l.To) : new Point(l.To, l.At));
            double x = Math.Round(a.X) + 0.5, y = Math.Round(a.Y) + 0.5;
            dc.DrawLine(line, new Point(x, y), l.Vertical ? new Point(x, Math.Round(b.Y) + 0.5) : new Point(Math.Round(b.X) + 0.5, y));
        }
        var arrow = new Pen(Guide, 1);
        arrow.Freeze();
        foreach (var m in Snapped.Gaps)
        {
            Point a = g.ToView(m.Horizontal ? new Point(m.From, m.Across) : new Point(m.Across, m.From)), b = g.ToView(m.Horizontal ? new Point(m.To, m.Across) : new Point(m.Across, m.To));
            a = new Point(Math.Round(a.X) + 0.5, Math.Round(a.Y) + 0.5);
            b = m.Horizontal ? new Point(Math.Round(b.X) + 0.5, a.Y) : new Point(a.X, Math.Round(b.Y) + 0.5);
            dc.DrawLine(arrow, a, b);
            Head(a, b);
            Head(b, a);

            void Head(Point tip, Point from)
            {
                var v = from - tip;
                if (v.Length < 8) return;
                v.Normalize();
                var n = new Vector(-v.Y, v.X);
                dc.DrawLine(arrow, tip, tip + v * 4 + n * 3);
                dc.DrawLine(arrow, tip, tip + v * 4 - n * 3);
                dc.DrawLine(arrow, tip + n * 5, tip - n * 5);
            }
        }
    }

    /// <summary>The outline of what is being drawn.</summary>
    private void PaintDrawn(DrawingContext dc, Skin skin)
    {
        if (Drawn is not { } d) return;
        var g = _surface.Geometry;
        if (d.Tool.IsLine)
        {
            Point a = g.ToView(d.From), b = g.ToView(d.To);
            var box = new Rect(a, b);
            var m = new Matrix();
            m.ScaleAt(b.X < a.X ? -1 : 1, b.Y < a.Y ? -1 : 1, box.Width / 2, box.Height / 2);
            m.Translate(box.X, box.Y);
            Outline(d.Tool.Kind.Preset, box.Size, m);
            return;
        }
        var r = g.ToView(d.Box);
        Outline(d.Tool.Kind.Preset, r.Size, new Matrix(1, 0, 0, 1, r.X, r.Y));

        void Outline(string preset, Size size, Matrix to)
        {
            if (PresetShapes.Get(preset) is not { } shape) return;
            dc.PushTransform(new MatrixTransform(to));
            foreach (var pen in new[] { Handles.Edge(skin, Brushes.White, 1.5), skin.Pen(skin.Accent, 1.5) })
                foreach (var p in shape.Compute(size.Width, size.Height).Paths) dc.DrawGeometry(null, pen, Office.Wpf.Drawing.Paint.ToGeometry(p.Steps, false));
            dc.Pop();
        }
    }

    // ───────────── grid and guides ─────────────

    private void PaintGrid(DrawingContext dc)
    {
        var g = _surface.Geometry;
        var step = _options.GridSpacing * g.Scale;
        // lines closer than this are only gray: every fifth is enough then
        while (step < 9) step *= 5;
        var page = g.PageRect;
        var pen = new Pen(Skin.Solid(Color.FromArgb(0x5A, 0x7F, 0x84, 0x92)), 1) { DashStyle = new DashStyle([1, 3], 0) };
        pen.Freeze();
        // counted from the middle of the slide, as the ruler is
        for (var x = page.X + page.Width / 2 % step; x < page.Right; x += step)
            if (x > 0 && x < g.View.Width) dc.DrawLine(pen, new Point(Math.Round(x) + 0.5, Math.Max(0, page.Y)), new Point(Math.Round(x) + 0.5, Math.Min(g.View.Height, page.Bottom)));
        for (var y = page.Y + page.Height / 2 % step; y < page.Bottom; y += step)
            if (y > 0 && y < g.View.Height) dc.DrawLine(pen, new Point(Math.Max(0, page.X), Math.Round(y) + 0.5), new Point(Math.Min(g.View.Width, page.Right), Math.Round(y) + 0.5));
    }

    private void PaintGuideLines(DrawingContext dc, Skin skin, TextScale scale)
    {
        var g = _surface.Geometry;
        var pen = Handles.Dashed(YellowEdge, 1);
        foreach (var (vertical, at) in _guideLines)
        {
            var p = g.ToView(vertical ? new Point(at, 0) : new Point(0, at));
            dc.DrawLine(pen, vertical ? new Point(Math.Round(p.X) + 0.5, 0) : new Point(0, Math.Round(p.Y) + 0.5), vertical ? new Point(Math.Round(p.X) + 0.5, g.View.Height) : new Point(g.View.Width, Math.Round(p.Y) + 0.5));
        }
    }
}
