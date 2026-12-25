using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Drawing;

namespace BetterNotepad.Slides.Wpf.Show.Stage;

/// <summary>Takes a drawing of text apart into its letters or words, so that each can move for itself: every glyph goes to the box it stands in.</summary>
internal static class TextSplitter
{
    /// <param name="boxes">Where the parts stand, in the measures of the drawing.</param>
    public static DrawingGroup[] Split(Drawing text, IReadOnlyList<Rect> boxes)
    {
        var parts = new DrawingGroup[boxes.Count];
        for (var i = 0; i < parts.Length; i++) parts[i] = new DrawingGroup();
        if (parts.Length > 0) Take(text, Matrix.Identity);
        foreach (var p in parts) p.Freeze();
        return parts;

        void Take(Drawing d, Matrix to)
        {
            switch (d)
            {
                case DrawingGroup g:
                    if (g.Transform is { } t) to = t.Value * to;
                    foreach (var c in g.Children) Take(c, to);
                    break;
                case GlyphRunDrawing { GlyphRun: { } run, ForegroundBrush: { } ink }: Letters(run, ink, to); break;
                default:
                    if (!d.Bounds.IsEmpty) Whole(d, to);
                    break;
            }
        }

        void Letters(GlyphRun run, Brush ink, Matrix to)
        {
            var x = run.BaselineOrigin.X;
            var middle = run.BaselineOrigin.Y - run.FontRenderingEmSize * 0.3;
            var back = (run.BidiLevel & 1) != 0;
            // neighbors that belong to the same part stay one run
            for (var i = 0; i < run.GlyphIndices.Count;)
            {
                double from = x, at = x + (back ? -0.5 : 0.5) * run.AdvanceWidths[i];
                var part = PartAt(to.Transform(new Point(at, middle)));
                var n = i;
                do x += back ? -run.AdvanceWidths[n++] : run.AdvanceWidths[n++];
                while (n < run.GlyphIndices.Count && PartAt(to.Transform(new Point(x + (back ? -0.5 : 0.5) * run.AdvanceWidths[n], middle))) == part);
                var piece = new GlyphRun(run.GlyphTypeface, run.BidiLevel, run.IsSideways, run.FontRenderingEmSize, run.PixelsPerDip, [.. run.GlyphIndices.Skip(i).Take(n - i)], new Point(from, run.BaselineOrigin.Y),
                    [.. run.AdvanceWidths.Skip(i).Take(n - i)], run.GlyphOffsets is { Count: > 0 } offsets ? [.. offsets.Skip(i).Take(n - i)] : null, null, null, null, null, null);
                Put(new GlyphRunDrawing(ink, piece), to, part);
                i = n;
            }
        }

        // underlines and letters drawn as areas: cut where they reach over several parts
        void Whole(Drawing d, Matrix to)
        {
            var box = Rect.Transform(d.Bounds, to);
            var under = new List<int>();
            for (var i = 0; i < boxes.Count; i++)
            {
                var b = boxes[i];
                var common = Math.Min(b.Right, box.Right) - Math.Max(b.Left, box.Left);
                if (common > Math.Min(b.Width, box.Width) * 0.3 && box.Top < b.Bottom && box.Bottom > b.Top) under.Add(i);
            }
            if (under.Count <= 1)
            {
                Put(d, to, under.Count == 1 ? under[0] : PartAt(new Point(box.X + box.Width / 2, box.Y + box.Height / 2)));
                return;
            }
            foreach (var i in under)
            {
                var piece = new DrawingGroup { ClipGeometry = new RectangleGeometry(new Rect(boxes[i].X, box.Y - 1, boxes[i].Width, box.Height + 2)) };
                piece.Children.Add(to.IsIdentity ? d : new DrawingGroup { Transform = new MatrixTransform(to), Children = { d } });
                parts[i].Children.Add(piece);
            }
        }

        void Put(Drawing d, Matrix to, int part) => parts[part].Children.Add(to.IsIdentity ? d : new DrawingGroup { Transform = new MatrixTransform(to), Children = { d } }.Frozen());

        // the nearest one: what stands beside all of them (a bullet) goes with the first letter of its line
        int PartAt(Point p)
        {
            var best = 0;
            var nearest = double.PositiveInfinity;
            for (var i = 0; i < boxes.Count; i++)
            {
                var b = boxes[i];
                double dx = Math.Max(0, Math.Max(b.Left - p.X, p.X - b.Right)), dy = Math.Max(0, Math.Max(b.Top - p.Y, p.Y - b.Bottom)), away = dx + dy * 20;
                if (away >= nearest) continue;
                (best, nearest) = (i, away);
                if (away == 0) break;
            }
            return best;
        }
    }
}
