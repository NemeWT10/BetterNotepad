using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Slides.Wpf.Rendering;

/// <summary>
/// Text bent or stretched into a form (WordArt): the finished letters of a laid out text, every point of their outlines moved to its place.
/// Letters on a path keep their size; between two edges what is inked fills all the room.
/// </summary>
internal sealed class WarpedText
{
    /// <summary>A path as points with the way from its start.</summary>
    private sealed class Track
    {
        private readonly List<Point> _points;
        private readonly double[] _way;

        public Track(List<Point> points)
        {
            _points = points;
            _way = new double[points.Count];
            for (var i = 1; i < points.Count; i++) _way[i] = _way[i - 1] + (points[i] - points[i - 1]).Length;
        }

        public double Length => _way[^1];

        /// <summary>The place at a distance from the start (beyond the ends straight on) and the direction there.</summary>
        public (Point Place, Vector Ahead) At(double distance)
        {
            if (_points.Count < 2) return (_points[0], new Vector(1, 0));
            var i = Array.BinarySearch(_way, distance);
            if (i < 0) i = ~i - 1;
            i = Math.Clamp(i, 0, _points.Count - 2);
            var ahead = _points[i + 1] - _points[i];
            ahead.Normalize();
            return (_points[i] + ahead * (distance - _way[i]), ahead);
        }
    }

    private readonly DrawingGroup _drawing;

    private WarpedText(DrawingGroup drawing) => _drawing = drawing;

    public void Draw(DrawingContext dc) => dc.DrawDrawing(_drawing);

    public Rect Bounds => _drawing.Bounds;

    /// <param name="warp">a:prstTxWarp.</param>
    /// <param name="flowFor">The text laid out in its room, wrapped or not. With a box: painted for letters that end up there.</param>
    /// <param name="inside">The whole room: the form fills it without margins.</param>
    /// <param name="shareBefore">For a paragraph: how much of the free way on a path comes before its text (0 left, 0.5 centered, 1 right).</param>
    /// <returns>Null when there is nothing to bend, or the form is unknown.</returns>
    public static WarpedText? Make(XElem warp, Func<bool, Rect?, ITextFlow> flowFor, Rect inside, Func<int, double> shareBefore)
    {
        var name = warp["prst"] ?? "";
        if (TextWarps.Get(name) is not { } form || inside.Width < 1 || inside.Height < 1) return null;
        var tracks = form.Compute(inside.Width, inside.Height, ShapeGeometry.ReadAdjusts(warp.Child("a:avLst"))).Paths.SelectMany(static p => Strokes.Points(p.Steps)).Where(static p => p.Count > 0)
            .Select(p => new Track([.. p.Select(q => new Point(q.X + inside.X, q.Y + inside.Y))])).ToList();
        if (tracks.Count == 0) return null;

        // text on a path is one line however long it is, between two edges it wraps as usual
        var wraps = !TextWarps.FollowsPath(name);
        var flow = flowFor(wraps, null);
        var letters = Lettered(flow);
        var ink = InkOf(letters, Matrix.Identity);
        if (ink.IsEmpty || ink.Width < 0.01 || ink.Height < 0.01) return null;

        Func<Point, Point> map;
        var path = !wraps ? Along(tracks, flow.Lines, shareBefore) : null;
        if (path is not null)
        {
            map = p =>
            {
                var (place, ahead, up) = path(p);
                return place + new Vector(ahead.Y, -ahead.X) * up;
            };
        }
        else
        {
            Track top = tracks[0], bottom = tracks[^1];
            map = p =>
            {
                double s = (p.X - ink.X) / ink.Width, v = (p.Y - ink.Y) / ink.Height;
                Point a = top.At(s * top.Length).Place, b = bottom.At(s * bottom.Length).Place;
                return a + (b - a) * v;
            };
        }
        var fine = Math.Max(Math.Min(ink.Width, ink.Height) / 40, 0.2);
        var result = new DrawingGroup();
        var colorful = false;
        Add(letters, result, Matrix.Identity);
        if (colorful)
        {
            // colors that change run over the letters where they are now
            letters = Lettered(flowFor(wraps, InkOf(result, Matrix.Identity)));
            result = new DrawingGroup();
            Add(letters, result, Matrix.Identity);
        }
        return new WarpedText(result.Frozen());

        static DrawingGroup Lettered(ITextFlow text)
        {
            var g = new DrawingGroup();
            using (var dc = g.Open()) text.Draw(dc);
            return g;
        }

        void Add(DrawingGroup from, DrawingGroup into, Matrix to)
        {
            if (from.Transform is { } t) to = t.Value * to;
            var target = into;
            if (from.Opacity < 1 || from.OpacityMask is not null)
            {
                target = new DrawingGroup { Opacity = from.Opacity };
                into.Children.Add(target);
            }
            foreach (var d in from.Children)
                switch (d)
                {
                    case DrawingGroup inner: Add(inner, target, to); break;
                    case GlyphRunDrawing { GlyphRun: { } run } text when path is not null: target.Children.Add(new GeometryDrawing(Seen(text.ForegroundBrush), null, Standing(run, to))); break;
                    case GlyphRunDrawing { GlyphRun: { } run } text: target.Children.Add(new GeometryDrawing(Seen(text.ForegroundBrush), null, Bent(run.BuildGeometry(), to))); break;
                    case GeometryDrawing { Geometry: { } shape } g:
                        target.Children.Add(new GeometryDrawing(Seen(g.Brush), g.Pen, Bent(shape, to)));
                        _ = Seen(g.Pen?.Brush);
                        break;
                    default: target.Children.Add(d); break;
                }
        }

        Brush? Seen(Brush? brush)
        {
            colorful |= brush is not null and not SolidColorBrush;
            return brush;
        }

        // on a path a letter stays as it is: only turned, its middle on the path
        Geometry Standing(GlyphRun run, Matrix to)
        {
            var all = new GeometryGroup { FillRule = FillRule.Nonzero };
            double x = 0, way = (run.BidiLevel & 1) == 0 ? 1 : -1;
            for (var i = 0; i < run.GlyphIndices.Count; i++)
            {
                var wide = run.AdvanceWidths[i];
                var letter = run.GlyphTypeface.GetGlyphOutline(run.GlyphIndices[i], run.FontRenderingEmSize, run.FontRenderingEmSize).Clone();
                var offset = run.GlyphOffsets is { Count: > 0 } o ? o[i] : default;
                double left = way > 0 ? x : x - wide, middle = left + wide / 2;
                x += wide * way;
                if (letter.IsEmpty()) continue;
                var (place, ahead, up) = path!(to.Transform(new Point(run.BaselineOrigin.X + middle, run.BaselineOrigin.Y)));
                var m = new Matrix(1, 0, 0, 1, left - middle + offset.X, -offset.Y - up);
                m.Append(new Matrix(ahead.X, ahead.Y, -ahead.Y, ahead.X, place.X, place.Y));
                letter.Transform = new MatrixTransform((letter.Transform?.Value ?? Matrix.Identity) * m);
                all.Children.Add(letter);
            }
            return all.Frozen();
        }

        Geometry Bent(Geometry g, Matrix to)
        {
            var flat = g.GetFlattenedPathGeometry(fine / 10, ToleranceType.Absolute);
            if (flat.Transform is { } own) to = own.Value * to;
            var bent = new StreamGeometry { FillRule = flat.FillRule };
            using (var c = bent.Open())
                foreach (var f in flat.Figures)
                {
                    var at = to.Transform(f.StartPoint);
                    var first = at;
                    c.BeginFigure(map(at), f.IsFilled, f.IsClosed);
                    var points = new List<Point>();
                    foreach (var s in f.Segments)
                        foreach (var q in s switch { PolyLineSegment p => p.Points, LineSegment l => [l.Point], _ => new PointCollection() }) To(to.Transform(q));
                    if (f.IsClosed) To(first);
                    c.PolyLineTo(points, true, true);

                    // straight edges bend too: cut into short ones
                    void To(Point next)
                    {
                        var n = (int)Math.Clamp(Math.Ceiling((next - at).Length / fine), 1, 200);
                        for (var i = 1; i <= n; i++) points.Add(map(at + (next - at) * i / n));
                        at = next;
                    }
                }
            return bent.Frozen();
        }
    }

    /// <summary>The box of what is really black: the bounds of glyph runs are a little larger.</summary>
    private static Rect InkOf(DrawingGroup group, Matrix to)
    {
        if (group.Transform is { } t) to = t.Value * to;
        var all = Rect.Empty;
        foreach (var d in group.Children)
            all.Union(d switch
            {
                DrawingGroup inner => InkOf(inner, to), GlyphRunDrawing { GlyphRun: { } run } => Rect.Transform(run.BuildGeometry().Bounds, to), GeometryDrawing { Geometry: { } g } a => Rect.Transform(a.Pen is null ? g.Bounds : g.GetRenderBounds(a.Pen), to),
                _ => Rect.Transform(d.Bounds, to),
            });
        return all;
    }

    /// <summary>Every line stands on a path of its own, the last path takes the rest.</summary>
    /// <returns>For a point of the text: the place on the path, the direction there, and how high above it the point is.</returns>
    private static Func<Point, (Point Place, Vector Ahead, double Up)> Along(List<Track> tracks, IReadOnlyList<ITextLine> lines, Func<int, double> shareBefore)
    {
        return p =>
        {
            var at = 0;
            while (at + 1 < lines.Count && p.Y >= lines[at].Box.Bottom) at++;
            var line = lines[at];
            var track = tracks[Math.Min(at, tracks.Count - 1)];
            // text longer than the way is pushed together
            var squeeze = line.Box.Width > track.Length ? track.Length / line.Box.Width : 1;
            var start = (track.Length - line.Box.Width * squeeze) * shareBefore(line.Paragraph);
            var (place, ahead) = track.At(start + (p.X - line.Box.X) * squeeze);
            // further lines on the same path lie inside it
            var below = at >= tracks.Count ? line.Box.Top + line.Baseline - lines[tracks.Count - 1].Box.Top - lines[tracks.Count - 1].Baseline : 0;
            // letters stand a little below the path, as measured on PowerPoint's
            return (place, ahead, line.Box.Top + line.Baseline - p.Y - below - line.Box.Height * 0.13);
        };
    }
}
