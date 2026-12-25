using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Office.Wpf.Drawing;

/// <summary>
/// Drawings on a dark page or sheet. They were made for white paper: what stands on a fill or a picture of its own stays as it is, ink right
/// on the paper (text of a box without a fill, black lines and arrows) turns light where it could not be seen. Pictures never change.
/// </summary>
public static class DarkPaper
{
    /// <summary>Contrast below which text, and lines or fills, count as lost on the paper.</summary>
    private const double Readable = 3.5, Visible = 1.7;

    /// <summary>What covers less than this (shadows, veils, watermarks) is neither a ground nor ink to change.</summary>
    private const double Solid = 0.6;

    private static readonly ConditionalWeakTable<IPiece, Ground> Known = [];

    /// <summary>Draws a piece that lies right on dark paper.</summary>
    public static void Draw(IPiece piece, DrawingContext dc, Color paper, Func<Color, Color> turn)
    {
        var all = Record(piece);
        var ground = new Ground(all);
        HashSet<Color>? carrying = null;
        dc.DrawDrawing(Rebuilt(all, Change));

        System.Windows.Media.Drawing Change(System.Windows.Media.Drawing d, double opacity)
        {
            switch (d)
            {
                case GlyphRunDrawing { ForegroundBrush: SolidColorBrush b } t when Lost(b, opacity, Readable) && !ground.IsUnder(d):
                    return new GlyphRunDrawing(Turned(b, turn), t.GlyphRun);
                case GeometryDrawing { Brush: null, Pen: { Brush: SolidColorBrush b } pen } line when Lost(b, opacity, Visible) && !ground.IsUnder(d):
                    return new GeometryDrawing(null, With(pen, Turned(b, turn)), line.Geometry);
                case GeometryDrawing { Brush: SolidColorBrush b } fill when Lost(b, opacity, Visible) && !ground.IsUnder(d) && !(carrying ??= ground.Carrying()).Contains(b.Color):
                    return new GeometryDrawing(Turned(b, turn), fill.Pen, fill.Geometry);
                default: return d;
            }
        }

        bool Lost(SolidColorBrush b, double opacity, double enough) => b.Color.A / 255.0 * b.Opacity * opacity >= Solid && Controls.TextLook.Contrast(b.Color, paper) < enough;
    }

    /// <summary>Draws a piece that is nothing but ink, an equation: every color turns, as in the text around it.</summary>
    public static void DrawInk(IPiece piece, DrawingContext dc, Func<Color, Color> turn) => dc.DrawDrawing(Rebuilt(Record(piece), (d, _) => d switch
    {
        GlyphRunDrawing { ForegroundBrush: SolidColorBrush b } t => new GlyphRunDrawing(Turned(b, turn), t.GlyphRun),
        GeometryDrawing g => new GeometryDrawing(g.Brush is SolidColorBrush b ? Turned(b, turn) : g.Brush, g.Pen is { Brush: SolidColorBrush l } p ? With(p, Turned(l, turn)) : g.Pen, g.Geometry),
        _ => d,
    }));

    /// <summary>Whether a piece has a fill or a picture at this place (in its own points): what lies over it there does not lie on the paper.</summary>
    public static bool IsGround(IPiece piece, Point at)
    {
        if (!Known.TryGetValue(piece, out var g))
        {
            g = new Ground(Record(piece));
            // its pictures are still to come
            if (piece is not ILoadingPiece { IsLoading: true }) Known.AddOrUpdate(piece, g);
        }
        return g.Items.Exists(i => i.Covers(at));
    }

    /// <summary>A fill that light text can be read on: brought closer to the paper as far as needed.</summary>
    public static Color Quiet(Color fill, Color text, Color paper)
    {
        var c = fill;
        for (var t = 0.1; t < 1 && Controls.TextLook.Contrast(c, text) < 4.5; t += 0.1)
            c = Color.FromArgb(fill.A, Mix(fill.R, paper.R, t), Mix(fill.G, paper.G, t), Mix(fill.B, paper.B, t));
        return c;

        static byte Mix(byte a, byte b, double t) => (byte)Math.Round(a + (b - a) * t);
    }

    private static DrawingGroup Record(IPiece piece)
    {
        var g = new DrawingGroup();
        using (var dc = g.Open()) piece.Draw(dc);
        return g;
    }

    private static SolidColorBrush Turned(SolidColorBrush b, Func<Color, Color> turn) => new SolidColorBrush(turn(b.Color)) { Opacity = b.Opacity }.Frozen();

    private static Pen With(Pen pen, Brush brush)
    {
        var p = pen.Clone();
        p.Brush = brush;
        return p.Frozen();
    }

    /// <summary>The same drawing with other parts in some places.</summary>
    private static DrawingGroup Rebuilt(DrawingGroup from, Func<System.Windows.Media.Drawing, double, System.Windows.Media.Drawing> change, double opacity = 1)
    {
        opacity *= from.Opacity;
        var g = new DrawingGroup { Transform = from.Transform, ClipGeometry = from.ClipGeometry, Opacity = from.Opacity, OpacityMask = from.OpacityMask, GuidelineSet = from.GuidelineSet };
        foreach (var d in from.Children) g.Children.Add(d is DrawingGroup inner ? Rebuilt(inner, change, opacity) : change(d, opacity));
        if (g.CanFreeze) g.Freeze();
        return g;
    }

    /// <summary>The parts of a piece and which of them others can stand on.</summary>
    private sealed class Ground
    {
        public readonly List<Item> Items = [];
        private readonly Dictionary<System.Windows.Media.Drawing, Item> _of = new(ReferenceEqualityComparer.Instance);

        public Ground(DrawingGroup all) => Add(all, Matrix.Identity, 1);

        private void Add(DrawingGroup group, Matrix to, double opacity)
        {
            if (group.Transform is { } t) to = t.Value * to;
            opacity *= group.Opacity;
            foreach (var d in group.Children)
                if (d is DrawingGroup inner) Add(inner, to, opacity);
                else if (d.Bounds is { IsEmpty: false } box) Items.Add(_of[d] = new Item(d, box, to, opacity));
        }

        /// <summary>Whether something else lies under the middle of a part.</summary>
        public bool IsUnder(System.Windows.Media.Drawing part) => _of.TryGetValue(part, out var own) && Items.Exists(i => i != own && i.Covers(own.Middle));

        /// <summary>Colors of fills with something on them: the two were chosen together, neither may change alone.</summary>
        public HashSet<Color> Carrying()
        {
            var found = new HashSet<Color>();
            foreach (var g in Items)
                if (g.Fill is { } f && !found.Contains(f) && Items.Exists(i => i != g && g.Covers(i.Middle))) found.Add(f);
            return found;
        }
    }

    private sealed class Item
    {
        private readonly Matrix _back;
        private readonly bool _covers;
        private readonly Rect _box;

        public Item(System.Windows.Media.Drawing drawing, Rect box, Matrix to, double opacity)
        {
            (Drawing, _box, _back) = (drawing, box, to);
            Middle = to.Transform(new Point(box.X + box.Width / 2, box.Y + box.Height / 2));
            _covers = drawing is ImageDrawing && opacity >= Solid || drawing is GeometryDrawing { Brush: { } b } && Cover(b) * b.Opacity * opacity >= Solid;
            if (_back.HasInverse) _back.Invert();
            else _covers = false;
            if (_covers && drawing is GeometryDrawing { Brush: SolidColorBrush s }) Fill = s.Color;
        }

        public System.Windows.Media.Drawing Drawing { get; }

        /// <summary>In the points of the piece.</summary>
        public Point Middle { get; }

        /// <summary>The color of a plain fill.</summary>
        public Color? Fill { get; }

        public bool Covers(Point at)
        {
            if (!_covers) return false;
            at = _back.Transform(at);
            return _box.Contains(at) && (Drawing is not GeometryDrawing g || g.Geometry.FillContains(at));
        }

        private static double Cover(Brush b) => b switch
        {
            SolidColorBrush s => s.Color.A / 255.0,
            GradientBrush { GradientStops.Count: > 0 } g => g.GradientStops.Average(static x => x.Color.A) / 255.0,
            _ => 1,
        };
    }
}
