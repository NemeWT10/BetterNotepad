using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Slides.Wpf.Show.Engine;

namespace BetterNotepad.Slides.Wpf.Show.Stage;

/// <summary>
/// The drawing of a shape in another look: other colors for its fill, line and letters, letters bold, slanted or underlined. A color that
/// changes slowly is this drawing faded in over the first one, which gives the same colors in between and costs nothing.
/// </summary>
internal static class Repaint
{
    private const double BoldShare = 0.043, SlantShare = 0.21, UnderlineDrop = 0.11, UnderlineShare = 0.055;

    /// <param name="isText">Everything in it is writing, also what is drawn as areas (letters with a gradient, underlines).</param>
    /// <param name="isLine">Areas in it are the heads of arrows.</param>
    public static Drawing Of(Drawing d, LookChange look, bool isText, bool isLine = false)
    {
        switch (d)
        {
            case DrawingGroup g:
            {
                var copy = new DrawingGroup { Transform = g.Transform, Opacity = g.Opacity, OpacityMask = g.OpacityMask, ClipGeometry = g.ClipGeometry };
                foreach (var c in g.Children) copy.Children.Add(Of(c, look, isText, isLine));
                return copy.Frozen();
            }
            case GlyphRunDrawing { GlyphRun: { } run, ForegroundBrush: { } ink }: return Letters(run, Brush(ink, look.Text), look);
            case GeometryDrawing a:
            {
                var fill = isText ? look.Text : isLine ? look.Line : look.Fill;
                var line = isText ? look.Text : look.Line;
                return new GeometryDrawing(Brush(a.Brush, fill), Pen(a.Pen, line), a.Geometry).Frozen();
            }
            default: return d;
        }
    }

    private static Drawing Letters(GlyphRun run, Brush ink, LookChange look)
    {
        if (look.Bold != true && look.Underline != true && look.Italic != true) return new GlyphRunDrawing(ink, run).Frozen();
        var g = new DrawingGroup();
        g.Children.Add(new GlyphRunDrawing(ink, run));
        var size = run.FontRenderingEmSize;
        // the widths stay as they are, so no line breaks anew in front of the audience
        if (look.Bold == true) g.Children.Add(new GeometryDrawing(null, new Pen(ink, size * BoldShare) { LineJoin = PenLineJoin.Round }, run.BuildGeometry()));
        if (look.Italic == true) g.Transform = new MatrixTransform(1, 0, -SlantShare, 1, SlantShare * run.BaselineOrigin.Y, 0);
        if (look.Underline == true)
        {
            var width = run.AdvanceWidths.Sum();
            g.Children.Add(new GeometryDrawing(ink, null, new RectangleGeometry(new Rect(run.BaselineOrigin.X - ((run.BidiLevel & 1) != 0 ? width : 0), run.BaselineOrigin.Y + size * UnderlineDrop, width, size * UnderlineShare))));
        }
        return g.Frozen();
    }

    private static Pen? Pen(Pen? p, ColorChange? c)
    {
        if (p is null || c is null) return p;
        var copy = p.CloneCurrentValue();
        copy.Brush = Brush(p.Brush, c);
        return copy.Frozen();
    }

    public static Brush Brush(Brush? b, ColorChange? c)
    {
        if (c is not { } change) return b!;
        switch (b)
        {
            case null: return null!;
            case SolidColorBrush s: return new SolidColorBrush(Of(s.Color)) { Opacity = s.Opacity }.Frozen();
            case GradientBrush g when change.To is null:
            {
                var copy = g.CloneCurrentValue();
                foreach (var stop in copy.GradientStops) stop.Color = Of(stop.Color);
                return copy.Frozen();
            }
            case GradientBrush g: return new SolidColorBrush(Of(g.GradientStops.Count > 0 ? g.GradientStops.MaxBy(static s => s.Color.A)!.Color : Colors.Black)) { Opacity = g.Opacity }.Frozen();
            default: return change.To is { } to ? new SolidColorBrush(Color.FromRgb(to.R, to.G, to.B)) { Opacity = b.Opacity }.Frozen() : b;
        }

        Color Of(Color x)
        {
            var r = change.Of(Rgba.From(x.A, x.R, x.G, x.B));
            return Color.FromArgb(r.A, r.R, r.G, r.B);
        }
    }
}
