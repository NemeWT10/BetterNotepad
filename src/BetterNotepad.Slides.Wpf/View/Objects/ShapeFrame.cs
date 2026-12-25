using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View.Objects;

/// <summary>
/// The box of a shape on the slide in points, turned around its middle. The mathematics of the handles: what a pull at a corner or the
/// round handle makes of it.
/// </summary>
internal readonly record struct ShapeFrame(double X, double Y, double Width, double Height, double Angle = 0, bool FlipH = false, bool FlipV = false)
{
    public Rect Box => new(X, Y, Width, Height);
    public Point Center => new(X + Width / 2, Y + Height / 2);

    /// <summary>The upright box around the turned one.</summary>
    public Rect Bounds
    {
        get
        {
            if (Angle == 0) return Box;
            var a = Angle * Math.PI / 180;
            double sin = Math.Abs(Math.Sin(a)), cos = Math.Abs(Math.Cos(a)), w = Width * cos + Height * sin, h = Width * sin + Height * cos;
            return new Rect(Center.X - w / 2, Center.Y - h / 2, w, h);
        }
    }

    public static ShapeFrame Of(ShapeBox b)
    {
        const double k = Units.EmuPerPoint;
        return new ShapeFrame(b.X / k, b.Y / k, b.Width / k, b.Height / k, b.Rotation, b.FlipH, b.FlipV);
    }

    public ShapeBox ToBox() => new(Emu(X), Emu(Y), Emu(Width), Emu(Height), (Angle % 360 + 360) % 360, FlipH, FlipV);

    public static long Emu(double points) => (long)Math.Round(points * Units.EmuPerPoint);

    public ShapeFrame Moved(Vector by) => this with { X = X + by.X, Y = Y + by.Y };

    /// <summary>From the shape's own measures (0, 0 = the corner of the unturned box) to the slide.</summary>
    public Matrix ToPage
    {
        get
        {
            var m = Matrix.Identity;
            if (FlipH || FlipV) m.ScaleAt(FlipH ? -1 : 1, FlipV ? -1 : 1, Width / 2, Height / 2);
            m.RotateAt(Angle, Width / 2, Height / 2);
            m.Translate(X, Y);
            return m;
        }
    }

    /// <summary>A vector of the slide in the directions of the turned box.</summary>
    private Vector Along(Vector v)
    {
        if (Angle == 0) return v;
        var a = -Angle * Math.PI / 180;
        return new Vector(v.X * Math.Cos(a) - v.Y * Math.Sin(a), v.X * Math.Sin(a) + v.Y * Math.Cos(a));
    }

    /// <summary>
    /// Pulled at a handle. The opposite side stays where it is on the slide (or the middle, with <paramref name="centered"/>); pulled
    /// across it, the shape turns over.
    /// </summary>
    /// <param name="sx">−1, 0, 1: left side, neither, right side.</param>
    /// <param name="by">The way of the pointer on the slide.</param>
    public ShapeFrame Resized(int sx, int sy, Vector by, bool keepRatio, bool centered)
    {
        var v = Along(by);
        var k = centered ? 2 : 1;
        double w = Width + sx * v.X * k, h = Height + sy * v.Y * k;
        if (keepRatio && Width > 0 && Height > 0) (w, h) = Proportional(w, h, sx, sy);
        return WithSize(w, h, sx, sy, centered);
    }

    private (double Width, double Height) Proportional(double w, double h, int sx, int sy)
    {
        double fx = w / Width, fy = h / Height;
        // the direction the pointer went farther in decides
        var f = sx == 0 ? fy : sy == 0 ? fx : Math.Abs(fx - 1) >= Math.Abs(fy - 1) ? fx : fy;
        return (Width * f, Height * f);
    }

    /// <summary>Another size with one side (or the middle) staying in place; a negative one turns the shape over.</summary>
    public ShapeFrame WithSize(double w, double h, int sx, int sy, bool centered = false)
    {
        bool overX = w < 0, overY = h < 0;
        // how far the middle moves in the box's own directions
        var shift = centered ? default : new Vector(sx * (w - Width) / 2, sy * (h - Height) / 2);
        var a = Angle * Math.PI / 180;
        var c = Center + new Vector(shift.X * Math.Cos(a) - shift.Y * Math.Sin(a), shift.X * Math.Sin(a) + shift.Y * Math.Cos(a));
        (w, h) = (Math.Abs(w), Math.Abs(h));
        return this with { X = c.X - w / 2, Y = c.Y - h / 2, Width = w, Height = h, FlipH = FlipH != overX, FlipV = FlipV != overY };
    }

    /// <summary>The angle for a pointer that holds the round handle; steps of 15° with Shift, otherwise it catches at multiples of 45°.</summary>
    public double TurnedTo(Point pointer, bool steps, bool free)
    {
        var d = pointer - Center;
        if (d.Length < 0.01) return Angle;
        var a = (Math.Atan2(d.Y, d.X) * 180 / Math.PI + 90 + 360) % 360;
        if (free) return Math.Round(a) % 360;
        var step = steps ? 15 : 45;
        var near = Math.Round(a / step) * step;
        return (steps || Math.Abs(a - near) < 4 ? near : Math.Round(a)) % 360;
    }

    /// <summary>
    /// The same change done to a box around several shapes, carried over to one of them: its middle goes along, its size too; one that
    /// lies on its side takes the height for its width.
    /// </summary>
    public ShapeFrame Within(Rect from, Rect to, bool overX, bool overY)
    {
        double fx = from.Width > 0 ? to.Width / from.Width : 1, fy = from.Height > 0 ? to.Height / from.Height : 1;
        double px = from.Width > 0 ? (Center.X - from.X) / from.Width : 0.5, py = from.Height > 0 ? (Center.Y - from.Y) / from.Height : 0.5;
        if (overX) px = 1 - px;
        if (overY) py = 1 - py;
        var sideways = ObjectState.IsQuarter(Angle);
        double w = Width * (sideways ? fy : fx), h = Height * (sideways ? fx : fy);
        var c = new Point(to.X + px * to.Width, to.Y + py * to.Height);
        return this with { X = c.X - w / 2, Y = c.Y - h / 2, Width = w, Height = h, FlipH = FlipH != (sideways ? overY : overX), FlipV = FlipV != (sideways ? overX : overY), Angle = overX != overY ? (360 - Angle) % 360 : Angle };
    }

    /// <summary>One box around all.</summary>
    public static Rect Around(IEnumerable<ShapeFrame> frames)
    {
        var r = Rect.Empty;
        foreach (var f in frames) r.Union(f.Bounds);
        return r;
    }
}
