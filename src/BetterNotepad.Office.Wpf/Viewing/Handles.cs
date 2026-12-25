using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Office.Wpf.Viewing;

internal enum Handle { None, TopLeft, Top, TopRight, Right, BottomRight, Bottom, BottomLeft, Left, Rotate }

/// <summary>The frame of a selected object: where its handles are, how it is drawn, which cursor belongs to a handle.</summary>
internal static class Handles
{
    private const double Radius = 4.5, Grab = 9, Stalk = 24;

    public static readonly Handle[] Sizing = [Handle.TopLeft, Handle.Top, Handle.TopRight, Handle.Right, Handle.BottomRight, Handle.Bottom, Handle.BottomLeft, Handle.Left];

    /// <summary>Warnings and guides drawn as thin lines over a page or a slide: the yellow of the dark themes is too pale on white, this one shows on white and on black.</summary>
    public static readonly Brush Amber = Skin.Solid(Color.FromRgb(0x8A, 0x62, 0x00));

    /// <summary>−1, 0 or 1 to each side from the middle.</summary>
    public static (int X, int Y) Side(Handle h) => h switch
    {
        Handle.TopLeft => (-1, -1), Handle.Top => (0, -1), Handle.TopRight => (1, -1), Handle.Right => (1, 0), Handle.BottomRight => (1, 1), Handle.Bottom => (0, 1), Handle.BottomLeft => (-1, 1), Handle.Left => (-1, 0), _ => (0, 0),
    };

    public static Point PlaceOf(Handle h, Rect frame)
    {
        if (h == Handle.Rotate) return new Point(frame.X + frame.Width / 2, frame.Y - Stalk);
        var (x, y) = Side(h);
        return new Point(frame.X + frame.Width * (x + 1) / 2, frame.Y + frame.Height * (y + 1) / 2);
    }

    /// <summary>The handle under a point; the corners win over the sides on a small object.</summary>
    public static Handle At(Point p, Rect frame, double angle, bool rotate)
    {
        p = Turn(p, frame, -angle);
        if (rotate && Near(Handle.Rotate)) return Handle.Rotate;
        foreach (var h in new[] { Handle.BottomRight, Handle.TopLeft, Handle.TopRight, Handle.BottomLeft })
            if (Near(h)) return h;
        // no room for handles in the middle of short sides
        if (frame.Width > 34 && (Near(Handle.Top) || Near(Handle.Bottom))) return Near(Handle.Top) ? Handle.Top : Handle.Bottom;
        if (frame.Height > 34 && (Near(Handle.Left) || Near(Handle.Right))) return Near(Handle.Left) ? Handle.Left : Handle.Right;
        return Handle.None;

        bool Near(Handle h)
        {
            var at = PlaceOf(h, frame);
            // inside of a small picture there has to be room left to drag it by
            var reach = frame.Contains(p) ? Math.Clamp(Math.Min(frame.Width, frame.Height) / 10, 3, Grab) : Grab;
            return Math.Abs(at.X - p.X) <= reach && Math.Abs(at.Y - p.Y) <= reach;
        }
    }

    public static Point Turn(Point p, Rect frame, double angle)
    {
        if (angle == 0) return p;
        var m = new RotateTransform(angle, frame.X + frame.Width / 2, frame.Y + frame.Height / 2);
        return m.Transform(p);
    }

    public static Cursor CursorOf(Handle h, double angle)
    {
        if (h == Handle.Rotate) return Cursors.Hand;
        var (x, y) = Side(h);
        // the double arrow follows the turned frame in steps of 45 degrees
        var a = (Math.Atan2(y, x) * 180 / Math.PI + angle + 360 + 22.5) % 180;
        return a < 45 ? Cursors.SizeWE : a < 90 ? Cursors.SizeNWSE : a < 135 ? Cursors.SizeNS : Cursors.SizeNESW;
    }

    /// <param name="dashed">What is inside is being written: the keys go there, not to the object.</param>
    public static void Draw(DrawingContext dc, Rect frame, double angle, bool sizing, bool rotate, Skin skin, Brush paper, bool dashed = false)
    {
        if (angle != 0) dc.PushTransform(new RotateTransform(angle, frame.X + frame.Width / 2, frame.Y + frame.Height / 2));
        var line = skin.Pen(skin.Accent, 1.5);
        dc.DrawRectangle(null, Edge(skin, paper, 1.5), frame);
        dc.DrawRectangle(null, dashed ? Dashed(skin.Accent, 1.5) : line, frame);
        if (rotate)
        {
            var at = PlaceOf(Handle.Rotate, frame);
            Point from = new(at.X, at.Y + Radius), to = new(at.X, frame.Y);
            dc.DrawLine(Edge(skin, paper, 1), from, to);
            dc.DrawLine(skin.Pen(skin.Accent, 1), from, to);
            dc.DrawEllipse(paper, line, at, Radius + 1, Radius + 1);
            dc.DrawEllipse(skin.Accent, null, at, 1.8, 1.8);
        }
        if (sizing)
            foreach (var h in Sizing)
            {
                var (x, y) = Side(h);
                if (x == 0 && frame.Width <= 34 || y == 0 && frame.Height <= 34) continue;
                var at = PlaceOf(h, frame);
                if (x != 0 && y != 0) dc.DrawEllipse(paper, line, at, Radius, Radius);
                // the sides get small bars: they look like what they do
                else if (x == 0) dc.DrawRoundedRectangle(paper, line, new Rect(at.X - 7, at.Y - 2.5, 14, 5), 2.5, 2.5);
                else dc.DrawRoundedRectangle(paper, line, new Rect(at.X - 2.5, at.Y - 7, 5, 14), 2.5, 2.5);
            }
        if (angle != 0) dc.Pop();
    }

    /// <summary>Under a line in the accent, a little wider and in the color of paper: on paper it is not seen, on a dark or colored ground it sets the line off.</summary>
    public static Pen Edge(Skin skin, Brush paper, double width) => skin.Pen(paper, width + 2);

    public static Pen Dashed(Brush brush, double width)
    {
        var p = new Pen(brush, width) { DashStyle = new DashStyle([4, 3], 0) };
        p.Freeze();
        return p;
    }

    /// <summary>A small dark label next to the pointer or frame: "8.2 × 5.1 cm", "15°".</summary>
    public static void DrawTip(DrawingContext dc, string text, Point center, Size surface, Skin skin, TextScale scale)
    {
        var t = Txt.Make(text, Txt.Label, skin.Text, scale);
        double w = Math.Ceiling(t.WidthIncludingTrailingWhitespace) + 18, h = 26;
        var r = new Rect(scale.Snap(Math.Clamp(center.X - w / 2, 4, Math.Max(4, surface.Width - w - 4))), scale.Snap(Math.Clamp(center.Y - h / 2, 4, Math.Max(4, surface.Height - h - 4))), w, h);
        var shade = Skin.Solid(Color.FromArgb(0x22, skin.Shadow.R, skin.Shadow.G, skin.Shadow.B));
        dc.DrawRoundedRectangle(shade, null, new Rect(r.X - 2, r.Y, r.Width + 4, r.Height + 4), 10, 10);
        // panels are translucent: a solid ground first, so text behind the label does not show through
        dc.DrawRoundedRectangle(skin.Surface, null, r, 8, 8);
        dc.DrawRoundedRectangle(null, skin.Pen(skin.BorderStrong, 1), new Rect(r.X + 0.5, r.Y + 0.5, r.Width - 1, r.Height - 1), 7.5, 7.5);
        Txt.Line(dc, t, r.X + 9, r.Y + h / 2, scale);
    }
}
