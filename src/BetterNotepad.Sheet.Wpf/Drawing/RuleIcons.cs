using System.Collections.Concurrent;
using System.Windows;
using System.Windows.Media;

namespace BetterNotepad.Sheet.Wpf.Drawing;

/// <summary>The icons of conditional formatting, drawn as vectors so they stay sharp at every zoom. Index 0 = for the lowest values.</summary>
public static class RuleIcons
{
    private static readonly Color Red = Color.FromRgb(0xD6, 0x55, 0x32), Yellow = Color.FromRgb(0xEA, 0xC2, 0x82), Green = Color.FromRgb(0x68, 0xA4, 0x90), Gray = Color.FromRgb(0x7F, 0x7F, 0x7F),
        Dark = Color.FromRgb(0x4D, 0x4D, 0x4D),
        Pale = Color.FromRgb(0xD0, 0xD0, 0xD0), Pink = Color.FromRgb(0xF0, 0xA0, 0x9A), Blue = Color.FromRgb(0x3F, 0x74, 0xC4), Gold = Yellow;

    /// <summary>Every set with the number of its icons, in the order Excel lists them.</summary>
    public static readonly IReadOnlyList<(string Set, int Count)> Sets =
    [
        ("3Arrows", 3), ("3ArrowsGray", 3), ("3Triangles", 3), ("4ArrowsGray", 4), ("4Arrows", 4), ("5ArrowsGray", 5), ("5Arrows", 5), ("3TrafficLights1", 3), ("3TrafficLights2", 3), ("3Signs", 3),
        ("4TrafficLights", 4), ("4RedToBlack", 4), ("3Symbols", 3), ("3Symbols2", 3), ("3Flags", 3), ("3Stars", 3), ("4Rating", 4), ("5Quarters", 5), ("5Rating", 5), ("5Boxes", 5),
    ];

    private static readonly ConcurrentDictionary<IconRef, DrawingGroup?> Cache = new();

    /// <summary>Forgets the painted icons (the last sheet was closed).</summary>
    public static void Trim() => Cache.Clear();

    /// <summary>The icon in a box of 16 × 16, null for "no icon".</summary>
    public static DrawingGroup? Get(IconRef icon) => Cache.GetOrAdd(icon, static k =>
    {
        var g = new DrawingGroup();
        using (var dc = g.Open())
        {
            dc.DrawRectangle(Brushes.Transparent, null, new Rect(0, 0, 16, 16));
            if (!Paint(dc, k.Set, k.Index)) return null;
        }
        g.Freeze();
        return g;
    });

    internal static void Draw(DrawingContext dc, IconRef icon, Rect r)
    {
        if (Get(icon) is not { } d) return;
        dc.PushTransform(new MatrixTransform(r.Width / 16, 0, 0, r.Height / 16, r.X, r.Y));
        dc.DrawDrawing(d);
        dc.Pop();
    }

    private static bool Paint(DrawingContext dc, string set, int i)
    {
        switch (set)
        {
            case "3Arrows": Arrow(dc, i switch { 0 => 90, 1 => 0, _ => -90 }, i switch { 0 => Red, 1 => Yellow, _ => Green }); return true;
            case "3ArrowsGray": Arrow(dc, i switch { 0 => 90, 1 => 0, _ => -90 }, Gray); return true;
            case "4Arrows": Arrow(dc, i switch { 0 => 90, 1 => 45, 2 => -45, _ => -90 }, i switch { 0 => Red, 3 => Green, _ => Yellow }); return true;
            case "4ArrowsGray": Arrow(dc, i switch { 0 => 90, 1 => 45, 2 => -45, _ => -90 }, Gray); return true;
            case "5Arrows": Arrow(dc, i switch { 0 => 90, 1 => 45, 2 => 0, 3 => -45, _ => -90 }, i switch { 0 => Red, 4 => Green, _ => Yellow }); return true;
            case "5ArrowsGray": Arrow(dc, i switch { 0 => 90, 1 => 45, 2 => 0, 3 => -45, _ => -90 }, Gray); return true;
            case "3Triangles":
                if (i == 0) Poly(dc, Red, (2, 5), (14, 5), (8, 12));
                else if (i == 1) dc.DrawRectangle(B(Yellow), null, new Rect(2, 6.5, 12, 3));
                else Poly(dc, Green, (2, 11), (14, 11), (8, 4));
                return true;
            case "3TrafficLights1": Disc(dc, i switch { 0 => Red, 1 => Yellow, _ => Green }); return true;
            case "3TrafficLights2":
                dc.DrawRoundedRectangle(B(Dark), null, new Rect(1, 1, 14, 14), 2, 2);
                dc.DrawEllipse(B(i switch { 0 => Red, 1 => Yellow, _ => Green }), null, new Point(8, 8), 5, 5);
                return true;
            case "4TrafficLights": Disc(dc, i switch { 0 => Dark, 1 => Red, 2 => Yellow, _ => Green }); return true;
            case "4RedToBlack": Disc(dc, i switch { 0 => Dark, 1 => Gray, 2 => Pink, _ => Red }); return true;
            case "3Signs":
                if (i == 0) Poly(dc, Red, (8, 1), (15, 8), (8, 15), (1, 8));
                else if (i == 1) Poly(dc, Yellow, (8, 1.5), (15, 14), (1, 14));
                else Disc(dc, Green);
                return true;
            case "3Symbols":
                Disc(dc, i switch { 0 => Red, 1 => Yellow, _ => Green });
                Sign(dc, i, Colors.White, 0.62);
                return true;
            case "3Symbols2": Sign(dc, i, i switch { 0 => Red, 1 => Yellow, _ => Green }, 1); return true;
            case "3Flags":
                dc.DrawLine(P(Dark, 1.4), new Point(4, 2), new Point(4, 15));
                Poly(dc, i switch { 0 => Red, 1 => Yellow, _ => Green }, (4.7, 2), (14, 5.5), (4.7, 9));
                return true;
            case "3Stars": Star(dc, i); return true;
            case "4Rating" or "5Rating":
                var lit = set[0] == '4' ? i + 1 : i;
                for (var b = 0; b < 4; b++) dc.DrawRectangle(B(b < lit ? Blue : Pale), null, new Rect(1 + b * 3.6, 11 - b * 3, 2.8, 4 + b * 3));
                return true;
            case "5Quarters":
                dc.DrawEllipse(B(Colors.White), P(Dark, 1.2), new Point(8, 8), 6.4, 6.4);
                if (i == 4) dc.DrawEllipse(B(Dark), null, new Point(8, 8), 6.4, 6.4);
                else if (i > 0) dc.DrawGeometry(B(Dark), null, Pie(i * 90));
                return true;
            case "5Boxes":
                for (var b = 0; b < 4; b++)
                {
                    // bottom left, bottom right, top left, top right fill one after the other
                    var (x, y) = b switch { 0 => (1.5, 8.5), 1 => (8.5, 8.5), 2 => (1.5, 1.5), _ => (8.5, 1.5) };
                    dc.DrawRectangle(B(b < i ? Blue : Pale), null, new Rect(x, y, 6, 6));
                }
                return true;
        }
        return false;
    }

    private static SolidColorBrush B(Color c) => Ink.Brush(Ink.ToRgba(c));

    private static Pen P(Color c, double w) => Ink.Round(B(c), w);

    /// <summary>The thin darker edge all icons have.</summary>
    private static Pen Edge(Color c) => P(Color.FromRgb((byte)(c.R * 0.74), (byte)(c.G * 0.74), (byte)(c.B * 0.7)), 0.7);

    private static void Disc(DrawingContext dc, Color c) => dc.DrawEllipse(B(c), Edge(c), new Point(8, 8), 6.9, 6.9);

    private static void Arrow(DrawingContext dc, double angle, Color c)
    {
        dc.PushTransform(new RotateTransform(angle, 8, 8));
        Poly(dc, c, (0.9, 6.4), (9.6, 6.4), (5.6, 2.1), (9.2, 2.1), (15.1, 8), (9.2, 13.9), (5.6, 13.9), (9.6, 9.6), (0.9, 9.6));
        dc.Pop();
    }

    private static void Sign(DrawingContext dc, int i, Color c, double size)
    {
        dc.PushTransform(new ScaleTransform(size, size, 8, 8));
        var pen = P(c, 2.6);
        if (i == 0)
        {
            dc.DrawLine(pen, new Point(3, 3), new Point(13, 13));
            dc.DrawLine(pen, new Point(13, 3), new Point(3, 13));
        }
        else if (i == 1)
        {
            dc.DrawLine(P(c, 3), new Point(8, 2.5), new Point(8, 9));
            dc.DrawEllipse(B(c), null, new Point(8, 13.2), 1.7, 1.7);
        }
        else
        {
            dc.DrawLine(pen, new Point(2.5, 9), new Point(6, 12.8));
            dc.DrawLine(pen, new Point(6, 12.8), new Point(13.5, 3.5));
        }
        dc.Pop();
    }

    private static void Star(DrawingContext dc, int i)
    {
        var points = Enumerable.Range(0, 10).Select(k =>
        {
            double a = -Math.PI / 2 + k * Math.PI / 5, r = k % 2 == 0 ? 7.2 : 3;
            return (8 + r * Math.Cos(a), 8.4 + r * Math.Sin(a));
        }).ToArray();
        var g = Shape(points);
        var grey = P(Color.FromRgb(0x9A, 0x9A, 0x9A), 0.8);
        dc.DrawGeometry(B(i == 2 ? Gold : Colors.White), i == 2 ? Edge(Gold) : grey, g);
        if (i != 1) return;
        dc.PushClip(new RectangleGeometry(new Rect(0, 0, 8, 16)));
        dc.DrawGeometry(B(Gold), Edge(Gold), g);
        dc.Pop();
    }

    /// <summary>A slice from the top, clockwise.</summary>
    private static StreamGeometry Pie(double degrees)
    {
        var a = (degrees - 90) * Math.PI / 180;
        var g = new StreamGeometry();
        using (var c = g.Open())
        {
            c.BeginFigure(new Point(8, 8), true, true);
            c.LineTo(new Point(8, 1.6), false, false);
            c.ArcTo(new Point(8 + 6.4 * Math.Cos(a), 8 + 6.4 * Math.Sin(a)), new Size(6.4, 6.4), 0, degrees > 180, SweepDirection.Clockwise, false, false);
        }
        g.Freeze();
        return g;
    }

    private static StreamGeometry Shape(params (double X, double Y)[] p)
    {
        var g = new StreamGeometry();
        using (var c = g.Open())
        {
            c.BeginFigure(new Point(p[0].X, p[0].Y), true, true);
            foreach (var (x, y) in p.AsSpan(1)) c.LineTo(new Point(x, y), true, true);
        }
        g.Freeze();
        return g;
    }

    private static void Poly(DrawingContext dc, Color c, params (double, double)[] p) => dc.DrawGeometry(B(c), Edge(c), Shape(p));
}
