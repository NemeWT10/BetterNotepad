using System.Collections.Concurrent;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Sheet.Wpf.Drawing;

/// <summary>Frozen brushes and pens by color, shared by everything that draws cells (a sheet uses a handful of them again and again).</summary>
internal static class Ink
{
    private static readonly ConcurrentDictionary<uint, SolidColorBrush> Brushes = new();
    private static readonly ConcurrentDictionary<(uint, double), Pen> Pens = new();

    public static SolidColorBrush Brush(Rgba c) => Brushes.GetOrAdd(c.Value, static v =>
    {
        var b = new SolidColorBrush(Color.FromArgb((byte)(v >> 24), (byte)(v >> 16), (byte)(v >> 8), (byte)v));
        b.Freeze();
        return b;
    });

    public static Pen Pen(Rgba c, double width) => Pens.GetOrAdd((c.Value, width), static k =>
    {
        var p = new Pen(Brush(new Rgba(k.Item1)), k.Item2);
        p.Freeze();
        return p;
    });

    /// <summary>A pen with round ends for marks and icons.</summary>
    public static Pen Round(Brush b, double width)
    {
        var p = new Pen(b, width) { StartLineCap = PenLineCap.Round, EndLineCap = PenLineCap.Round, LineJoin = PenLineJoin.Round };
        p.Freeze();
        return p;
    }

    public static Rgba ToRgba(Color c) => Rgba.From(c.A, c.R, c.G, c.B);

    public static Color ToColor(Rgba c) => Color.FromArgb(c.A, c.R, c.G, c.B);

    /// <summary>Forgets colors nobody uses (the last sheet was closed).</summary>
    public static void Trim()
    {
        Brushes.Clear();
        Pens.Clear();
    }
}
