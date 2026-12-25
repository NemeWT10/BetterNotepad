using System.Windows;
using System.Windows.Media;

namespace BetterNotepad.Office.Wpf.Viewing;

/// <summary>The red wave under a misspelled word.</summary>
internal static class Squiggle
{
    private static readonly Pen Wave = Make();

    /// <summary>From (x, y) to the right; points of the page.</summary>
    public static void Draw(DrawingContext dc, double x, double y, double width)
    {
        // the brush is tiled from the corner of the page: the wave has to begin at the word
        dc.PushTransform(new TranslateTransform(x, y));
        dc.DrawLine(Wave, new Point(0, 1), new Point(width, 1));
        dc.Pop();
    }

    private static Pen Make()
    {
        // one wave as a tile: a long squiggle is a single line
        var g = new StreamGeometry();
        using (var c = g.Open())
        {
            c.BeginFigure(new Point(0, 1.5), false, false);
            c.PolyBezierTo([new Point(0.75, 0), new Point(0.75, 0), new Point(1.5, 0.75), new Point(2.25, 1.5), new Point(2.25, 1.5), new Point(3, 0.75)], true, true);
        }
        g.Freeze();
        var line = new Pen(new SolidColorBrush(Color.FromRgb(0xE5, 0x48, 0x4D)), 0.65);
        line.Freeze();
        var tile = new DrawingBrush(new GeometryDrawing(null, line, g)) { TileMode = TileMode.Tile, Viewport = new Rect(0, 0, 3, 2), ViewportUnits = BrushMappingMode.Absolute, Viewbox = new Rect(0, -0.2, 3, 2), ViewboxUnits = BrushMappingMode.Absolute };
        tile.Freeze();
        var p = new Pen(tile, 2);
        p.Freeze();
        return p;
    }
}
