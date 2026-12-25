using System.Windows;
using BetterNotepad.Office;

namespace BetterNotepad.Sheet.Wpf.Geometry;

/// <summary>Where the anchor of a drawing puts it among the rows and columns: the same on the screen and on paper.</summary>
internal static class ObjectPlace
{
    /// <summary>In device pixels, counted from the first row and column.</summary>
    /// <param name="scale">Device pixels per pixel of Excel.</param>
    public static Rect Of(DrawingAnchor a, AxisMap rows, AxisMap columns, double scale)
    {
        double Px(long emu) => emu / Units.EmuPerPixel * scale;
        if (a.Kind == AnchorKind.Absolute) return new Rect(Px(a.From.X), Px(a.From.Y), Math.Max(0, Px(a.Width)), Math.Max(0, Px(a.Height)));
        double X(in AnchorPoint p) => columns.Offset(p.Column) + Math.Min(Px(p.X), columns.Size(p.Column));
        double Y(in AnchorPoint p) => rows.Offset(p.Row) + Math.Min(Px(p.Y), rows.Size(p.Row));
        double x = X(a.From), y = Y(a.From);
        if (a.Kind == AnchorKind.OneCell) return new Rect(x, y, Math.Max(0, Px(a.Width)), Math.Max(0, Px(a.Height)));
        return new Rect(x, y, Math.Max(0, X(a.To) - x), Math.Max(0, Y(a.To) - y));
    }
}
