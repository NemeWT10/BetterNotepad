using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf;

namespace BetterNotepad.Sheet.Wpf.View;

/// <summary>An object as it would stand without being turned (sheet pixels), and its angle, clockwise in degrees.</summary>
internal readonly record struct ObjectFrame(Rect Box, double Angle)
{
    public Point Center => new(Box.X + Box.Width / 2, Box.Y + Box.Height / 2);

    /// <summary>The box Excel anchors to the cells: turned by about a quarter an object lies on its side.</summary>
    public Rect Place => ObjectState.IsQuarter(Angle) ? OnItsSide(Box) : Box;

    public static Rect OnItsSide(Rect r) => new(r.X + (r.Width - r.Height) / 2, r.Y + (r.Height - r.Width) / 2, r.Height, r.Width);

    /// <summary>A point as the object sees it, turned back around its middle.</summary>
    public Point Inside(Point p) => Angle == 0 ? p : new RotateTransform(-Angle, Center.X, Center.Y).Transform(p);

    /// <summary>
    /// Another box given in the object's own upright view: what stays in place there stays in place on the sheet, although the middle
    /// it turns around is another one now.
    /// </summary>
    public ObjectFrame With(Rect box)
    {
        if (Angle == 0) return this with { Box = box };
        var middle = new RotateTransform(Angle, Center.X, Center.Y).Transform(new Point(box.X + box.Width / 2, box.Y + box.Height / 2));
        return this with { Box = new Rect(middle.X - box.Width / 2, middle.Y - box.Height / 2, box.Width, box.Height) };
    }
}

/// <summary>A picture being cropped in place: the whole of it shows dimmed around the part that stays. Boxes in the picture's own upright view.</summary>
internal sealed class CropState(SheetDrawing item, ObjectFrame frame, Rect whole)
{
    public SheetDrawing Item { get; } = item;

    /// <summary>As it was when cropping began; the picture goes on turning around the middle of this.</summary>
    public ObjectFrame Frame { get; } = frame;

    public Rect Whole { get; } = whole;

    public Rect Cut { get; set; } = frame.Box;

    /// <summary>The uncropped picture, made for the size of <see cref="Whole"/>.</summary>
    public IPiece? Picture { get; set; }
}
