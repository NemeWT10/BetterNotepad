using System.Windows;
using System.Windows.Media;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Wpf.Typesetting;

/// <summary>
/// The room of a text as the lines see it: they always run from left to right and follow each other downwards; <see cref="ToRoom"/> turns
/// that into the place in the shape. Vertical and upright text differ from ordinary text only here.
/// </summary>
internal sealed class TextFrame
{
    public TextFrame(BodyLook look, Size room, double shapeRotation)
    {
        Look = look;
        var direction = look.Direction;
        IsStacked = direction is "wordArtVert" or "wordArtVertRtl";
        KeepsIdeographsUpright = direction is "eaVert" or "mongolianVert";
        // the columns of these follow each other from left to right
        IsReversed = direction is "wordArtVert" or "mongolianVert";
        double w = Known(room.Width), h = Known(room.Height), rotation = look.Rotation;
        var m = Matrix.Identity;
        if (look.Upright && shapeRotation != 0)
        {
            var turn = (shapeRotation % 360 + 360) % 360;
            rotation -= turn;
            if (turn is >= 45 and < 135 or >= 225 and < 315)
            {
                // the text sees the shape lying on its side
                m.Translate((w - h) / 2, (h - w) / 2);
                (w, h) = (h, w);
            }
        }
        if (rotation != 0)
        {
            var turned = Matrix.Identity;
            turned.RotateAt(rotation, w / 2, h / 2);
            m = turned * m;
        }
        (Width, Height, Left, Top, Right, Bottom) = (w, h, look.Left, look.Top, look.Right, look.Bottom);
        if (direction == "vert270")
        {
            m = new Matrix(0, -1, 1, 0, 0, h) * m;
            (Width, Height, Left, Top, Right, Bottom) = (h, w, look.Bottom, look.Left, look.Top, look.Right);
        }
        else if (direction != "horz")
        {
            m = new Matrix(0, 1, -1, 0, w, 0) * m;
            (Width, Height, Left, Top, Right, Bottom) = (h, w, look.Top, look.Right, look.Bottom, look.Left);
        }
        // insets that leave no room share what is there
        if (Left + Right > Width && double.IsFinite(Width)) (Left, Right) = (Left - (Left + Right - Width) / 2, Right - (Left + Right - Width) / 2);
        IsVertical = direction != "horz";
        ToRoom = m;
        // a direction without an end: text in it neither wraps nor stands at the far edge
        HasWidth = double.IsFinite(IsVertical ? room.Height : room.Width);
        HasHeight = double.IsFinite(IsVertical ? room.Width : room.Height);
        Wraps = look.Wrap && HasWidth;
        Columns = Math.Max(1, look.Columns);
        InnerWidth = Math.Max(0, Width - Left - Right);
        InnerHeight = Math.Max(0, Height - Top - Bottom);
        ColumnGap = Columns > 1 ? look.ColumnGap : 0;
        ColumnWidth = Math.Max(0, (InnerWidth - ColumnGap * (Columns - 1)) / Columns);

        static double Known(double v) => double.IsFinite(v) ? v : 0;
    }

    public BodyLook Look { get; }
    public double Width { get; }
    public double Height { get; }
    /// <summary>The insets as the lines see them.</summary>
    public double Left { get; }
    public double Top { get; }
    public double Right { get; }
    public double Bottom { get; }
    public double InnerWidth { get; }
    public double InnerHeight { get; }
    public int Columns { get; }
    public double ColumnGap { get; }
    public double ColumnWidth { get; }
    public bool Wraps { get; }
    public bool HasWidth { get; }
    public bool HasHeight { get; }
    /// <summary>Lines run down or up in the room.</summary>
    public bool IsVertical { get; }
    /// <summary>Letters stand one below the other.</summary>
    public bool IsStacked { get; }
    public bool KeepsIdeographsUpright { get; }
    public bool IsReversed { get; }
    /// <summary>From the lines' measures to the room's.</summary>
    public Matrix ToRoom { get; }

    /// <summary>Where a column begins.</summary>
    public double ColumnLeft(int column) => Left + (Look.ColumnsRightToLeft ? Columns - 1 - column : column) * (ColumnWidth + ColumnGap);
}
