using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Timing;

namespace BetterNotepad.Slides.Wpf.Show.Engine;

/// <summary>What the player has to know about a slide: how large it is and where its shapes and their text stand. All in points on the slide.</summary>
internal interface IEffectStage
{
    Size Size { get; }

    /// <summary>The shape can be animated: it is on the slide itself, not hidden, not inside a group.</summary>
    bool Has(int shape);

    int ParagraphsOf(int shape);

    /// <summary>Something is seen of the shape besides its text: a fill, a line.</summary>
    bool HasBody(int shape);

    /// <summary>The upright box around a shape or some of its paragraphs.</summary>
    Rect BoxOf(EffectTarget target);

    /// <summary>The boxes of its letters or words in reading order; empty = it has no text to take apart.</summary>
    IReadOnlyList<Rect> PartsOf(EffectTarget target, IterationKind kind);

    /// <summary>A DrawingML color in the colors of the slide.</summary>
    Rgba? ColorOf(XElem color);
}

/// <summary>A color that becomes another one: a fixed one, or the same with another hue (0 … 1 = once around), saturation and lightness.</summary>
internal readonly record struct ColorChange(Rgba? To, double Hue = 0, double Saturation = 0, double Lightness = 0)
{
    public Rgba Of(Rgba c)
    {
        if (To is { } to) return new Rgba((to.Value & 0xFFFFFF) | ((uint)c.A << 24));
        var (h, s, l) = ColorMath.ToHsl(c);
        return ColorMath.FromHsl(((h + Hue) % 1 + 1) % 1, Math.Clamp(s + Saturation, 0, 1), Math.Clamp(l + Lightness, 0, 1), c.A / 255.0);
    }
}

/// <summary>Another look a shape takes on: colors, bold and underlined letters. Compared by content, so that a drawing made for one is used again.</summary>
internal sealed record LookChange
{
    public ColorChange? Fill { get; init; }
    public ColorChange? Line { get; init; }
    public ColorChange? Text { get; init; }
    /// <summary>Filled or outlined even when it was not before.</summary>
    public bool FillOn { get; init; }
    public bool LineOn { get; init; }
    public bool? Bold { get; init; }
    public bool? Underline { get; init; }
    public bool? Italic { get; init; }

    public LookChange And(LookChange o) => new()
    {
        Fill = o.Fill ?? Fill, Line = o.Line ?? Line, Text = o.Text ?? Text, FillOn = FillOn || o.FillOn, LineOn = LineOn || o.LineOn, Bold = o.Bold ?? Bold, Underline = o.Underline ?? Underline, Italic = o.Italic ?? Italic,
    };

    public static LookChange All(ColorChange c) => new() { Fill = c, Line = c, Text = c };
}

/// <summary>How a part of the slide looks at one moment. Filled anew for every picture; everything counts against how it was laid out.</summary>
internal sealed class ActorState
{
    public bool Visible;
    /// <summary>Moved by shares of the slide.</summary>
    public double X, Y;
    /// <summary>Width and height as shares of its own (ppt_w, ppt_h); below 0 = mirrored.</summary>
    public double W = 1, H = 1;
    /// <summary>Grown or shrunk on top of that.</summary>
    public double ScaleX = 1, ScaleY = 1;
    /// <summary>Degrees clockwise: added up by turning effects, and set by those that name an angle.</summary>
    public double Turn, Angle;
    public double Shear;
    /// <summary>The size of the letters, as a share of theirs.</summary>
    public double TextSize = 1;
    public double Opacity = 1;
    /// <summary>What it grows and turns around, on the slide.</summary>
    public Point Pivot;
    /// <summary>Filters that let only a part of it be seen, with the share they have come through.</summary>
    public readonly List<(string Name, bool In, double Share)> Filters = [];
    /// <summary>From the first to the last; each lies over the ones before with its share.</summary>
    public readonly List<(LookChange Change, double Share)> Looks = [];

    public void Reset(bool visible, Point pivot)
    {
        Visible = visible;
        X = Y = Turn = Angle = Shear = 0;
        W = H = ScaleX = ScaleY = TextSize = Opacity = 1;
        Pivot = pivot;
        Filters.Clear();
        Looks.Clear();
    }

    public bool IsPlain => Visible && X == 0 && Y == 0 && W == 1 && H == 1 && ScaleX == 1 && ScaleY == 1 && Turn == 0 && Angle == 0 && Shear == 0 && TextSize == 1 && Opacity == 1 && Filters.Count == 0 && Looks.Count == 0;

    public bool IsMoved => X != 0 || Y != 0 || W != 1 || H != 1 || ScaleX != 1 || ScaleY != 1 || Turn % 360 != 0 || Angle % 360 != 0 || Shear != 0;

    /// <summary>The way from where it was laid out to where it is now, on the slide.</summary>
    /// <param name="own">The angle the shape itself is turned by: it grows along its own sides.</param>
    public Matrix Move(Size slide, double own)
    {
        var m = Matrix.Identity;
        m.Translate(-Pivot.X, -Pivot.Y);
        double sx = W * ScaleX, sy = H * ScaleY;
        if (sx != 1 || sy != 1)
        {
            if (own != 0) m.Rotate(-own);
            // a matrix without an inverse makes WPF drop the whole picture
            m.Scale(Tiny(sx), Tiny(sy));
            if (own != 0) m.Rotate(own);
        }
        if (Shear != 0) m.Append(new Matrix(1, 0, Shear, 1, 0, 0));
        if (Turn + Angle != 0) m.Rotate(Turn + Angle);
        m.Translate(Pivot.X + X * slide.Width, Pivot.Y + Y * slide.Height);
        return m;

        static double Tiny(double v) => Math.Abs(v) < 1e-5 ? 1e-5 : v;
    }
}
