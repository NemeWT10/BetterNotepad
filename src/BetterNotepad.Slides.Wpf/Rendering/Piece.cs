using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Wpf.Rendering;

/// <summary>How something stands on the page after everything around it is counted in: its middle, its turn and mirroring. Sizes are never stretched by this.</summary>
internal readonly record struct Standing(Point Middle, double Angle, bool FlipH, bool FlipV)
{
    public static Standing Page => default;

    /// <summary>What is seen is mirrored: writing would be too.</summary>
    public bool Mirrored => FlipH != FlipV;

    /// <summary>From the measures of a box of this size to the page.</summary>
    public Matrix ToPage(Size size)
    {
        var m = Matrix.Identity;
        m.Translate(-size.Width / 2, -size.Height / 2);
        m.Scale(FlipH ? -1 : 1, FlipV ? -1 : 1);
        if (Angle != 0) m.Rotate(Angle);
        m.Translate(Middle.X, Middle.Y);
        return m;
    }

    /// <summary>Something inside a group whose own measures (points, before turning) are <paramref name="group"/> large.</summary>
    public Standing Inside(Standing inner, Size group)
    {
        // the group's mirroring turns the other way round what stands in it
        return new Standing(ToPage(group).Transform(inner.Middle), Whole(Angle + (Mirrored ? -inner.Angle : inner.Angle)), FlipH != inner.FlipH, FlipV != inner.FlipV);
    }

    public static double Whole(double angle) => (angle % 360 + 360) % 360;
}

/// <summary>A fill and the space it stretches over: the shape itself, the group around it (a:grpFill), or the page (a shape filled with the slide's background).</summary>
internal sealed record PaintSource(Fill Fill, string Part)
{
    /// <summary>Null = the box of whatever is painted.</summary>
    public (Rect Box, Matrix ToPage)? Space { get; init; }
}

/// <summary>What a piece depends on besides the shape itself. When it is the same for the next version of the page, the piece stays.</summary>
internal sealed record PieceKey(PageResolver Look, Standing Standing, Size Size, PaintSource? Group)
{
    /// <summary>The data of a chart or drawing part, the page's background: anything compared by identity.</summary>
    public object? Data { get; init; }
}

/// <summary>What all shapes of a scene have in common.</summary>
internal abstract class Piece : IShapePiece
{
    protected Piece(SceneHost host, Shape shape, PieceKey key)
    {
        (Host, Shape, Key, Width, Height) = (host, shape, key, key.Size.Width, key.Size.Height);
        ToPage = key.Standing.ToPage(key.Size);
    }

    protected SceneHost Host { get; }

    internal double HostSharpness => Host.SharpnessNow;

    public PieceKey Key { get; }
    public Shape Shape { get; }
    public double Width { get; protected init; }
    public double Height { get; protected init; }
    public double Baseline => Height;
    public Matrix ToPage { get; protected init; }

    /// <summary>The slide number or the time its text shows; null when it shows none.</summary>
    public int? Number { get; init; }
    public DateTime? Time { get; init; }

    public Rect Bounds => _bounds ??= Rect.Transform(Extent(), ToPage) is var r && r.IsEmpty ? Rect.Transform(new Rect(0, 0, Width, Height), ToPage) : r;
    private Rect? _bounds;

    /// <summary>Everything painted, in the piece's own measures.</summary>
    protected abstract Rect Extent();

    public virtual Geometry Outline => _outline ??= new RectangleGeometry(new Rect(0, 0, Width, Height)).Frozen();
    private Geometry? _outline;

    public virtual bool IsSolid => true;
    public virtual ITextFlow? Text => null;
    public virtual Matrix TextToShape => Matrix.Identity;
    public virtual ITablePiece? Table => null;
    public virtual IReadOnlyList<IShapePiece> Children => [];

    /// <summary>The pictures it shows.</summary>
    public virtual IEnumerable<(string Part, PictureEffects Effects)> Pictures => [];

    public virtual void Draw(DrawingContext dc) => DrawWithoutText(dc);

    public abstract void DrawWithoutText(DrawingContext dc);

    /// <summary>Works out what takes time (soft shadows, charts) before the first drawing, on the thread that makes the scene.</summary>
    public virtual void Prepare()
    {
    }

    /// <summary>Paints everything in one color: a hard shadow.</summary>
    public virtual void DrawFlat(DrawingContext dc, Brush brush) => dc.DrawRectangle(brush, null, new Rect(0, 0, Width, Height));

    /// <summary>Adds what is painted to a map.</summary>
    /// <param name="to">From the piece's measures to the map's.</param>
    /// <returns>False while a picture that matters is still missing.</returns>
    public virtual bool Cover(AlphaMap map, Matrix to)
    {
        map.Add(new RectangleGeometry(new Rect(0, 0, Width, Height)), to);
        return true;
    }

    /// <summary>Adds the letters where they are seen besides the shape itself.</summary>
    public virtual void CoverWords(AlphaMap map, Matrix to)
    {
    }

    /// <summary>The same for the face of a shape alone, before it is turned in space.</summary>
    public virtual bool CoverFace(AlphaMap map, Matrix to) => Cover(map, to);

    /// <summary>The box effects are measured from, in the piece's own measures.</summary>
    public virtual Rect PaintedBox => new(0, 0, Width, Height);

    /// <summary>The upright box around what is painted, seen through a matrix that turns it.</summary>
    public virtual Rect BoxIn(Matrix to) => Rect.Transform(PaintedBox, to);

    public virtual Rect FaceBox => PaintedBox;
}
