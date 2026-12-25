using System.Windows;
using System.Windows.Media;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View.Objects;

/// <summary>A shape under the pointer.</summary>
/// <param name="Top">The shape of the slide: a group when the pointer is over one of its members.</param>
/// <param name="Piece">The very shape, inside of all groups.</param>
/// <param name="Local">The place in that shape's own measures.</param>
internal readonly record struct ShapeHit(IShapePiece Top, IShapePiece Piece, Point Local)
{
    public int Id => Top.Shape.Id;
}

/// <summary>Finds what lies under the pointer on a scene.</summary>
internal static class ShapeHits
{
    /// <summary>All shapes at a place of the slide, the front one first. Those that are locked against selecting are left out.</summary>
    /// <param name="reach">How far beside a line a click still counts, points.</param>
    public static List<ShapeHit> At(ISlideScene scene, Point page, double reach)
    {
        var found = new List<ShapeHit>();
        for (var i = scene.Shapes.Count - 1; i >= 0; i--)
        {
            var top = scene.Shapes[i];
            if (top.Shape.Locks.HasFlag(ShapeLocks.Select)) continue;
            if (Inside(top, page, reach) is { } hit) found.Add(new ShapeHit(top, hit.Piece, hit.Local));
        }
        return found;
    }

    private static (IShapePiece Piece, Point Local)? Inside(IShapePiece piece, Point page, double reach)
    {
        if (piece.Shape is GroupShape)
        {
            for (var i = piece.Children.Count - 1; i >= 0; i--)
                if (Inside(piece.Children[i], page, reach) is { } hit) return hit;
            return null;
        }
        if (ToLocal(piece, page) is not { } p) return null;
        if (piece.Outline.FillContains(p)) return (piece, p);
        return reach > 0 && piece.Outline.StrokeContains(new Pen(Brushes.Black, 2 * reach), p) ? (piece, p) : null;
    }

    /// <summary>A place of the slide in a shape's own measures; null for a shape squeezed to nothing.</summary>
    public static Point? ToLocal(IShapePiece piece, Point page)
    {
        var m = piece.ToPage;
        if (!m.HasInverse) return null;
        m.Invert();
        return m.Transform(page);
    }

    /// <summary>The shapes that lie wholly inside of a rectangle drawn with the pointer.</summary>
    public static List<int> Within(ISlideScene scene, Rect area) =>
        [.. scene.Shapes.Where(s => !s.Shape.Locks.HasFlag(ShapeLocks.Select) && area.Contains(BoxOf(s))).Select(static s => s.Shape.Id)];

    /// <summary>The upright box around a shape without its shadow and text that sticks out.</summary>
    public static Rect BoxOf(IShapePiece piece) => Rect.Transform(new Rect(0, 0, piece.Width, piece.Height), piece.ToPage);
}
