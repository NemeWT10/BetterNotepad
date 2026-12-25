using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.Rendering;

/// <summary>A frame with something in it that draws itself: a chart, a diagram, the slide on a notes page.</summary>
/// <param name="inner">Null = nothing can be shown: a box with <paramref name="words"/>.</param>
internal sealed class FramePiece(SceneHost host, Shape shape, PieceKey key, IPiece? inner, string? words) : Piece(host, shape, key)
{
    private DrawingGroup? _drawing;
    private (double Pixels, DrawingGroup Drawing)? _crisp;

    public override IEnumerable<(string Part, PictureEffects Effects)> Pictures => inner is GroupPiece g ? g.Pictures : [];

    protected override Rect Extent() => new(0, 0, Width, Height);

    // pictures arrive later: only what never changes is kept
    public override void Prepare()
    {
        if (inner is Piece p) p.Prepare();
        else if (inner is not null and not ILoadingPiece and not ISlideScene) _ = Shown(inner);
    }

    private DrawingGroup Drawing(IPiece piece)
    {
        if (_drawing is { } known) return known;
        var g = new DrawingGroup();
        using (var dc = g.Open()) piece.Draw(dc);
        return _drawing = g.Frozen();
    }

    /// <summary>The drawing as it is best for the screen it is shown on; as it is for paper.</summary>
    private DrawingGroup Shown(IPiece piece)
    {
        var pixels = Host.PixelGrid;
        if (pixels <= 0) return Drawing(piece);
        if (_crisp is { } known && known.Pixels == pixels) return known.Drawing;
        var made = Strokes.Crisp(Drawing(piece), pixels);
        _crisp = (pixels, made);
        return made;
    }

    public override void DrawWithoutText(DrawingContext dc)
    {
        if (inner is null) Paint.Placeholder(dc, new Rect(0, 0, Width, Height), words);
        else if (inner is ISlideScene s)
        {
            var clip = new RectangleGeometry(new Rect(0, 0, Width, Height)).Frozen();
            dc.PushClip(clip);
            dc.PushTransform(new MatrixTransform(Width / Math.Max(s.Width, 1), 0, 0, Height / Math.Max(s.Height, 1), 0, 0).Frozen());
            s.Draw(dc);
            dc.Pop();
            dc.Pop();
            dc.DrawGeometry(null, new Pen(Paint.Solid(Rgba.Black), 0.75).Frozen(), clip);
        }
        else if (inner is Piece or ILoadingPiece) inner.Draw(dc);
        else dc.DrawDrawing(Shown(inner));
    }
}

/// <summary>Shapes that belong together. Its members stand on the page by themselves; drawn as one it puts them back into its own measures.</summary>
internal sealed class GroupPiece(SceneHost host, Shape shape, PieceKey key, IReadOnlyList<Piece> children, EffectLook effects) : Piece(host, shape, key)
{
    private EffectPainter? _effects;

    private EffectPainter? Effects => effects.Any ? _effects ??= new EffectPainter(this, effects) : null;

    public override IReadOnlyList<IShapePiece> Children => children;

    public IReadOnlyList<Piece> Members => children;

    public override bool IsSolid => false;

    public override Geometry Outline
    {
        get
        {
            if (_outline is { } known) return known;
            var all = new GeometryGroup { FillRule = FillRule.Nonzero };
            foreach (var c in children)
            {
                var g = c.Outline.Clone();
                g.Transform = new MatrixTransform((c.Outline.Transform?.Value ?? Matrix.Identity) * Into(c));
                all.Children.Add(g);
            }
            return _outline = all.Frozen();
        }
    }
    private Geometry? _outline;

    public override IEnumerable<(string Part, PictureEffects Effects)> Pictures => children.SelectMany(static c => c.Pictures);

    /// <summary>From a member's measures to the group's.</summary>
    private Matrix Into(Piece member)
    {
        var back = ToPage;
        back.Invert();
        return member.ToPage * back;
    }

    public override Rect PaintedBox
    {
        get
        {
            var all = Rect.Empty;
            foreach (var c in children) all.Union(Rect.Transform(c.PaintedBox, Into(c)));
            return all.IsEmpty ? new Rect(0, 0, Width, Height) : all;
        }
    }

    protected override Rect Extent()
    {
        var back = ToPage;
        back.Invert();
        var all = Rect.Empty;
        foreach (var c in children) all.Union(Rect.Transform(c.Bounds, back));
        return all.IsEmpty ? new Rect(0, 0, Width, Height) : Effects?.Extent(all) ?? all;
    }

    public override void Prepare()
    {
        foreach (var c in children) c.Prepare();
        Effects?.Prepare();
    }

    public override void Draw(DrawingContext dc) => Draw(dc, static (c, d) => c.Draw(d));

    public override void DrawWithoutText(DrawingContext dc) => Draw(dc, static (c, d) => c.DrawWithoutText(d));

    private void Draw(DrawingContext dc, Action<Piece, DrawingContext> one)
    {
        Effects?.DrawBehind(dc);
        Effects?.DrawMirror(dc, All);
        All(dc);

        void All(DrawingContext d) => Each(d, c => one(c, d));
    }

    private void Each(DrawingContext dc, Action<Piece> one)
    {
        foreach (var c in children)
        {
            dc.PushTransform(new MatrixTransform(Into(c)).Frozen());
            one(c);
            dc.Pop();
        }
    }

    public override void DrawFlat(DrawingContext dc, Brush brush) => Each(dc, c => c.DrawFlat(dc, brush));

    public override bool Cover(AlphaMap map, Matrix to)
    {
        var complete = true;
        foreach (var c in children) complete &= c.Cover(map, Into(c) * to);
        return complete;
    }

    public override void CoverWords(AlphaMap map, Matrix to)
    {
        foreach (var c in children) c.CoverWords(map, Into(c) * to);
    }
}
