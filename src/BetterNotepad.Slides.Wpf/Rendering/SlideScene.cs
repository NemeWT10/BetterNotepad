using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Wpf.Rendering;

/// <summary>What lies behind a page's own shapes: its paint and the shapes of its master and layout.</summary>
internal sealed class BackdropPiece(Size size, PaintSource? paint, PaintSourceReader brushes, IReadOnlyList<Piece> shapes) : IPiece
{
    public double Width => size.Width;
    public double Height => size.Height;
    public double Baseline => size.Height;
    public IReadOnlyList<Piece> Shapes => shapes;

    public IEnumerable<(string Part, PictureEffects Effects)> Pictures => shapes.SelectMany(static s => s.Pictures).Concat(paint is not null && brushes.PictureOf(paint) is { } p ? [p] : []);

    public void Draw(DrawingContext dc)
    {
        DrawPaint(dc);
        SlideScene.Draw(dc, shapes);
    }

    /// <summary>Only the paint, for prints that treat it and the shapes on it differently.</summary>
    public void DrawPaint(DrawingContext dc)
    {
        var box = new Rect(size);
        if (paint is not null && paint.Fill is not NoFill && brushes.Brush(paint, box, Matrix.Identity) is { } brush) dc.DrawRectangle(brush, null, box);
    }
}

/// <summary>What a scene was made from.</summary>
internal sealed record SceneOrigin(Presentation Presentation, PageResolver Look, SceneOptions Options);

/// <summary>A page ready to be drawn.</summary>
internal sealed class SlideScene : ISlideScene
{
    private readonly BackdropPiece _backdrop;
    private readonly IReadOnlyList<Piece> _shapes;
    private readonly SceneHost _host;
    private Dictionary<int, IShapePiece>? _byId;

    public SlideScene(SlidePage page, Size size, BackdropPiece backdrop, IReadOnlyList<Piece> shapes, SceneHost host, SceneOrigin origin)
    {
        (Page, Width, Height, _backdrop, _shapes, _host, Origin) = (page, size.Width, size.Height, backdrop, shapes, host, origin);
        host.Join(this);
    }

    internal SceneOrigin Origin { get; }

    public SlidePage Page { get; }
    public double Width { get; }
    public double Height { get; }
    public double Baseline => Height;
    public IPiece Backdrop => _backdrop;
    public IReadOnlyList<IShapePiece> Shapes => _shapes;

    internal IEnumerable<Piece> AllPieces => Within(_backdrop.Shapes.Concat(_shapes));

    private static IEnumerable<Piece> Within(IEnumerable<Piece> list)
    {
        foreach (var p in list)
        {
            yield return p;
            if (p is not GroupPiece g) continue;
            foreach (var c in Within(g.Members)) yield return c;
        }
    }

    public IShapePiece? Find(int shape)
    {
        var all = Volatile.Read(ref _byId);
        if (all is null)
        {
            all = [];
            foreach (var p in Within(_shapes)) all.TryAdd(p.Shape.Id, p);
            Volatile.Write(ref _byId, all);
        }
        return all.GetValueOrDefault(shape);
    }

    public bool IsLoading => _backdrop.Pictures.Concat(_shapes.SelectMany(static s => s.Pictures)).Any(p => !_host.Has(p.Part, p.Effects));

    public event Action? Ready;

    internal void TellReady() => Ready?.Invoke();

    public void Draw(DrawingContext dc)
    {
        // while editing, what hangs over the edge is seen beside the slide
        var clips = Origin.Options.Use != SceneUse.Edit;
        if (clips) dc.PushClip(new RectangleGeometry(new Rect(0, 0, Width, Height)).Frozen());
        _backdrop.Draw(dc);
        Draw(dc, _shapes);
        if (clips) dc.Pop();
    }

    internal static void Draw(DrawingContext dc, IReadOnlyList<Piece> shapes)
    {
        foreach (var s in shapes)
        {
            dc.PushTransform(new MatrixTransform(s.ToPage).Frozen());
            s.Draw(dc);
            dc.Pop();
        }
    }
}
