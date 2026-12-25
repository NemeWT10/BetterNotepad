using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Wpf.Drawing;

/// <summary>What the parts of one piece share: its pictures and the way to say that one of them arrived.</summary>
internal sealed class PieceHost(DrawingFactory factory, PictureStore store)
{
    private readonly List<(string Part, PictureEffects Effects)> _pictures = [];

    public DrawingFactory Factory => factory;

    public Action? Ready { get; set; }

    public bool IsLoading => _pictures.Any(p => !store.Has(p.Part, p.Effects));

    public void Uses(string part, PictureEffects effects) => _pictures.Add((part, effects));

    public BitmapSource? Picture(string part, PictureEffects effects, double widthInPoints, double heightInPoints, out bool failed)
    {
        var k = Printing.PrintScope.PixelsPerPoint ?? factory.PixelsPerPoint;
        return store.Get(part, effects, widthInPoints * k, heightInPoints * k, out failed, () => Ready?.Invoke());
    }

    public Size? PointsOf(string part, PictureEffects effects) => store.PointsOf(part, effects);
}

/// <summary>A part of a drawing at its place inside the parent (points). Immutable once built.</summary>
internal abstract class Node
{
    public Rect Box { get; set; }
    /// <summary>Degrees clockwise around the middle of the box.</summary>
    public double Rotation { get; set; }
    public bool FlipH { get; set; }
    public bool FlipV { get; set; }

    /// <summary>For something in a group that grew with its text: how large the group has to be for it.</summary>
    public Size? Grown { get; set; }

    /// <summary>From the measures of the box to those of the parent.</summary>
    protected Matrix Place
    {
        get
        {
            var m = Matrix.Identity;
            if (Rotation != 0) m.RotateAt(Rotation, Box.Width / 2, Box.Height / 2);
            m.Translate(Box.X, Box.Y);
            return m;
        }
    }

    /// <summary>The texts in it. <paramref name="outer"/>: from the parent to the whole drawing.</summary>
    public virtual void AddTexts(List<TextPlace> into, Matrix outer)
    {
    }

    public void Draw(DrawingContext dc)
    {
        var m = Place;
        if (m.IsIdentity) Render(dc);
        else
        {
            dc.PushTransform(new MatrixTransform(m).Frozen());
            Render(dc);
            dc.Pop();
        }
    }

    /// <summary>Draws with the box's top left corner at (0, 0), rotation applied; flips are the node's own business (text is never mirrored).</summary>
    protected abstract void Render(DrawingContext dc);
}

/// <summary>Shapes that move, turn and mirror together.</summary>
internal sealed class GroupNode : Node
{
    public List<Node> Children { get; } = [];

    /// <summary>Mirrors the children in place: positions, turns and their own flips. Text stays readable.</summary>
    public void ApplyFlips()
    {
        if (!FlipH && !FlipV) return;
        foreach (var c in Children)
        {
            c.Box = new Rect(FlipH ? Box.Width - c.Box.X - c.Box.Width : c.Box.X, FlipV ? Box.Height - c.Box.Y - c.Box.Height : c.Box.Y, c.Box.Width, c.Box.Height);
            if (FlipH != FlipV) c.Rotation = -c.Rotation;
            c.FlipH ^= FlipH;
            c.FlipV ^= FlipV;
            if (c is GroupNode g)
            {
                (var h, var v) = (g.FlipH, g.FlipV);
                (g.FlipH, g.FlipV) = (FlipH, FlipV);
                g.ApplyFlips();
                (g.FlipH, g.FlipV) = (h, v);
            }
        }
    }

    protected override void Render(DrawingContext dc)
    {
        foreach (var c in Children) c.Draw(dc);
    }

    public override void AddTexts(List<TextPlace> into, Matrix outer)
    {
        foreach (var c in Children) c.AddTexts(into, Place * outer);
    }

    /// <summary>A shape in it became higher or wider with its text: the group reaches as far, the other shapes stay as they are.</summary>
    public void GrowWithChildren()
    {
        if (!Children.Exists(static c => c.Grown is not null)) return;
        Grown = new Size(Math.Max(Box.Width, Children.Max(static c => c.Box.X + (c.Grown ?? c.Box.Size).Width)), Math.Max(Box.Height, Children.Max(static c => c.Box.Y + (c.Grown ?? c.Box.Size).Height)));
    }
}

/// <summary>A box with words where something cannot be drawn.</summary>
internal sealed class PlaceholderNode(string? text) : Node
{
    protected override void Render(DrawingContext dc) => Paint.Placeholder(dc, new Rect(0, 0, Box.Width, Box.Height), text);
}

/// <summary>Another piece (a chart) inside a drawing.</summary>
internal sealed class PieceNode(IPiece piece) : Node
{
    protected override void Render(DrawingContext dc) => piece.Draw(dc);
}

/// <summary>Text inside a shape: laid out, placed, turned.</summary>
internal sealed record ShapeText(IPiece Piece, Rect Room, double Turn, bool Clip, string Anchor)
{
    /// <summary>The room with the distances to the edge around it.</summary>
    public Rect Whole { get; init; } = Room;

    /// <summary>What does not fit is shown all the same, at the place it has when it is cut: while somebody writes.</summary>
    public bool ShowsAll { get; init; }

    private Matrix Place
    {
        get
        {
            var m = Matrix.Identity;
            // the text was laid out for a room of width x height; for turned text the room lies on its side
            var sideways = Math.Abs(Turn % 180) == 90;
            double w = sideways ? Room.Height : Room.Width, h = sideways ? Room.Width : Room.Height;
            var top = Anchor switch { "ctr" => (h - Piece.Height) / 2, "b" => h - Piece.Height, _ => 0 };
            if (Clip && top < 0) top = 0;
            m.Translate(-w / 2, -h / 2 + top);
            m.Rotate(Turn);
            m.Translate(Room.X + Room.Width / 2, Room.Y + Room.Height / 2);
            return m;
        }
    }

    public void AddTo(List<TextPlace> into, Matrix shape)
    {
        var m = Place;
        Rect? cut = null;
        if (Clip && !ShowsAll)
        {
            var back = m;
            back.Invert();
            cut = Rect.Transform(new Rect(Room.X - 1, Room.Y - 1, Room.Width + 2, Room.Height + 2), back);
        }
        if (Piece is StretchedPiece s) into.Add(new TextPlace(s.Inner, (s.Stretch ?? Matrix.Identity) * m * shape, null, Whole, shape));
        else into.Add(new TextPlace(Piece, m * shape, cut, Whole, shape));
    }

    public void Draw(DrawingContext dc)
    {
        var m = Place;
        // behind a clip letters are smoothed in another way: one that cuts nothing keeps them as they are
        double far = ShowsAll ? 10000 : 1;
        if (Clip) dc.PushClip(new RectangleGeometry(new Rect(Room.X - far, Room.Y - far, Room.Width + 2 * far, Room.Height + 2 * far)).Frozen());
        dc.PushTransform(new MatrixTransform(m).Frozen());
        Piece.Draw(dc);
        dc.Pop();
        if (Clip) dc.Pop();
    }
}

/// <summary>A shape or picture: outline, fill, line, shadow and text.</summary>
internal sealed class ShapeNode(PieceHost host) : Node
{
    private List<(Geometry Geometry, OutlinePath Path)>? _geometry;

    public required ShapeOutline Outline { get; init; }
    public required ShapeLook Look { get; init; }

    /// <summary>For pictures: a plain rectangle is drawn as an image, not as a filled outline.</summary>
    public bool IsPlainBox { get; init; }

    /// <summary>The line goes around the shape instead of along its edge (pictures).</summary>
    public bool LineOutside { get; set; }

    public ShapeText? Text { get; set; }

    /// <summary>The height the shape needs for its text when it grows with it.</summary>
    public double? FitHeight { get; set; }

    /// <summary>The width it needs for vertical text, or for text that does not wrap.</summary>
    public double? FitWidth { get; set; }

    public override void AddTexts(List<TextPlace> into, Matrix outer) => Text?.AddTo(into, Place * outer);

    protected override void Render(DrawingContext dc)
    {
        var g = _geometry ??= Outline.Paths.Select(p => (p.ToGeometry(), p)).ToList();
        var box = new Rect(0, 0, Box.Width, Box.Height);
        var flipped = FlipH || FlipV;
        if (flipped) dc.PushTransform(new MatrixTransform(FlipH ? -1 : 1, 0, 0, FlipV ? -1 : 1, FlipH ? Box.Width : 0, FlipV ? Box.Height : 0).Frozen());

        if (Look.Shadow is { } shadow && Look.Fill is not NoFill)
        {
            // the shadow falls the same way whatever the shape's flips
            var angle = shadow.Angle - Rotation;
            if (FlipH) angle = 180 - angle;
            if (FlipV) angle = -angle;
            foreach (var (geometry, p) in g)
                if (p.Shade != PathShade.None) Paint.DrawShadow(dc, geometry, shadow with { Angle = angle }, box, 0);
        }

        var pen = Paint.Pen(Look.Line, box, PictureBrush);
        if (LineOutside && pen is not null && Box is { Width: > 0, Height: > 0 })
        {
            foreach (var (geometry, p) in g) FillPath(geometry, p);
            // the frame of a picture lies around it, not half on it
            var w = pen.Thickness;
            dc.PushTransform(new MatrixTransform((Box.Width + w) / Box.Width, 0, 0, (Box.Height + w) / Box.Height, -w / 2, -w / 2).Frozen());
            var thin = pen.Clone();
            thin.Thickness = w * 2 / ((Box.Width + w) / Box.Width + (Box.Height + w) / Box.Height);
            foreach (var (geometry, p) in g)
                if (p.Stroke) dc.DrawGeometry(null, thin.Frozen(), geometry);
            dc.Pop();
            if (flipped) dc.Pop();
            Text?.Draw(dc);
            return;
        }
        foreach (var (geometry, p) in g)
        {
            FillPath(geometry, p);
            if (!p.Stroke || pen is null) continue;
            var open = p.Steps.Count > 1 && p.Steps[^1].Kind != 'Z';
            if (Look.Line.Compound is not null && pen.Thickness > 1.5) Paint.DrawCompound(dc, geometry, Look.Line.Compound, pen);
            else if (open && (Look.Line.Head.Kind != ArrowKind.None || Look.Line.Tail.Kind != ArrowKind.None)) Paint.DrawWithHeads(dc, p.Steps, Look.Line, pen);
            else dc.DrawGeometry(null, pen, geometry);
        }
        if (flipped) dc.Pop();
        Text?.Draw(dc);

        void FillPath(Geometry geometry, OutlinePath p)
        {
            if (p.Shade != PathShade.None && Look.Fill is PictureFill picture && IsPlainBox) DrawPicture(dc, picture, box);
            else if (p.Shade != PathShade.None && Paint.Brush(Look.Fill, box, p.Shade, PictureBrush) is { } brush) dc.DrawGeometry(brush, null, geometry);
        }
    }

    // ───────────── pictures ─────────────

    /// <summary>Set when the fill is a picture that can be read; null otherwise.</summary>
    public string? PicturePart { get; init; }
    public PictureEffects Effects { get; init; } = PictureEffects.None;
    public string? MissingText { get; init; }

    private void DrawPicture(DrawingContext dc, PictureFill fill, Rect box)
    {
        if (PicturePart is null)
        {
            Paint.Placeholder(dc, box, MissingText);
            return;
        }
        if (fill.Element.Child("a:tile") is not null)
        {
            if (PictureBrush(fill, box) is { } tiles) dc.DrawRectangle(tiles, null, box);
            return;
        }
        var (view, place) = PicturePaint.Placement(fill.Element, box);
        var whole = PicturePaint.Whole(view, place);
        var image = host.Picture(PicturePart, Effects, whole.Width, whole.Height, out var failed);
        if (failed) Paint.Placeholder(dc, box, host.Factory.Labels.PictureFailed);
        if (image is null) return;
        var cropped = whole != place;
        if (cropped) dc.PushClip(new RectangleGeometry(place).Frozen());
        dc.DrawImage(image, whole);
        if (cropped) dc.Pop();
    }

    private Brush? PictureBrush(PictureFill fill, Rect box) => PicturePart is { } part
        ? PicturePaint.Brush(fill.Element, box, (w, h) => host.Picture(part, Effects, w, h, out _), () => host.PointsOf(part, Effects)) : null;
}

/// <summary>A whole drawing as the page or sheet places it.</summary>
internal sealed class DrawingPiece : ILoadingPiece, IGrowingPiece, ITextHolder
{
    private readonly Node _root;
    private readonly PieceHost _host;

    public DrawingPiece(Node root, PieceHost host, Size size)
    {
        (_root, _host, Width, Height) = (root, host, size.Width, size.Height);
        host.Ready = () => Ready?.Invoke();
    }

    public double Width { get; }
    public double Height { get; }
    public double Baseline => Height;
    public double? FitHeight { get; init; }
    public double? FitWidth { get; init; }
    public bool IsLoading => _host.IsLoading;
    public double Angle => _root.Rotation;

    public IReadOnlyList<TextPlace> Texts
    {
        get
        {
            var list = new List<TextPlace>();
            _root.AddTexts(list, Matrix.Identity);
            return list;
        }
    }

    public event Action? Ready;

    public void Draw(DrawingContext dc) => _root.Draw(dc);
}
