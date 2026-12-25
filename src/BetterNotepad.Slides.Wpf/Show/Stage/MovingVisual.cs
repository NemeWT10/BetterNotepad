using System.Windows;
using System.Windows.Media;
using BetterNotepad.Slides.Wpf.Show.Engine;

namespace BetterNotepad.Slides.Wpf.Show.Stage;

/// <summary>Something that is put where a state says: moved, turned, grown, faded, seen in part. Content is in the measures of the slide.</summary>
internal class MovingVisual : ContainerVisual
{
    private readonly MatrixTransform _move = new();
    private readonly Shutter _shutter = new();
    private Matrix _shown = Matrix.Identity;
    private double _opacity = 1;

    /// <param name="extent">What filters run over: everything that is painted.</param>
    /// <param name="own">The angle the shape is turned by itself.</param>
    public void Put(ActorState s, Size slide, Rect extent, double own)
    {
        SetOpacity(s.Visible ? s.Opacity : 0);
        if (!s.Visible) return;
        var m = s.IsMoved ? s.Move(slide, own) : Matrix.Identity;
        if (m != _shown)
        {
            _shown = m;
            _move.Matrix = m;
            Transform = m.IsIdentity ? null : _move;
        }
        if (s.Filters.Count == 0) _shutter.Open(this);
        else
        {
            var (name, enters, share) = s.Filters[^1];
            _shutter.Apply(this, name, extent, share, enters, SoftEdge.OfShapes);
        }
    }

    public void Rest()
    {
        SetOpacity(1);
        _shutter.Open(this);
        if (_shown.IsIdentity) return;
        _shown = Matrix.Identity;
        Transform = null;
    }

    protected void Hide() => SetOpacity(0);

    /// <summary>Where the content is now.</summary>
    public Matrix Moved => _shown;

    private void SetOpacity(double v)
    {
        if (v == _opacity) return;
        _opacity = v;
        Opacity = v;
    }
}

/// <summary>
/// A shape, its body or some of its paragraphs, painted in the look a state asks for. Drawings of other looks are made when they are
/// needed and kept while the slide is shown. The writing has a visual of its own, so that letters can grow in a box that does not.
/// </summary>
internal sealed class LookVisual : MovingVisual
{
    private readonly Action<DrawingContext>? _body, _text;
    private readonly bool _isLine;
    private readonly ContainerVisual _own;
    private readonly Dictionary<LookChange, ContainerVisual> _others = [];
    private readonly List<(ContainerVisual Visual, double Opacity)> _wanted = [];
    private readonly MatrixTransform _letters = new();
    private DrawingGroup? _bodyDrawing, _textDrawing;

    /// <param name="body">Fill, line, pictures; null = there is only text.</param>
    /// <param name="outline">Its area on the slide, for a fill it did not have.</param>
    public LookVisual(Action<DrawingContext>? body, Action<DrawingContext>? text, bool isLine = false, Func<Geometry>? outline = null)
    {
        (_body, _text, _isLine, Outline) = (body, text, isLine, outline);
        _own = Layers(body, text);
        Children.Add(_own);
        Extent = _own.DescendantBounds;
    }

    private static ContainerVisual Layers(Action<DrawingContext>? body, Action<DrawingContext>? text)
    {
        var all = new ContainerVisual();
        foreach (var draw in new[] { body, text })
        {
            if (draw is null) continue;
            var v = new DrawingVisual();
            using (var dc = v.RenderOpen()) draw(dc);
            all.Children.Add(v);
        }
        return all;
    }

    private static DrawingVisual Letters(ContainerVisual layers) => (DrawingVisual)layers.Children[layers.Children.Count - 1];

    /// <summary>Makes the letters larger or smaller around the place their lines are fixed to: the middle, or the left edge and the top.</summary>
    public void Size(double by)
    {
        if (_text is null || by == _size) return;
        _size = by;
        var text = Letters(_own).ContentBounds;
        var m = Matrix.Identity;
        if (!text.IsEmpty)
        {
            double x = text.X + text.Width / 2, y = text.Y + text.Height / 2;
            if (_body is not null && Extent.Width > 0)
            {
                if (Math.Abs(x - Extent.X - Extent.Width / 2) > Extent.Width * 0.03) x = text.X;
                if (Math.Abs(y - Extent.Y - Extent.Height / 2) > Extent.Height * 0.05) y = text.Y;
            }
            else x = text.X;
            m.ScaleAt(by, by, x, y);
        }
        _letters.Matrix = m;
        Letters(_own).Transform = _letters;
        foreach (var o in _others.Values) Letters(o).Transform = _letters;
    }
    private double _size = 1;

    private Func<Geometry>? Outline { get; }

    /// <summary>Everything that is painted.</summary>
    public Rect Extent { get; }

    /// <summary>The writing alone, for taking it apart.</summary>
    public DrawingGroup? TextDrawing => _text is null ? null : _textDrawing ??= Record(_text);

    private DrawingGroup? BodyDrawing => _body is null ? null : _bodyDrawing ??= Record(_body);

    private static DrawingGroup Record(Action<DrawingContext> draw)
    {
        var g = new DrawingGroup();
        using (var dc = g.Open()) draw(dc);
        g.Freeze();
        return g;
    }

    /// <param name="around">Looks of the shape around it, which apply to all of its parts.</param>
    public void Look(IReadOnlyList<(LookChange Change, double Share)> around, IReadOnlyList<(LookChange Change, double Share)> own)
    {
        _wanted.Clear();
        _wanted.Add((_own, 1));
        LookChange? all = null;
        for (var i = 0; i < around.Count + own.Count; i++)
        {
            var (change, share) = i < around.Count ? around[i] : own[i - around.Count];
            all = all is null ? change : all.And(change);
            // what lies under a finished look is not seen
            if (share >= 1) _wanted.Clear();
            _wanted.Add((In(all), share));
        }
        var same = Children.Count == _wanted.Count;
        for (var i = 0; same && i < _wanted.Count; i++) same = ReferenceEquals(Children[i], _wanted[i].Visual);
        if (!same)
        {
            Children.Clear();
            foreach (var (v, _) in _wanted) Children.Add(v);
        }
        foreach (var (v, opacity) in _wanted)
            if (v.Opacity != opacity) v.Opacity = opacity;
    }

    private ContainerVisual In(LookChange look)
    {
        if (_others.TryGetValue(look, out var known)) return known;
        var v = Layers(_body is null ? null : dc =>
        {
            if (look.FillOn && look.Fill is { To: { } fill } && Outline is { } outline) dc.DrawGeometry(new SolidColorBrush(Color.FromRgb(fill.R, fill.G, fill.B)), null, outline());
            if (BodyDrawing is { } body) dc.DrawDrawing(Repaint.Of(body, look, false, _isLine));
            if (look.LineOn && look.Line is { To: { } line } && Outline is { } edge) dc.DrawGeometry(null, new Pen(new SolidColorBrush(Color.FromRgb(line.R, line.G, line.B)), 1), edge());
        }, TextDrawing is { } text ? dc => dc.DrawDrawing(Repaint.Of(text, look, true)) : null);
        if (_size != 1 && _text is not null) Letters(v).Transform = _letters;
        return _others[look] = v;
    }
}
