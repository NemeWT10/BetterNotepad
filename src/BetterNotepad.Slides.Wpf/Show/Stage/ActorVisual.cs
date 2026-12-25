using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.Show.Engine;

namespace BetterNotepad.Slides.Wpf.Show.Stage;

/// <summary>A shape of the slide that moves, with its body and paragraphs when they move for themselves, and with its letters while they come one by one.</summary>
internal sealed class ActorVisual : MovingVisual
{
    private static readonly IReadOnlyList<(LookChange, double)> Nothing = [];

    /// <summary>A part with a state of its own.</summary>
    private sealed record Part(Actor Actor, LookVisual Visual)
    {
        /// <summary>Its letters or words as visuals of their own; only while they move.</summary>
        public Letters? Apart { get; set; }
    }

    private sealed record Letters(ContainerVisual Holder, LookVisual[] Visuals);

    private readonly PreparedSlide _slide;
    private readonly IShapePiece _piece;
    private readonly Actor _whole;
    private readonly List<Part> _parts = [];
    private readonly bool _isSplit;
    private readonly double _angle;
    private readonly Rect _extent;

    public ActorVisual(PreparedSlide slide, IShapePiece piece, IReadOnlyList<Actor> actors)
    {
        (_slide, _piece, _whole) = (slide, piece, actors[0]);
        _isSplit = actors.Count > 1;
        _angle = Math.Atan2(piece.ToPage.M12, piece.ToPage.M11) * 180 / Math.PI;
        var isLine = piece.Shape is ConnectorShape;
        if (!_isSplit)
        {
            // the text of groups and tables is drawn with them
            var apart = piece.Text is not null && piece.Children.Count == 0;
            Add(_whole, new LookVisual(apart ? Body : dc =>
            {
                dc.PushTransform(new MatrixTransform(piece.ToPage).Frozen());
                piece.Draw(dc);
                dc.Pop();
            }, apart ? dc => PreparedSlide.DrawText(dc, piece, 0, int.MaxValue) : null, isLine, Outline));
        }
        else
            foreach (var a in actors.Skip(1))
                Add(a, a.Target.IsText ? new LookVisual(null, dc => PreparedSlide.DrawText(dc, piece, a.Target.FirstParagraph, a.Target.LastParagraph)) : new LookVisual(Body, null, isLine, Outline));
        _extent = _parts.Aggregate(Rect.Empty, static (all, p) => Rect.Union(all, p.Visual.Extent));

        void Add(Actor a, LookVisual v)
        {
            _parts.Add(new Part(a, v));
            Children.Add(v);
        }

        void Body(DrawingContext dc) => PreparedSlide.DrawBody(dc, piece);

        Geometry Outline()
        {
            var g = piece.Outline.Clone();
            g.Transform = new MatrixTransform((piece.Outline.Transform?.Value ?? Matrix.Identity) * piece.ToPage);
            return g.Frozen();
        }
    }

    public int Shape => _piece.Shape.Id;

    public IShapePiece Piece => _piece;

    public bool IsVisible => !_concealed && (ByLetters ? _whole.Parts.Any(static p => p.Visible) : _whole.State.Visible && _whole.State.Opacity > 0.01 && _parts.Exists(static p => p.Actor.State.Visible));

    /// <summary>The shape comes or goes letter by letter now: its state as a whole says nothing.</summary>
    private bool ByLetters => !_isSplit && _whole.Parts.Count > 0;

    /// <summary>Lies over the shape and moves with it, in the measures of the slide: a film.</summary>
    public DrawingVisual Front
    {
        get
        {
            if (_front is null) Children.Add(_front = new DrawingVisual());
            return _front;
        }
    }
    private DrawingVisual? _front;

    /// <summary>From the slide as laid out to where the shape is now.</summary>
    public Matrix Now => Moved;

    /// <summary>It is not to be seen whatever the animations say: the picture of a sound that is hidden while it is silent.</summary>
    public void Conceal(bool on)
    {
        if (_concealed == on) return;
        _concealed = on;
        Update();
    }
    private bool _concealed;

    /// <summary>Shows what the engine has computed.</summary>
    public void Update()
    {
        if (_concealed)
        {
            Hide();
            return;
        }
        if (ByLetters) Rest();
        else
        {
            Put(_whole.State, _slide.Size, _extent, _angle);
            if (!_whole.State.Visible) return;
        }
        foreach (var p in _parts)
        {
            var a = p.Actor;
            var looks = _isSplit ? _whole.State.Looks : Nothing;
            if (a.Parts.Count > 0)
            {
                var letters = p.Apart ??= TakeApart(p);
                p.Visual.Opacity = 0;
                letters.Holder.Opacity = 1;
                for (var i = 0; i < letters.Visuals.Length && i < a.Parts.Count; i++)
                {
                    letters.Visuals[i].Put(a.Parts[i], _slide.Size, letters.Visuals[i].Extent, _angle);
                    letters.Visuals[i].Look(looks, a.Parts[i].Looks);
                    letters.Visuals[i].Size(a.Parts[i].TextSize);
                }
                continue;
            }
            if (p.Apart is { } over)
            {
                Children.Remove(over.Holder);
                p.Apart = null;
                p.Visual.Rest();
                p.Visual.Opacity = 1;
            }
            if (_isSplit) p.Visual.Put(a.State, _slide.Size, p.Visual.Extent, _angle);
            p.Visual.Look(looks, a.State.Looks);
            p.Visual.Size(a.State.TextSize);
        }
    }

    private Letters TakeApart(Part p)
    {
        var holder = new ContainerVisual();
        // it only stands behind its letters: a body that takes part moves for itself, before them
        if (!p.Actor.Target.IsText) holder.Children.Add(new LookVisual(dc => PreparedSlide.DrawBody(dc, _piece), null, _piece.Shape is ConnectorShape));
        LookVisual[] letters = [];
        if (p.Visual.TextDrawing is { } text)
        {
            letters = [.. TextSplitter.Split(text, _slide.PartsOf(p.Actor.Target, p.Actor.PartKind)).Select(static d => new LookVisual(null, dc => dc.DrawDrawing(d)))];
            foreach (var l in letters) holder.Children.Add(l);
        }
        Children.Insert(Children.IndexOf(p.Visual) + 1, holder);
        return new Letters(holder, letters);
    }
}
