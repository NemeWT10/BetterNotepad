using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.Show.Engine;

namespace BetterNotepad.Slides.Wpf.Show.Stage;

/// <summary>
/// A slide as visuals, in points: what stands still lies together in as few drawings as possible, everything that moves has one of its
/// own between them. Follows a <see cref="SlideRun"/>; a frame only changes places, opacities and clips, nothing is drawn again.
/// </summary>
internal sealed class SlideStage
{
    private readonly List<ActorVisual> _actors = [];
    private readonly Dictionary<int, ActorVisual> _byShape = [];

    public SlideStage(PreparedSlide slide, SlideRun run, IReadOnlySet<int>? apart = null)
    {
        (Slide, Run) = (slide, run);
        Root.Children.Add(Backdrop);
        Root.Children.Add(Content);
        // what hangs over the edge is not seen
        Root.Clip = new RectangleGeometry(new Rect(slide.Size)).Frozen();
        using (var dc = Backdrop.RenderOpen())
        {
            // a slide without a background is a white sheet
            dc.DrawRectangle(Brushes.White, null, new Rect(slide.Size));
            slide.Scene.Backdrop.Draw(dc);
        }
        var moving = run.Actors.GroupBy(static a => a.Target.Shape).ToDictionary(static g => g.Key, static g => (IReadOnlyList<Actor>)[.. g]);
        var still = new List<IShapePiece>();
        foreach (var piece in slide.Scene.Shapes)
        {
            var id = piece.Shape.Id;
            if (!moving.TryGetValue(id, out var actors))
            {
                if (apart?.Contains(id) != true)
                {
                    still.Add(piece);
                    continue;
                }
                actors = [Still(id)];
            }
            Flush();
            var v = new ActorVisual(slide, piece, actors);
            _actors.Add(v);
            _byShape.TryAdd(id, v);
            Content.Children.Add(v);
        }
        Flush();
        slide.Cool();

        void Flush()
        {
            if (still.Count == 0) return;
            var v = new DrawingVisual();
            using (var dc = v.RenderOpen())
                foreach (var p in still)
                {
                    dc.PushTransform(new MatrixTransform(p.ToPage).Frozen());
                    p.Draw(dc);
                    dc.Pop();
                }
            still.Clear();
            Content.Children.Add(v);
        }

        static Actor Still(int shape)
        {
            var a = new Actor(new Timing.EffectTarget(shape));
            a.State.Reset(true, default);
            return a;
        }
    }

    /// <summary>With visuals of their own for films and sounds, so that something can be painted over them.</summary>
    public static SlideStage WithMedia(PreparedSlide slide, SlideRun run) => new(slide, run, slide.Slide.AllShapes().Where(static s => s is PictureShape { Media: not null }).Select(static s => s.Id).ToHashSet());

    public PreparedSlide Slide { get; }

    public SlideRun Run { get; }

    /// <summary>Films and sounds whose picture is only wanted while they play ("hide while not playing").</summary>
    /// <param name="plays">Is the one with this shape playing now?</param>
    public void ConcealSilent(Func<int, bool> plays)
    {
        foreach (var m in Slide.Slide.Timing.Media)
            if (!m.ShownWhenStopped) Actor(m.Shape)?.Conceal(!plays(m.Shape));
    }

    /// <summary>Everything, clipped to the slide.</summary>
    public ContainerVisual Root { get; } = new();

    public DrawingVisual Backdrop { get; } = new();

    public ContainerVisual Content { get; } = new();

    public ActorVisual? Actor(int shape) => _byShape.GetValueOrDefault(shape);

    /// <summary>Shows the slide as it is at a time.</summary>
    public void Show(double now)
    {
        Run.Compute(now);
        foreach (var a in _actors) a.Update();
    }

    /// <summary>The topmost shape under a point of the slide that can be seen and counts for the question.</summary>
    /// <param name="wanted">Asked with the shape and the point in the shape's own measures.</param>
    public IShapePiece? Find(Point at, Func<IShapePiece, Point, bool> wanted)
    {
        for (var i = Slide.Scene.Shapes.Count - 1; i >= 0; i--)
        {
            var piece = Slide.Scene.Shapes[i];
            var to = Matrix.Identity;
            if (_byShape.TryGetValue(piece.Shape.Id, out var v))
            {
                if (!v.IsVisible) continue;
                to = v.Now;
            }
            if (Within(piece, to) is { } found) return found;
        }
        return null;

        IShapePiece? Within(IShapePiece piece, Matrix moved)
        {
            for (var i = piece.Children.Count - 1; i >= 0; i--)
                if (Within(piece.Children[i], moved) is { } inner) return inner;
            var m = piece.ToPage * moved;
            if (!m.HasInverse) return null;
            m.Invert();
            var p = m.Transform(at);
            return piece.Outline.FillContains(p) || (piece.IsSolid && new Rect(0, 0, piece.Width, piece.Height).Contains(p)) ? wanted(piece, p) ? piece : null : null;
        }
    }
}
