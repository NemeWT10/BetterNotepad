using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Timing;
using BetterNotepad.Slides.Wpf.Show.Engine;

namespace BetterNotepad.Slides.Wpf.Show.Stage;

/// <summary>
/// A slide ready to be shown: laid out, its pictures decoded. Made on any thread ahead of time, so that going on costs nothing. It also
/// answers what the engine asks about shapes and their text.
/// </summary>
internal sealed class PreparedSlide : IEffectStage
{
    private readonly Dictionary<EffectTarget, Rect> _boxes = [];
    private readonly Dictionary<(EffectTarget, IterationKind), IReadOnlyList<Rect>> _parts = [];
    private readonly Dictionary<int, IShapePiece> _shapes = [];
    private readonly Dictionary<int, bool> _bodies = [];
    private readonly Theme _theme;

    /// <summary>Holds the decoded pictures until the visuals do.</summary>
    private object? _warm;

    private PreparedSlide(Slide slide, ISlideScene scene, Theme theme)
    {
        (Slide, Scene, _theme) = (slide, scene, theme);
        foreach (var s in scene.Shapes) _shapes.TryAdd(s.Shape.Id, s);
    }

    /// <param name="sharpness">Device pixels per point on the largest screen.</param>
    /// <param name="warm">Draw it once, so that everything slow is over (for work ahead on another thread).</param>
    public static PreparedSlide Make(ISlideRenderer renderer, Presentation presentation, Slide slide, double sharpness, bool warm)
    {
        var scene = renderer.Create(presentation, slide, new SceneOptions(SceneUse.Show) { PixelsPerPoint = sharpness, DecodeInPlace = true });
        var made = new PreparedSlide(slide, scene, PageResolver.Of(presentation, slide).Theme);
        if (!warm) return made;
        var all = new DrawingGroup();
        using (var dc = all.Open()) scene.Draw(dc);
        made._warm = all;
        return made;
    }

    public Slide Slide { get; }

    public ISlideScene Scene { get; }

    public Size Size => new(Scene.Width, Scene.Height);

    /// <summary>The visuals are there and hold what they need.</summary>
    public void Cool() => _warm = null;

    public IShapePiece? Piece(int shape) => _shapes.GetValueOrDefault(shape);

    public bool Has(int shape) => _shapes.ContainsKey(shape);

    public int ParagraphsOf(int shape) => Piece(shape)?.Shape is AutoShape { Text: { } text } ? text.Paragraphs.Length : 0;

    public bool HasBody(int shape)
    {
        if (_bodies.TryGetValue(shape, out var known)) return known;
        var body = new DrawingGroup();
        if (Piece(shape) is { } piece)
            using (var dc = body.Open()) DrawBody(dc, piece);
        return _bodies[shape] = !body.Bounds.IsEmpty;
    }

    public Rgba? ColorOf(XElem color) => _theme.DrawingColor(color);

    public Rect BoxOf(EffectTarget target)
    {
        if (_boxes.TryGetValue(target, out var known)) return known;
        var box = new Rect(0, 0, 1, 1);
        if (Piece(target.Shape) is { } p)
        {
            box = Rect.Empty;
            if (target.IsText && p.Text is { } text)
            {
                box = text.BoxOf(target.FirstParagraph, target.LastParagraph);
                if (!box.IsEmpty) box = Rect.Transform(box, p.TextToShape * p.ToPage);
            }
            // without shadow and glow: what a shape turns around is its own middle
            if (box.IsEmpty) box = Rect.Transform(new Rect(0, 0, p.Width, p.Height), p.ToPage);
        }
        return _boxes[target] = box;
    }

    public IReadOnlyList<Rect> PartsOf(EffectTarget target, IterationKind kind)
    {
        if (_parts.TryGetValue((target, kind), out var known)) return known;
        var list = new List<Rect>();
        if (Piece(target.Shape) is { Text: { } flow } p && p.Shape is AutoShape { Text: { } text })
        {
            var to = p.TextToShape * p.ToPage;
            var (first, last) = target.IsText ? (target.FirstParagraph, Math.Min(target.LastParagraph, text.Paragraphs.Length - 1)) : (0, text.Paragraphs.Length - 1);
            for (var i = first; i <= last; i++)
            {
                var s = text.Paragraphs[i].Text;
                for (var at = 0; at < s.Length;)
                {
                    if (char.IsWhiteSpace(s[at]))
                    {
                        at++;
                        continue;
                    }
                    var end = at + (kind == IterationKind.Letter ? System.Globalization.StringInfo.GetNextTextElementLength(s, at) : 1);
                    if (kind == IterationKind.Word)
                        while (end < s.Length && !char.IsWhiteSpace(s[end])) end++;
                    var box = Rect.Empty;
                    foreach (var b in flow.BoxesOf(new TextPoint(i, at), new TextPoint(i, end))) box.Union(b);
                    if (!box.IsEmpty) list.Add(Rect.Transform(box, to));
                    at = end;
                }
            }
        }
        return _parts[(target, kind)] = list;
    }

    /// <summary>Paints some or all paragraphs of a shape in the measures of the slide.</summary>
    public static void DrawText(DrawingContext dc, IShapePiece piece, int first, int last)
    {
        if (piece.Text is not { } text) return;
        dc.PushTransform(new MatrixTransform(piece.TextToShape * piece.ToPage).Frozen());
        if (first <= 0 && last == int.MaxValue) text.Draw(dc);
        else text.Draw(dc, first, last);
        dc.Pop();
    }

    public static void DrawBody(DrawingContext dc, IShapePiece piece)
    {
        dc.PushTransform(new MatrixTransform(piece.ToPage).Frozen());
        piece.DrawWithoutText(dc);
        dc.Pop();
    }
}
