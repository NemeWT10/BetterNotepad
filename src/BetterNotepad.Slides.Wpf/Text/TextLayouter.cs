using System.Runtime.CompilerServices;
using System.Windows;
using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Wpf.Typesetting;

/// <summary>
/// Lays out the text of shapes, cells and notes like PowerPoint. Glyphs and lines are kept per paragraph as long as the paragraph
/// itself lives, so that typing lays out one paragraph and only moves the others. One per open presentation; safe on any thread.
/// </summary>
public sealed class TextLayouter : ITextLayouter
{
    /// <summary>What was made of a paragraph lately: a text is measured at one or two scales and widths at a time.</summary>
    private sealed class Kept
    {
        public (ShapeKey Key, ShapedParagraph Shaped)[] Shapes = [];
        public (ShapedParagraph Shaped, double Width, bool Wraps, Line[] Lines)[] Lines = [];
    }

    private const int Remembered = 3;

    private readonly MathFactory _math = new(MathSettings.Presentation) { ShowPlaceholders = false }, _mathWhileEditing = new(MathSettings.Presentation);
    private ConditionalWeakTable<TextParagraph, Kept> _kept = [];

    /// <summary>Forgets everything (the tab was hidden or closed).</summary>
    public void Release() => _kept = [];

    public ITextFlow Layout(TextRequest request) => Make(request);

    internal TextFlow Make(TextRequest request)
    {
        var (scale, reduction) = request.Fit ?? (request.Look.Autofit == AutofitKind.Shrink ? (request.Look.FontScale, request.Look.SpacingReduction) : (1, 0));
        var frame = new TextFrame(request.Look, request.Room, request.ShapeRotation);
        var body = request.Body;
        var shaper = new Shaper(request, request.ShowsEmptyMath ? _mathWhileEditing : _math);
        var numbers = body.Paragraphs.Any(p => request.Styles.Of(p).Bullet is NumberBullet) ? Numbering.NumbersOf(body, request.Styles) : default;
        var paragraphs = new FlowParagraph[body.Paragraphs.Length];
        for (var i = 0; i < paragraphs.Length; i++)
        {
            var p = body.Paragraphs[i];
            var key = new ShapeKey(request.Styles, scale, reduction, numbers.IsDefault ? null : numbers[i], p.Objects.IsEmpty ? null : shaper.FieldsOf(p, request.Styles), frame.IsStacked, request.ShowsEmptyMath && !p.Objects.IsEmpty);
            paragraphs[i] = Of(p, key, shaper, frame.ColumnWidth, frame.Wraps);
        }
        return new TextFlow(request, frame, paragraphs);
    }

    private FlowParagraph Of(TextParagraph p, ShapeKey key, Shaper shaper, double width, bool wraps)
    {
        var kept = _kept.GetValue(p, static _ => new Kept());
        ShapedParagraph? shaped = null;
        foreach (var (k, s) in Volatile.Read(ref kept.Shapes))
            if (k == key) shaped = s;
        if (shaped is null)
        {
            // two threads may do the same work: harmless
            shaped = shaper.Shape(p, key);
            Volatile.Write(ref kept.Shapes, [(key, shaped), .. kept.Shapes.Take(Remembered - 1)]);
        }
        foreach (var l in Volatile.Read(ref kept.Lines))
            if (ReferenceEquals(l.Shaped, shaped) && l.Width.Equals(width) && l.Wraps == wraps) return new FlowParagraph(shaped, l.Lines);
        var lines = LineBuilder.Break(shaped, width, wraps);
        Volatile.Write(ref kept.Lines, [(shaped, width, wraps, lines), .. kept.Lines.Take(Remembered - 1)]);
        return new FlowParagraph(shaped, lines);
    }

    // ───────────── fitting ─────────────

    /// <summary>The scales PowerPoint tries one after the other. Titles know only one.</summary>
    private static readonly (double FontScale, double SpacingReduction)[] Steps =
        [(1, 0), (1, 0.1), (0.925, 0), (0.925, 0.1), (0.925, 0.2), (0.85, 0.1), (0.85, 0.2), (0.775, 0.2), (0.7, 0.2), (0.625, 0.2), (0.55, 0.2), (0.475, 0.2), (0.4, 0.2), (0.325, 0.2), (0.25, 0.2)], TitleSteps = [(1, 0), (0.9, 0)];

    public (double FontScale, double SpacingReduction) FindFit(TextRequest request)
    {
        var steps = request.IsTitle ? TitleSteps : Steps;
        foreach (var step in steps)
            if (!Make(request with { Fit = step }).Overflows) return step;
        return steps[^1];
    }
}
