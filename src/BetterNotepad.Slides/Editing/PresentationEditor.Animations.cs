using System.Collections.Immutable;
using System.Globalization;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Timing;

namespace BetterNotepad.Slides.Editing;

// Transitions and animations.
public sealed partial class PresentationEditor
{
    /// <summary>For the selected slides, or all; null takes it away.</summary>
    public void SetTransition(Transition? transition, bool all = false)
    {
        var d = Presentation;
        var from = Selection.Page;
        foreach (var s in all ? d.Slides : [.. SelectedSlides])
        {
            if (s.Problem is not null) continue;
            var own = transition;
            // the sound belongs to the slide it was read from
            if (own?.SoundRelId is { } sound && !string.Equals(s.Part, from, StringComparison.OrdinalIgnoreCase))
                own = own with { SoundRelId = Package.RelById(from, sound) is { External: false } r ? Package.AddRel(s.Part, "audio", r.Target) : null };
            d = d.With(s.Change((e, root) =>
            {
                if (Transition.Holder(root) is { } old) e.Remove(old);
                if (own is not null) e.Add(root, own.ToXml(), Orders.Page, "p:transition");
            }));
        }
        Apply(SlideEditKind.Transition, d, Selection);
    }

    // ───────────── animations ─────────────

    private SlidePage Animated()
    {
        var page = FrontPage;
        return page.Timing.IsReadable ? page : throw new SlideEditException(SlideEditProblem.AnimationsNotReadable);
    }

    private void SetEffects(SlidePage page, IReadOnlyList<AnimationEffect> effects, IReadOnlyList<(int Shape, string Xml)>? builds = null)
    {
        var next = page.Change((e, root) => e.Set(root, "p:timing", TimingWriter.Write(page.Content.Frame, page.Timing, effects, builds ?? []), Orders.Page));
        Apply(SlideEditKind.Animation, next, Selection);
    }

    /// <summary>
    /// Adds an effect to the selected shapes, or to the selected paragraphs; the indexes of the new effects. Of several shapes the first starts
    /// as wished and the others with it; paragraphs of the first level start one after the other, deeper ones with theirs.
    /// </summary>
    public IReadOnlyList<int> AddEffect(EffectInfo effect, int? subtype = null, EffectStart start = EffectStart.OnClick, bool byParagraph = false)
    {
        var page = Animated();
        if (EffectGallery.Of(effect.Class, effect.Preset, subtype ?? (effect.Subtypes.IsEmpty ? null : effect.Subtypes[0])) is not { } template) return [];
        var effects = page.Timing.Effects.ToList();
        var first = effects.Count;
        var builds = new List<(int Shape, string Xml)>();
        var taken = page.Timing.Triggered.SelectMany(static t => t.Effects).Concat(effects).Select(static e => (e.Target.Shape, e.Group)).ToHashSet();
        var look = Resolver(page);
        // members of a group move with it
        foreach (var shape in Selection.Shapes.Select(id => page.Shapes.FirstOrDefault(s => s.Descendants().Any(x => x.Id == id))).OfType<Shape>().Distinct().ToList())
        {
            var text = (shape as AutoShape)?.Text;
            var (from, to) = Selection.Text is { IsEmpty: false } range && range.Text.Shape == shape.Id && !range.Text.InCell ? (range.Start.Paragraph, range.End.Paragraph) : byParagraph && text is { IsEmpty: false } ? (0, text.Paragraphs.Length - 1) : (0, -1);
            var pieces = text is null || !template.Listed ? [] : Enumerable.Range(from, to - from + 1).Where(i => text.Paragraphs[i].Length > 0).ToList();
            var group = 0;
            while (taken.Contains((shape.Id, group))) group++;
            taken.Add((shape.Id, group));
            var id = shape.Id.ToString(CultureInfo.InvariantCulture);
            var now = effects.Count == first ? start : EffectStart.WithPrevious;
            var visible = shape is AutoShape && (text is null or { IsEmpty: true } || look.LookOf(shape) is var l && (l.Fill is not NoFill || l.Line is not null));
            if (pieces.Count == 0)
            {
                var listed = template.Listed && shape is (AutoShape or ChartShape or DiagramShape);
                effects.Add(TimingWriter.New(template, new EffectTarget(shape.Id), now, listed ? group : null));
                if (listed && shape is AutoShape) builds.Add((shape.Id, $"<p:bldP spid=\"{id}\" grpId=\"{group}\"{(visible && !template.ForText ? " animBg=\"1\"" : "")}/>"));
                else if (listed) builds.Add((shape.Id, $"<p:bldGraphic spid=\"{id}\" grpId=\"{group}\"><p:bldAsOne/></p:bldGraphic>"));
                continue;
            }
            // the shape itself comes before its text
            var ground = visible && byParagraph && !(Selection.Text is { IsEmpty: false }) && !template.ForText;
            if (ground)
            {
                effects.Add(TimingWriter.New(template, new EffectTarget(shape.Id) { ShapeOnly = true }, now, group));
                now = start;
            }
            var top = pieces.Min(i => text!.Paragraphs[i].Level);
            foreach (var i in pieces)
                effects.Add(TimingWriter.New(template, new EffectTarget(shape.Id, i, i), i == pieces[0] ? now : text!.Paragraphs[i].Level == top ? start : EffectStart.WithPrevious, group));
            builds.Add((shape.Id, $"<p:bldP spid=\"{id}\" grpId=\"{group}\" build=\"p\"{(ground ? " animBg=\"1\"" : "")}/>"));
        }
        if (effects.Count == first) throw new SlideEditException(SlideEditProblem.NothingSelected);
        SetEffects(page, effects, builds);
        return [.. Enumerable.Range(first, effects.Count - first)];
    }

    public void ChangeEffect(int index, EffectChange change)
    {
        var page = Animated();
        var effects = page.Timing.Effects;
        if (index < 0 || index >= effects.Length) return;
        var next = TimingWriter.Change(effects[index], change);
        if (next.Xml != effects[index].Xml) SetEffects(page, effects.SetItem(index, next));
    }

    /// <summary>Another effect on the same thing; when it starts stays.</summary>
    public void ReplaceEffect(int index, EffectInfo effect, int? subtype = null)
    {
        var page = Animated();
        var effects = page.Timing.Effects;
        if (index < 0 || index >= effects.Length || EffectGallery.Of(effect.Class, effect.Preset, subtype ?? (effect.Subtypes.IsEmpty ? null : effect.Subtypes[0])) is not { } template) return;
        var old = effects[index];
        SetEffects(page, effects.SetItem(index, TimingWriter.New(template, old.Target, old.Start, old.Xml.Contains(" grpId=\"", StringComparison.Ordinal) ? old.Group : null, old.Delay)));
    }

    /// <summary>Puts an effect at another place of the list; <paramref name="to"/> is its index afterwards.</summary>
    public void MoveEffect(int index, int to)
    {
        var page = Animated();
        var effects = page.Timing.Effects;
        if (index < 0 || index >= effects.Length) return;
        to = Math.Clamp(to, 0, effects.Length - 1);
        if (to != index) SetEffects(page, effects.RemoveAt(index).Insert(to, effects[index]));
    }

    public void RemoveEffects(IReadOnlyList<int> indexes)
    {
        var page = Animated();
        var gone = indexes.ToHashSet();
        var left = page.Timing.Effects.Where((_, i) => !gone.Contains(i)).ToList();
        if (left.Count < page.Timing.Effects.Length) SetEffects(page, left);
    }
}
