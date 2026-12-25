using System.Collections.Immutable;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Timing;

namespace BetterNotepad.Slides.Wpf.View;

// Commands that change transitions and animations. What is new plays once on the canvas, as long as that is wanted.
public sealed partial class SlidesView
{
    private Dictionary<(TransitionKind, string?, string?, bool, string?, int, bool), (string Name, string? Option)>? _transitionNames;
    private IReadOnlyList<AnimationEffect>? _effectPainter;

    private void ConnectEffects(RibbonCommands c)
    {
        Set<string>("slides.transition", v =>
        {
            Editor.SetTransition(v == "none" ? null : TransitionOf(v, null) with { Duration = SlidesEffects.DefaultSeconds(v) * 1000, OnClick = FrontSlide?.Transition?.OnClick ?? true, After = FrontSlide?.Transition?.After });
            TryOut(true);
        }, () => FrontSlide?.Transition is { } t ? NameOf(t)?.Name : "none", () => OnSlides);
        Set<string>("slides.transition.effect", v =>
        {
            if (FrontSlide?.Transition is not { } now || NameOf(now) is not { } known) return;
            Editor.SetTransition(TransitionOf(known.Name, v) with { Duration = now.Duration, OnClick = now.OnClick, After = now.After, SoundRelId = now.SoundRelId, SoundName = now.SoundName, SoundLoops = now.SoundLoops, StopsSound = now.StopsSound });
            TryOut(true);
        }, () => FrontSlide?.Transition is { } t ? NameOf(t)?.Option : null, () => FrontSlide?.Transition is { } t && NameOf(t) is { } n && SlidesEffects.TransitionOptions(n.Name, _ribbonLabels).Count > 0);
        Set<double>("slides.transition.duration", v => ChangeTransition(t => t with { Duration = Math.Clamp(v, 0.01, 59) * 1000 }), () => FrontSlide?.Transition is { } t ? t.Duration / 1000 : null, () => FrontSlide?.Transition is not null);
        Act("slides.transition.all", () => Editor.SetTransition(FrontSlide?.Transition, true), () => OnSlides);
        Mark("slides.advance.click", v => ChangeTransition(t => t with { OnClick = v }), () => FrontSlide?.Transition?.OnClick ?? true, () => OnSlides);
        c.Add<double>("slides.advance.after", v => Edit(() => ChangeTransition(t => t with { After = v > 0 ? v * 1000 : null })), () => new RibbonState(CanEdit && OnSlides, false, (FrontSlide?.Transition?.After ?? 0) / 1000, FrontSlide?.Transition?.After is null ? "—" : null));

        c.Toggle("slides.anim.painter", ToggleEffectPainter, () => _effectPainter is not null, () => CanEdit && (_effectPainter is not null || EffectsHere.Count > 0));
        bool Effect() => EffectsHere.Count > 0;
        bool Readable() => FrontSlide is { Timing.IsReadable: true } && HasShapes && _mode != SlidesViewMode.Master;
        Set<string>("slides.anim", v =>
        {
            Editor.Group(SlideEditKind.Animation, () =>
            {
                if (EffectsHere is { Count: > 0 } old) Editor.RemoveEffects([.. old]);
                if (v != "none") Editor.AddEffect(InfoOf(v), SubtypeOf(v, null));
            });
            if (v != "none") TryOut(false);
        }, () => EffectsHere switch { [] => "none", [var one] => EffectName(FrontSlide!.Timing.Effects[one]), _ => null }, Readable);
        Set<string>("slides.anim.add", v =>
        {
            Editor.AddEffect(InfoOf(v), SubtypeOf(v, null));
            TryOut(false);
        }, can: Readable);
        Set<string>("slides.anim.effect", v =>
        {
            Editor.Group(SlideEditKind.Animation, () =>
            {
                foreach (var i in EffectsHere.ToList())
                {
                    if (EffectName(FrontSlide!.Timing.Effects[i]) is not { } name) continue;
                    if (HasColor(name)) Editor.ChangeEffect(i, new EffectChange { Color = new Office.Drawing.ObjectColor(ThemeHere.Color(v), v) });
                    else if (AmountOf(name, v) is { } amount) Editor.ChangeEffect(i, new EffectChange { Amount = amount });
                    else if (InfoOf(name, v) is { } info) Editor.ReplaceEffect(i, info with { Duration = FrontSlide.Timing.Effects[i].Duration }, SubtypeOf(name, v));
                }
            });
            TryOut(false);
        }, OptionHere, () => Effect() && EffectName(FrontSlide!.Timing.Effects[EffectsHere[0]]) is { } n && HasOptions(n));
        Set<string>("slides.anim.sequence", SetSequence, SequenceHere, () => Effect() && OnlyShape is AutoShape { Text.IsEmpty: false });
        Act("slides.anim.remove", () => Editor.RemoveEffects([.. EffectsHere]), Effect);
        Set<string>("slides.anim.start", v => ChangeEffects(new EffectChange { Start = v switch { "with" => EffectStart.WithPrevious, "after" => EffectStart.AfterPrevious, _ => EffectStart.OnClick } }),
            () => Effect() ? FrontSlide!.Timing.Effects[EffectsHere[0]].Start switch { EffectStart.WithPrevious => "with", EffectStart.AfterPrevious => "after", _ => "click" } : null, Effect);
        Set<double>("slides.anim.duration", v => ChangeEffects(new EffectChange { Duration = Math.Max(0, v) * 1000 }), () => Effect() ? FrontSlide!.Timing.Effects[EffectsHere[0]].Duration / 1000 : null, Effect);
        Set<double>("slides.anim.delay", v => ChangeEffects(new EffectChange { Delay = Math.Max(0, v) * 1000 }), () => Effect() ? FrontSlide!.Timing.Effects[EffectsHere[0]].Delay / 1000 : null, Effect);
        Act("slides.anim.earlier", () => MoveEffect(-1), () => EffectsHere is [> 0]);
        Act("slides.anim.later", () => MoveEffect(1), () => EffectsHere is [var i] && i < FrontSlide!.Timing.Effects.Length - 1);
    }

    /// <summary>The chosen effect, or all of the selected objects.</summary>
    private IReadOnlyList<int> EffectsHere
    {
        get
        {
            if (FrontSlide is not { } slide) return [];
            if (ChosenEffect is >= 0 and var one && SelectedIds.Contains(slide.Timing.Effects[one].Target.Shape)) return [one];
            return [.. slide.Timing.Effects.Select(static (e, i) => (e, i)).Where(x => SelectedIds.Contains(x.e.Target.Shape)).Select(static x => x.i)];
        }
    }

    private void ChangeEffects(EffectChange change) => Editor.Group(SlideEditKind.Animation, () =>
    {
        foreach (var i in EffectsHere.ToList()) Editor.ChangeEffect(i, change);
    });

    private void MoveEffect(int by)
    {
        if (EffectsHere is not [var i]) return;
        Editor.MoveEffect(i, i + by);
        ChooseEffect(i + by);
    }

    private void ChangeTransition(Func<Transition, Transition> change)
    {
        if (FrontSlide is { } s) Editor.SetTransition(change(s.Transition ?? new Transition()));
    }

    /// <summary>Plays the new transition, or the new effects of the selected objects, once.</summary>
    private void TryOut(bool transition)
    {
        if (!_options.AutoPreview) return;
        if (transition) Play(true, false);
        else if (EffectsHere is [.., var last]) Play(false, true, last, 1);
    }

    // ───────────── names of the galleries and what the file says ─────────────

    internal static Transition TransitionOf(string name, string? option) => Transition.Read(Fragment.Parse($"<p:sld><p:transition>{SlidesEffects.TransitionElement(name, option)}</p:transition></p:sld>")) ?? new Transition();

    /// <summary>The name and option of a transition in the gallery; null for others.</summary>
    internal (string Name, string? Option)? NameOf(Transition t)
    {
        if (_transitionNames is null)
        {
            _transitionNames = [];
            foreach (var name in SlidesEffects.Transitions(_ribbonLabels).Select(static c => (string)c.Value).Where(static n => n != "none"))
                foreach (var option in SlidesEffects.TransitionOptions(name, _ribbonLabels).Select(static o => o.Value as string).DefaultIfEmpty(null)) _transitionNames.TryAdd(KeyOf(TransitionOf(name, option)), (name, option));
        }
        return _transitionNames.TryGetValue(KeyOf(t), out var known) ? known : null;

        // what makes it another choice of the gallery; times and sounds do not
        static (TransitionKind, string?, string?, bool, string?, int, bool) KeyOf(Transition t) => (t.Kind, t.Element, t.Direction, t.Vertical, t.Figure, t.Spokes, t.ThroughBlack);
    }

    /// <summary>The effect as PowerPoint has it: its movements and its usual time.</summary>
    internal static EffectInfo InfoOf(string name, string? option = null)
    {
        var p = SlidesEffects.Preset(name, option) ?? throw new ArgumentException("Not an effect of the gallery: " + name);
        return EffectGallery.Find(ClassOf(p.Class), p.Id) ?? new EffectInfo(ClassOf(p.Class), p.Id, name, [p.Subtype], SlidesEffects.DefaultSeconds(name) * 1000);
    }

    private static int? SubtypeOf(string name, string? option) => SlidesEffects.Preset(name, option)?.Subtype;

    /// <summary>"fill color", "line color", "font color": its options are colors of the theme.</summary>
    private static bool HasColor(string name) => name.StartsWith("emph.", StringComparison.Ordinal) && name.EndsWith("Color", StringComparison.Ordinal);

    /// <summary>There is another option that can be made: a choice that would change nothing is not offered.</summary>
    private bool HasOptions(string name)
    {
        var options = SlidesEffects.AnimationOptions(name, ThemeHere, _ribbonLabels).Select(static o => o.Value as string).OfType<string>().ToList();
        if (name.StartsWith("emph.", StringComparison.Ordinal)) return options.Count > 0;
        return SlidesEffects.Preset(name) is { } usual && options.Any(o => SlidesEffects.Preset(name, o) is { } p && (p.Id != usual.Id || p.Subtype != usual.Subtype && EffectGallery.Find(ClassOf(p.Class), p.Id)?.Subtypes.Contains(p.Subtype) == true));
    }

    /// <summary>How much an emphasis does: degrees of a turn, percent of size or transparency; null = the option is a direction.</summary>
    internal static double? AmountOf(string name, string option)
    {
        if (name is "emph.size" or "emph.transparency") return double.Parse(option, System.Globalization.CultureInfo.InvariantCulture);
        if (name != "emph.spin") return null;
        var dot = option.IndexOf('.');
        return (option[(dot + 1)..] switch { "quarter" => 90, "half" => 180, "twice" => 720, _ => 360 }) * (option.StartsWith("counter", StringComparison.Ordinal) ? -1 : 1);
    }

    private string? OptionHere()
    {
        if (EffectsHere is not [var i, ..]) return null;
        var e = FrontSlide!.Timing.Effects[i];
        if (EffectName(e) is not { } name) return null;
        var options = SlidesEffects.AnimationOptions(name, ThemeHere, _ribbonLabels).Select(static o => o.Value as string).OfType<string>();
        if (HasColor(name)) return e.Behaviors.OfType<ColorBehavior>().Select(static b => b.To).OfType<XElem>().Select(static c => c.Name == "a:schemeClr" ? c["val"] : c.Descendant("a:schemeClr")?["val"]).FirstOrDefault(options.Contains);
        double? amount = name switch { "emph.spin" => e.Behaviors.OfType<RotateBehavior>().FirstOrDefault()?.By, "emph.size" => e.Behaviors.OfType<ScaleBehavior>().FirstOrDefault() is { } s ? (s.By ?? s.To)?.X * 100 : null, _ => null };
        return name.StartsWith("emph.", StringComparison.Ordinal) ? options.FirstOrDefault(o => amount is { } x && AmountOf(name, o) is { } y && Math.Abs(x - y) < 0.5)
            : options.FirstOrDefault(o => SlidesEffects.Preset(name, o) is { } p && p.Id == e.Preset && p.Subtype == e.Subtype);
    }

    // ───────────── text paragraph by paragraph ─────────────

    private string? SequenceHere()
    {
        if (OnlyShape is not { } s || FrontSlide is not { } slide) return null;
        var own = slide.Timing.Effects.Where(e => e.Target.Shape == s.Id).ToList();
        return own.Count == 0 ? null : own.TrueForAll(static e => !e.Target.IsText) ? "one" : own.Count(static e => e.Target.IsText && e.Start == EffectStart.OnClick) > 1 ? "paragraph" : "all";
    }

    /// <summary>The text as one thing, all paragraphs together, or one after the other: the first effect of the object is made again that way.</summary>
    private void SetSequence(string how)
    {
        if (OnlyShape is not { } s || FrontSlide is not { } slide || SequenceHere() == how) return;
        var all = slide.Timing.Effects;
        if (all.FirstOrDefault(e => e.Target.Shape == s.Id) is not { } first) return;
        Editor.Group(SlideEditKind.Animation, () =>
        {
            Editor.RemoveEffects([.. all.Select(static (e, i) => (e, i)).Where(x => x.e.Target.Shape == s.Id && x.e.Class == first.Class && x.e.Preset == first.Preset).Select(static x => x.i)]);
            var info = EffectGallery.Find(first.Class, first.Preset) ?? new EffectInfo(first.Class, first.Preset, "", [first.Subtype], first.Duration);
            var made = Editor.AddEffect(info with { Duration = first.Duration }, first.Subtype, first.Start, byParagraph: how != "one");
            if (how == "all")
                foreach (var i in made.Skip(1)) Editor.ChangeEffect(i, new EffectChange { Start = EffectStart.WithPrevious });
        });
        _chosenEffect = null;
        TryOut(false);
    }

    private void ToggleEffectPainter()
    {
        if (_effectPainter is not null && !_effectPainterStays && IsSecondPress) _effectPainterStays = true;
        else
        {
            _effectPainter = _effectPainter is null && FrontSlide is { } slide && EffectsHere.Count > 0 ? [.. EffectsHere.Select(i => slide.Timing.Effects[i])] : null;
            (_effectPainterStays, _painterAt) = (false, Environment.TickCount64);
            _surface.Cursor = _effectPainter is null ? null : System.Windows.Input.Cursors.Pen;
        }
        RaiseState();
    }

    /// <summary>The effects that were taken go to the object that is clicked, behind those of the slide; it loses its own.</summary>
    private bool PaintEffectsAt(System.Windows.Point at)
    {
        if (_effectPainter is not { } effects || _scene is not { } scene || Objects.ShapeHits.At(scene, _surface.Geometry.ToPage(at), 4 / _surface.Geometry.Scale) is not [var hit, ..]) return false;
        if (!_effectPainterStays)
        {
            _effectPainter = null;
            _surface.Cursor = null;
        }
        SelectShapes([hit.Id]);
        _chosenEffect = null;
        Edit(() => Editor.Group(SlideEditKind.Animation, () =>
        {
            if (EffectsHere is { Count: > 0 } old) Editor.RemoveEffects([.. old]);
            foreach (var e in effects)
            {
                // paragraphs are of the other text: the object as a whole
                var made = Editor.AddEffect((EffectGallery.Find(e.Class, e.Preset) ?? new EffectInfo(e.Class, e.Preset, "", [e.Subtype], e.Duration)) with { Duration = e.Duration }, e.Subtype, e.Start);
                if (e.Delay > 0)
                    foreach (var i in made) Editor.ChangeEffect(i, new EffectChange { Delay = e.Delay });
            }
        }));
        TryOut(false);
        RaiseState();
        return true;
    }
}
