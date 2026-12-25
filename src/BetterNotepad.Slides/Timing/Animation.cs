using System.Collections.Immutable;
using System.Globalization;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Timing;

public enum EffectClass : byte { Entrance, Emphasis, Exit, Motion, Media }

public enum EffectStart : byte { OnClick, WithPrevious, AfterPrevious }

/// <summary>What an effect or one of its behaviors moves: a shape, or only some of its paragraphs.</summary>
/// <param name="Shape">Its id on the slide.</param>
/// <param name="FirstParagraph">−1 = the whole shape.</param>
public readonly record struct EffectTarget(int Shape, int FirstParagraph = -1, int LastParagraph = -1)
{
    public bool IsText => FirstParagraph >= 0;

    /// <summary>Only the shape without its text (p:bg), when the text is animated for itself.</summary>
    public bool ShapeOnly { get; init; }

    /// <summary>Only a series, category or node of a chart or diagram (p:graphicEl); this app moves the whole object.</summary>
    public bool IsElement { get; init; }

    internal static EffectTarget? Read(XElem? tgtEl)
    {
        if (tgtEl?.Child("p:spTgt") is not { } sp || sp.Int("spid") is not { } id) return null;
        var range = sp.Path("p:txEl", "p:pRg");
        return range is null ? new EffectTarget(id) { ShapeOnly = sp.Child("p:bg") is not null, IsElement = sp.Child("p:graphicEl") is not null || sp.Child("p:oleChartEl") is not null } : new EffectTarget(id, range.Int("st") ?? 0, range.Int("end") ?? range.Int("st") ?? 0);
    }
}

/// <summary>One elementary movement of an effect. Times in milliseconds; <see cref="Delay"/> counts from the start of the effect.</summary>
public abstract record Behavior
{
    public required EffectTarget Target { get; init; }
    public double Delay { get; init; }
    /// <summary>Infinity = until the slide ends.</summary>
    public double Duration { get; init; }
    /// <summary>Shares of the time spent getting faster and slower.</summary>
    public double Accelerate { get; init; }
    public double Decelerate { get; init; }
    public bool AutoReverse { get; init; }
    /// <summary>Times; infinity = until the slide ends.</summary>
    public double Repeat { get; init; } = 1;
    /// <summary>Keeps its last state; otherwise nothing of it is left when it is over.</summary>
    public bool Holds { get; init; } = true;
    /// <summary>Bends the time inside (tmFilter): the share of the time that has passed and the share of the way; empty = straight.</summary>
    public ImmutableArray<(double Time, double Value)> TimeFilter { get; init; } = [];
    /// <summary>Says for browsers (rctx="IE") what another behavior says for PowerPoint: not played.</summary>
    public bool ForBrowsers { get; init; }
}

public enum IterationKind : byte { Letter, Word }

/// <summary>Text comes letter by letter or word by word: each part starts a little after the one before.</summary>
/// <param name="Share">The distance as a share of the effect's duration; null = <paramref name="Milliseconds"/> says it.</param>
public sealed record TextIteration(IterationKind Kind, double? Share, double Milliseconds, bool Backwards);

/// <summary>What becomes of a shape when its effect is over: it vanishes or gets another color.</summary>
/// <param name="Dim">The color (DrawingML); null = it is hidden.</param>
/// <param name="OnNextClick">Not at once but when the next step begins.</param>
public sealed record AfterEffect(XElem? Dim, bool OnNextClick);

/// <summary>A film or sound of the slide as p:timing knows it.</summary>
/// <param name="Shape">Its picture on the slide.</param>
public sealed record MediaNode(int Shape, bool IsVideo)
{
    /// <summary>0 … 1.</summary>
    public double Volume { get; init; } = 0.8;
    public bool Muted { get; init; }
    public bool Loops { get; init; }
    public bool FullScreen { get; init; }
    /// <summary>A sound that was spoken for this slide: silent when the show runs without narration (<see cref="Model.ShowSettings.WithoutNarration"/>).</summary>
    public bool IsNarration { get; init; }
    /// <summary>Goes on over so many slides.</summary>
    public int Slides { get; init; } = 1;
    /// <summary>False: its picture is only seen while it plays.</summary>
    public bool ShownWhenStopped { get; init; } = true;
}

/// <summary>Sets a property at once: "style.visibility" to "visible".</summary>
public sealed record SetBehavior(string Attribute, string Value) : Behavior
{
    /// <summary>The value when it is a color.</summary>
    public XElem? Color { get; init; }
}

/// <summary>A property over time ("ppt_x", "ppt_y", "ppt_w", "ppt_h", "ppt_r", "style.rotation", "style.opacity"…): values are numbers or formulas with #ppt_x and the like, 1 = the slide's width or height.</summary>
/// <param name="Keys">Time (0 … 1), value, and a formula in which $ is that value.</param>
public sealed record AnimateBehavior(string Attribute, ImmutableArray<(double Time, string Value, string? Formula)> Keys, string? From, string? To, string? By, bool Discrete) : Behavior
{
    /// <summary>For keys that are colors; empty for numbers and words.</summary>
    public ImmutableArray<XElem?> KeyColors { get; init; } = [];
    /// <summary>Counted on top of what other behaviors do to the property now.</summary>
    public bool Adds { get; init; }
}

/// <summary>The shape appears or vanishes through a filter: "fade", "wipe(left)", "blinds(horizontal)", "circle(in)", "wheel(4)"…</summary>
public sealed record FilterBehavior(string Filter, bool In) : Behavior;

/// <summary>Grows or shrinks; shares of the size (1 = 100 %).</summary>
public sealed record ScaleBehavior((double X, double Y)? From, (double X, double Y)? To, (double X, double Y)? By) : Behavior;

/// <summary>Turns by degrees clockwise.</summary>
public sealed record RotateBehavior(double? By, double? From, double? To) : Behavior;

/// <summary>Moves along a path of M, L, C, Z, E in shares of the slide, starting at the shape's middle.</summary>
public sealed record MotionBehavior(string Path) : Behavior;

/// <summary>A color changes; <paramref name="To"/> and <paramref name="By"/> are DrawingML colors or p:rgb / p:hsl.</summary>
public sealed record ColorBehavior(string Attribute, XElem? From, XElem? To, XElem? By) : Behavior;

/// <summary>Something for media or objects: "playFrom(0.0)", "togglePause", "stop".</summary>
public sealed record CommandBehavior(string Command) : Behavior;

/// <summary>An effect as the animation pane lists it.</summary>
public sealed record AnimationEffect
{
    public required EffectTarget Target { get; init; }
    public required EffectClass Class { get; init; }
    /// <summary>PowerPoint's number of the effect in its class (entrance: 1 appear, 2 fly in, 10 fade, 22 wipe…).</summary>
    public required int Preset { get; init; }
    /// <summary>The effect's direction or variant.</summary>
    public int Subtype { get; init; }
    public EffectStart Start { get; init; }
    /// <summary>Milliseconds from its turn to its start.</summary>
    public double Delay { get; init; }
    /// <summary>Milliseconds of one run.</summary>
    public double Duration { get; init; }
    public double Repeat { get; init; } = 1;
    public bool AutoReverse { get; init; }
    /// <summary>Repeats until the next click instead of until the slide ends.</summary>
    public bool UntilNextClick { get; init; }
    /// <summary>Shares of the whole effect spent getting faster and slower ("smooth start", "smooth end").</summary>
    public double Accelerate { get; init; }
    public double Decelerate { get; init; }
    /// <summary>Back to how it was before when it is over.</summary>
    public bool Rewinds { get; init; }
    public TextIteration? Iteration { get; init; }
    public AfterEffect? After { get; init; }
    /// <summary>A sound that is played with it (relationship of the slide).</summary>
    public string? SoundRelId { get; init; }
    /// <summary>Only the writing of the shape takes part, its fill and line stay as they are (p:bldP without animBg).</summary>
    public bool TextOnly { get; init; }
    /// <summary>Ties the effects of one shape's paragraphs together.</summary>
    public int Group { get; init; }
    public ImmutableArray<Behavior> Behaviors { get; init; } = [];

    /// <summary>The effect's p:par as in the file; "" for a new one that has not been written yet.</summary>
    internal string Xml { get; init; } = "";

    /// <summary>When everything of it is over, counted from its start.</summary>
    public double Length => Behaviors.Select(static b => b.Delay + b.Duration * b.Repeat * (b.AutoReverse ? 2 : 1)).Where(double.IsFinite).DefaultIfEmpty(Duration).Max() * (double.IsFinite(Repeat) ? Repeat : 1) * (AutoReverse ? 2 : 1);
}

/// <summary>Effects that a click on a shape starts (a trigger). Kept and played, not edited.</summary>
public sealed record TriggeredEffects(int Trigger, ImmutableArray<AnimationEffect> Effects);

/// <summary>What one click starts: effects with the time each begins at, counted from the click.</summary>
public sealed record AnimationStep(bool OnClick, ImmutableArray<(AnimationEffect Effect, double At)> Effects);

/// <summary>
/// The animations of a slide (p:timing). <see cref="Effects"/> lists the main sequence when it is built the way PowerPoint builds it;
/// otherwise it is kept as it is and <see cref="IsReadable"/> is false.
/// </summary>
public sealed class SlideTiming
{
    public static readonly SlideTiming None = new();

    private ImmutableArray<AnimationStep> _steps;

    private SlideTiming()
    {
    }

    /// <summary>p:timing; null without animations.</summary>
    public XElem? Element { get; private init; }

    public ImmutableArray<AnimationEffect> Effects { get; private init; } = [];

    public ImmutableArray<TriggeredEffects> Triggered { get; private init; } = [];

    /// <summary>Films and sounds with their volume and other settings for the show.</summary>
    public ImmutableArray<MediaNode> Media { get; private init; } = [];

    /// <summary>Everything in the main sequence is in <see cref="Effects"/>: it can be edited.</summary>
    public bool IsReadable { get; private init; } = true;

    /// <summary>The main sequence as the show plays it. The first step starts by itself when its first effect does not wait for a click.</summary>
    public ImmutableArray<AnimationStep> Steps
    {
        get
        {
            if (_steps.IsDefault) ImmutableInterlocked.InterlockedInitialize(ref _steps, StepsOf(Effects));
            return _steps;
        }
    }

    public static ImmutableArray<AnimationStep> StepsOf(ImmutableArray<AnimationEffect> effects)
    {
        var steps = ImmutableArray.CreateBuilder<AnimationStep>();
        List<(AnimationEffect, double)>? now = null;
        var click = false;
        double from = 0, end = 0;
        foreach (var e in effects)
        {
            if (now is null || e.Start == EffectStart.OnClick)
            {
                if (now is not null) steps.Add(new AnimationStep(click, [.. now]));
                now = [];
                click = e.Start == EffectStart.OnClick;
                from = end = 0;
            }
            else if (e.Start == EffectStart.AfterPrevious) from = end;
            now.Add((e, from + e.Delay));
            end = Math.Max(end, from + e.Delay + e.Length);
        }
        if (now is not null) steps.Add(new AnimationStep(click, [.. now]));
        return steps.ToImmutable();
    }

    // ───────────── reading ─────────────

    internal static SlideTiming Read(Fragment page)
    {
        if (page.Element.Child("p:timing") is not { } timing) return None;
        var effects = ImmutableArray.CreateBuilder<AnimationEffect>();
        var triggered = ImmutableArray.CreateBuilder<TriggeredEffects>();
        var media = ImmutableArray.CreateBuilder<MediaNode>();
        var readable = true;
        foreach (var node in timing.Path("p:tnLst", "p:par", "p:cTn", "p:childTnLst")?.Children ?? [])
        {
            if (MediaOf(node) is { } m) media.Add(m);
            if (node.Name != "p:seq" || node.Child("p:cTn") is not { } seq) continue; // media nodes stand beside the sequences
            if (seq["nodeType"] == "mainSeq") readable &= Sequence(page, seq, effects);
            else if (seq["nodeType"] == "interactiveSeq")
            {
                var list = ImmutableArray.CreateBuilder<AnimationEffect>();
                Sequence(page, seq, list);
                var trigger = seq.Child("p:stCondLst")?.Descendants().FirstOrDefault(static d => d.Name == "p:spTgt")?.Int("spid") ?? 0;
                if (list.Count > 0) triggered.Add(new TriggeredEffects(trigger, list.ToImmutable()));
            }
            else readable = false;
        }
        var texts = (timing.Child("p:bldLst")?.ChildrenNamed("p:bldP") ?? []).Where(static b => b["build"] is null or "whole" && b.Bool("animBg") != true).Select(static b => (b.Int("spid") ?? 0, b.Int("grpId") ?? 0)).ToHashSet();
        if (texts.Count > 0)
        {
            for (var i = 0; i < effects.Count; i++) effects[i] = Marked(effects[i]);
            for (var i = 0; i < triggered.Count; i++) triggered[i] = triggered[i] with { Effects = [.. triggered[i].Effects.Select(Marked)] };
        }
        return new SlideTiming { Element = timing, Effects = effects.ToImmutable(), Triggered = triggered.ToImmutable(), Media = media.ToImmutable(), IsReadable = readable };

        AnimationEffect Marked(AnimationEffect e) => e.Target is { IsText: false, ShapeOnly: false } && texts.Contains((e.Target.Shape, e.Group)) ? e with { TextOnly = true } : e;
    }

    private static MediaNode? MediaOf(XElem node)
    {
        if (node.Name is not ("p:audio" or "p:video") || node.Child("p:cMediaNode") is not { } m || m.Path("p:tgtEl", "p:spTgt")?.Int("spid") is not { } shape) return null;
        return new MediaNode(shape, node.Name == "p:video")
        {
            Volume = Math.Clamp((m.Double("vol") ?? 50000) / 100000, 0, 1), Muted = m.Bool("mute") == true, Loops = m.Child("p:cTn")?["repeatCount"] is { } r && Times(r) > 1, FullScreen = node.Bool("fullScrn") == true, IsNarration = node.Bool("isNarration") == true,
            Slides = Math.Max(m.Int("numSld") ?? 1, 1), ShownWhenStopped = m.Bool("showWhenStopped") != false,
        };
    }

    /// <summary>Clicks, inside them groups that run after each other, inside those the effects.</summary>
    private static bool Sequence(Fragment page, XElem seq, ImmutableArray<AnimationEffect>.Builder into)
    {
        var readable = true;
        foreach (var click in seq.Child("p:childTnLst")?.Children ?? [])
        {
            if (click.Name != "p:par") { readable = false; continue; }
            foreach (var group in click.Path("p:cTn", "p:childTnLst")?.Children ?? [])
            {
                if (group.Name != "p:par") { readable = false; continue; }
                foreach (var effect in group.Path("p:cTn", "p:childTnLst")?.Children ?? [])
                    if (effect.Name == "p:par" && Effect(page, effect) is { } e) into.Add(e);
                    else readable = false;
            }
        }
        return readable;
    }

    /// <summary>One effect that stands for itself (p:par).</summary>
    internal static AnimationEffect? ReadEffect(string xml) => Fragment.Parse(xml) is var f ? Effect(f, f.Element) : null;

    private static AnimationEffect? Effect(Fragment page, XElem par)
    {
        if (par.Child("p:cTn") is not { } tn) return null;
        var behaviors = ImmutableArray.CreateBuilder<Behavior>();
        foreach (var b in tn.Child("p:childTnLst")?.Children ?? []) ReadBehavior(b, 0, behaviors);
        if (behaviors.Count == 0) return null;
        var repeat = Times(tn["repeatCount"]);
        AfterEffect? after = null;
        string? sound = null;
        foreach (var sub in tn.Child("p:subTnLst")?.Children ?? [])
        {
            if (sub.Name == "p:audio") sound = sub.Path("p:cMediaNode", "p:tgtEl", "p:sndTgt")?["r:embed"] ?? sound;
            else if (sub.Path("p:cBhvr", "p:cTn") is { } then && then.Bool("afterEffect") == true)
                after = new AfterEffect(sub.Name == "p:animClr" ? sub.Child("p:to")?.Children.FirstOrDefault() : null, then["masterRel"] == "nextClick");
        }
        return new AnimationEffect
        {
            Target = behaviors[0].Target, Xml = page.Slice(par),
            Class = tn["presetClass"] switch { "emph" => EffectClass.Emphasis, "exit" => EffectClass.Exit, "path" => EffectClass.Motion, "mediacall" or "verb" => EffectClass.Media, _ => EffectClass.Entrance },
            Preset = tn.Int("presetID") ?? 0, Subtype = tn.Int("presetSubtype") ?? 0, Group = tn.Int("grpId") ?? 0, Delay = DelayOf(tn), Repeat = repeat, AutoReverse = tn.Bool("autoRev") == true,
            UntilNextClick = tn.Child("p:endCondLst")?.ChildrenNamed("p:cond").Any(static c => c["evt"] == "onNext") == true, Accelerate = Portion(tn, "accel"), Decelerate = Portion(tn, "decel"), Rewinds = tn["fill"] == "remove",
            Iteration = IterationOf(tn.Child("p:iterate")), After = after, SoundRelId = sound, Behaviors = behaviors.ToImmutable(),
            Start = tn["nodeType"] switch { "withEffect" => EffectStart.WithPrevious, "afterEffect" => EffectStart.AfterPrevious, _ => EffectStart.OnClick },
            Duration = Milliseconds(tn["dur"]) ?? behaviors.Select(static b => b.Delay + b.Duration).Where(double.IsFinite).DefaultIfEmpty(0).Max(),
        };
    }

    private static double Portion(XElem tn, string name) => Math.Clamp((tn.Double(name) ?? 0) / 100000, 0, 1);

    private static TextIteration? IterationOf(XElem? e)
    {
        if (e is null || e["type"] is not ("lt" or "wd")) return null;
        return new TextIteration(e["type"] == "wd" ? IterationKind.Word : IterationKind.Letter, e.Child("p:tmPct")?.Double("val") / 100000, e.Child("p:tmAbs")?.Double("val") ?? 0, e.Bool("backwards") == true);
    }

    /// <summary>"0, 0; .2, .5; 1, 1"</summary>
    private static ImmutableArray<(double, double)> TimeFilterOf(string? s)
    {
        if (string.IsNullOrWhiteSpace(s)) return [];
        var list = ImmutableArray.CreateBuilder<(double, double)>();
        foreach (var pair in s.Split(';', StringSplitOptions.RemoveEmptyEntries))
            if (pair.Split(',') is [var t, var v] && double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out var time) && double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out var value)) list.Add((time, value));
        return list.ToImmutable();
    }

    private static void ReadBehavior(XElem e, double offset, ImmutableArray<Behavior>.Builder into)
    {
        if (e.Name is "p:par" or "p:seq" or "p:excl")
        {
            // effects with parts one after the other nest once more
            if (e.Child("p:cTn") is not { } inner) return;
            foreach (var c in inner.Child("p:childTnLst")?.Children ?? []) ReadBehavior(c, offset + DelayOf(inner), into);
            return;
        }
        if (e.Child("p:cBhvr") is not { } common || common.Child("p:cTn") is not { } tn || EffectTarget.Read(common.Child("p:tgtEl")) is not { } target) return;
        var attribute = common.Path("p:attrNameLst", "p:attrName")?.Text ?? "";
        Behavior? b = e.Name switch
        {
            "p:set" => new SetBehavior(attribute, ValueOf(e.Child("p:to")) ?? "") { Target = target, Color = ColorOf(e.Child("p:to")) },
            "p:anim" => new AnimateBehavior(attribute, [.. (e.Child("p:tavLst")?.ChildrenNamed("p:tav") ?? []).Select(static k => (Share(k["tm"]) ?? 0, ValueOf(k.Child("p:val")) ?? "0", k["fmla"]))],
                e["from"], e["to"], e["by"], e["calcmode"] == "discrete")
            {
                Target = target, Adds = common["additive"] == "sum", KeyColors = e["valueType"] == "clr" ? [.. (e.Child("p:tavLst")?.ChildrenNamed("p:tav") ?? []).Select(static k => ColorOf(k.Child("p:val")))] : [],
            },
            "p:animEffect" => new FilterBehavior(e["filter"] ?? "", e["transition"] != "out") { Target = target },
            "p:animScale" => new ScaleBehavior(Point(e.Child("p:from")), Point(e.Child("p:to")), Point(e.Child("p:by"))) { Target = target },
            "p:animRot" => new RotateBehavior(e.Double("by") / 60000, e.Double("from") / 60000, e.Double("to") / 60000) { Target = target },
            "p:animMotion" => new MotionBehavior(e["path"] ?? "") { Target = target },
            "p:animClr" => new ColorBehavior(attribute, First(e.Child("p:from")), First(e.Child("p:to")), First(e.Child("p:by"))) { Target = target },
            "p:cmd" => new CommandBehavior(e["cmd"] ?? "") { Target = target },
            _ => null,
        };
        if (b is null) return;
        into.Add(b with
        {
            Delay = offset + DelayOf(tn), Duration = Milliseconds(tn["dur"]) ?? 0, Accelerate = Portion(tn, "accel"), Decelerate = Portion(tn, "decel"), AutoReverse = tn.Bool("autoRev") == true,
            Repeat = Times(tn["repeatCount"]), Holds = tn["fill"] is "hold" or "freeze" or "transition", TimeFilter = TimeFilterOf(tn["tmFilter"]), ForBrowsers = common["rctx"] == "IE",
        });

        static XElem? First(XElem? x) => x is { Children.Count: > 0 } ? x.Children[0] : null;

        static (double, double)? Point(XElem? p) => p is null ? null : ((p.Double("x") ?? 100000) / 100000, (p.Double("y") ?? 100000) / 100000);
    }

    private static XElem? ColorOf(XElem? holder) => holder?.Child("p:clrVal") is { Children.Count: > 0 } c ? c.Children[0] : null;

    private static string? ValueOf(XElem? holder) => holder is not { Children.Count: > 0 } ? null : holder.Children[0]["val"];

    private static double DelayOf(XElem tn) => Milliseconds(tn.Path("p:stCondLst", "p:cond")?["delay"]) is { } d && double.IsFinite(d) ? d : 0;

    /// <summary>Milliseconds; "indefinite" = infinity.</summary>
    private static double? Milliseconds(string? s) => s == "indefinite" ? double.PositiveInfinity : double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : null;

    private static double Times(string? s) => s == "indefinite" ? double.PositiveInfinity : double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) && v > 0 ? v / 1000 : 1;

    private static double? Share(string? s) => double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v / 100000 : null;
}
