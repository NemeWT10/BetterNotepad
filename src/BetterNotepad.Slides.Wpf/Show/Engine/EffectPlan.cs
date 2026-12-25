using System.Collections.Immutable;
using System.Windows;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Timing;

namespace BetterNotepad.Slides.Wpf.Show.Engine;

/// <summary>
/// An effect ready to be computed at any time: formulas read, colors looked up, parts counted. It plays what the file says in its
/// behaviors; the number and name of the effect are of no matter, so what this app has never heard of moves as well.
/// </summary>
internal sealed class EffectPlan
{
    private const double Hue = 21600000, Percent = 100000;

    private readonly PlannedBehavior[] _behaviors;
    private readonly PlannedLook[] _looks;
    private readonly IEffectStage _stage;
    private readonly IReadOnlyList<Rect> _parts;
    private readonly Rect _box;

    /// <summary>A behavior with its formulas.</summary>
    private sealed record PlannedBehavior(Behavior Behavior)
    {
        public (double Time, Formula? Value, string Word, Formula? Bend)[] Keys { get; init; } = [];
        public Formula? From { get; init; }
        public Formula? To { get; init; }
        public Formula? By { get; init; }
        public MotionPath? Path { get; init; }
    }

    /// <summary>Changes of the look that come and go together.</summary>
    private sealed record PlannedLook(Behavior Pace, LookChange Change)
    {
        /// <summary>For looks that jump from key to key.</summary>
        public (double Time, LookChange? Change)[] Keys { get; init; } = [];
    }

    public EffectPlan(AnimationEffect effect, IEffectStage stage)
    {
        (Effect, _stage) = (effect, stage);
        Target = effect.Target;
        _box = stage.BoxOf(Target);
        _parts = effect.Iteration is { } i ? stage.PartsOf(Target, i.Kind) : [];
        Single = Pace.LengthOf(effect);
        Interval = _parts.Count > 1 ? effect.Iteration!.Share is { } share ? share * Single : effect.Iteration.Milliseconds : 0;
        _behaviors = [.. effect.Behaviors.Where(static b => !b.ForBrowsers).Select(Plan).OfType<PlannedBehavior>()];
        _looks = [.. Looks(effect.Behaviors)];
        if (effect.After?.Dim is { } dim && ColorOf(dim) is { } color) Dim = LookChange.All(new ColorChange(color));
    }

    public AnimationEffect Effect { get; }

    public EffectTarget Target { get; }

    /// <summary>It changes how something looks; one that only plays a film needs no pictures of its own.</summary>
    public bool HasPicture => _behaviors.Length > 0 || _looks.Length > 0;

    /// <summary>One run of one part.</summary>
    public double Single { get; }

    /// <summary>From one letter or word to the next.</summary>
    public double Interval { get; }

    /// <summary>Letters or words that are moved one by one; 0 = it moves as a whole.</summary>
    public int Parts => _parts.Count;

    /// <summary>One run of everything.</summary>
    public double Once => Single + Math.Max(0, Parts - 1) * Interval;

    /// <summary>It goes on until the slide or the step ends.</summary>
    public bool IsEndless => double.IsInfinity(Effect.Repeat) && Once > 0;

    /// <summary>All runs; an endless one counts once.</summary>
    public double Length => Pace.Whole(Once, double.IsFinite(Effect.Repeat) ? Effect.Repeat : 1, Effect.AutoReverse);

    /// <summary>The look it leaves behind when its shape is dimmed afterwards.</summary>
    public LookChange? Dim { get; }

    /// <summary>The first thing it does to whether its shape is seen; null = nothing.</summary>
    public bool? Shows => _behaviors.Select(static b => b.Behavior).OfType<SetBehavior>().Where(static b => b.Attribute == "style.visibility").OrderBy(static b => b.Delay).Select(static b => (bool?)(b.Value != "hidden")).FirstOrDefault();

    // ───────────── making ready ─────────────

    private static PlannedBehavior? Plan(Behavior b) => b switch
    {
        SetBehavior { Attribute: "style.visibility" } => new PlannedBehavior(b),
        SetBehavior s when IsMeasure(s.Attribute) => new PlannedBehavior(b) { To = Formula.Parse(s.Value) },
        AnimateBehavior a when IsMeasure(a.Attribute) || a.Attribute == "style.visibility" => new PlannedBehavior(b)
        {
            Keys = [.. a.Keys.Select(static k => (k.Time, Formula.Parse(k.Value), k.Value, Formula.Parse(k.Formula)))], From = Formula.Parse(a.From), To = Formula.Parse(a.To), By = Formula.Parse(a.By),
        },
        FilterBehavior { Filter: not "image" } or ScaleBehavior or RotateBehavior => new PlannedBehavior(b),
        MotionBehavior m => new PlannedBehavior(b) { Path = MotionPath.Parse(m.Path) },
        _ => null,
    };

    private static readonly LookChange None = new();

    private static bool IsMeasure(string attribute) => attribute is "ppt_x" or "ppt_y" or "ppt_w" or "ppt_h" or "ppt_r" or "r" or "style.rotation" or "style.opacity" or "style.fontSize" or "xshear";

    private IEnumerable<PlannedLook> Looks(ImmutableArray<Behavior> behaviors)
    {
        var smooth = new List<PlannedLook>();
        foreach (var b in behaviors)
        {
            if (b.ForBrowsers) continue;
            if (b is AnimateBehavior { Discrete: true } jumps && jumps.Keys.Length > 0)
            {
                var keys = jumps.Keys.Select((k, i) => (k.Time, jumps.KeyColors.Length > i ? jumps.KeyColors[i] is { } kc && ColorOf(kc) is { } c ? In(jumps.Attribute, new ColorChange(c)) : null : Word(jumps.Attribute, k.Value))).ToArray();
                if (keys.Any(static k => k.Item2 is not null)) yield return new PlannedLook(b, new LookChange()) { Keys = keys };
                continue;
            }
            var change = b switch
            {
                ColorBehavior c when ChangeOf(c) is { } to => In(c.Attribute, to), SetBehavior { Color: { } fixedColor } s when ColorOf(fixedColor) is { } to => In(s.Attribute, new ColorChange(to)),
                SetBehavior s => Word(s.Attribute, s.Value), _ => null,
            };
            // what is said about the fill of a box whose writing alone is animated has no effect
            if (change is not null && Effect.TextOnly) change = change with { Fill = null, Line = null, FillOn = false, LineOn = false };
            if (change is null || change == None) continue;
            // letters, fill and line that change color together are one other look
            var with = smooth.FindIndex(l => l.Pace is ColorBehavior == b is ColorBehavior && l.Pace.Delay == b.Delay && l.Pace.Duration == b.Duration && l.Pace.AutoReverse == b.AutoReverse && l.Pace.Repeat == b.Repeat);
            if (with < 0 && b is SetBehavior { Attribute: "fill.on" or "stroke.on" }) with = smooth.FindIndex(l => l.Pace.Delay == b.Delay);
            if (with < 0) smooth.Add(new PlannedLook(b, change));
            else smooth[with] = smooth[with] with { Change = smooth[with].Change.And(change) };
        }
        foreach (var l in smooth) yield return l;
    }

    private static LookChange? In(string attribute, ColorChange c) => attribute.ToLowerInvariant() switch
    {
        "style.color" => new LookChange { Text = c }, "fillcolor" or "fill.color" => new LookChange { Fill = c }, "stroke.color" => new LookChange { Line = c }, "ppt_c" => LookChange.All(c), _ => null,
    };

    private static LookChange? Word(string attribute, string value) => attribute switch
    {
        "style.fontWeight" => new LookChange { Bold = value == "bold" }, "style.fontStyle" => new LookChange { Italic = value == "italic" }, "style.textDecorationUnderline" => new LookChange { Underline = value == "true" },
        "fill.on" when value == "true" => new LookChange { FillOn = true }, "stroke.on" when value == "true" => new LookChange { LineOn = true }, _ => null,
    };

    private ColorChange? ChangeOf(ColorBehavior c)
    {
        if (c.To is { } to) return ColorOf(to) is { } color ? new ColorChange(color) : null;
        if (c.By is not { } by) return null;
        if (by.Name == "p:hsl") return new ColorChange(null, (by.Double("h") ?? 0) / Hue, (by.Double("s") ?? 0) / Percent, (by.Double("l") ?? 0) / Percent);
        return ColorOf(by) is { } sum ? new ColorChange(sum) : null;
    }

    private Rgba? ColorOf(XElem e) => e.Name switch
    {
        "p:rgb" => Rgba.From(Part(e, "r"), Part(e, "g"), Part(e, "b")), "p:hsl" => ColorMath.FromHsl((e.Double("h") ?? 0) / Hue, Part(e, "s"), Part(e, "l")), _ => _stage.ColorOf(e),
    };

    private static double Part(XElem e, string name) => Math.Clamp((e.Double(name) ?? 0) / Percent, 0, 1);

    // ───────────── at a time ─────────────

    /// <summary>Changes a state by what this effect does.</summary>
    /// <param name="time">Milliseconds since its start; infinity = it is over.</param>
    /// <param name="part">The letter or word meant; −1 = the whole.</param>
    public void Apply(ActorState s, double time, int part = -1)
    {
        if (time < 0 || (Effect.Rewinds && time >= Length && (!IsEndless || double.IsInfinity(time)))) return;
        var once = Once;
        double local;
        if (once <= 0) local = double.PositiveInfinity;
        else if (time >= (IsEndless ? double.PositiveInfinity : Length)) local = Effect.AutoReverse ? 0 : double.PositiveInfinity;
        else
        {
            var share = time % (once * (Effect.AutoReverse ? 2 : 1)) / once;
            if (share > 1) share = 2 - share;
            local = Pace.Smooth(share, Effect.Accelerate, Effect.Decelerate) * once;
        }
        var box = _box;
        if (part >= 0 && _parts.Count > 0)
        {
            part = Math.Min(part, _parts.Count - 1);
            box = _parts[part];
            local -= (Effect.Iteration!.Backwards ? _parts.Count - 1 - part : part) * Interval;
            if (local < 0) return;
        }
        Apply(s, local, box);
    }

    private void Apply(ActorState s, double time, Rect box)
    {
        var size = _stage.Size;
        var v = new FormulaValues { BaseX = (box.X + box.Width / 2) / size.Width, BaseY = (box.Y + box.Height / 2) / size.Height, BaseW = box.Width / size.Width, BaseH = box.Height / size.Height };
        (v.X, v.Y, v.W, v.H, v.R) = (v.BaseX + s.X, v.BaseY + s.Y, v.BaseW * s.W, v.BaseH * s.H, s.Turn + s.Angle);
        s.Pivot = new Point(box.X + box.Width / 2, box.Y + box.Height / 2);
        foreach (var p in _behaviors)
        {
            if (Pace.Of(p.Behavior, time) is not { } share) continue;
            switch (p.Behavior)
            {
                case SetBehavior { Attribute: "style.visibility" } set: s.Visible = set.Value != "hidden"; break;
                case SetBehavior set when p.To is { } value: Put(s, set.Attribute, value.Compute(v), v); break;
                case AnimateBehavior { Attribute: "style.visibility" }: s.Visible = Key(p, share).Word != "hidden"; break;
                case AnimateBehavior a: Animate(s, p, a, share, ref v); break;
                case FilterBehavior f:
                    if (f.Filter == "fade") s.Opacity *= Math.Clamp(f.In ? share : 1 - share, 0, 1);
                    else if (share < 1 || !f.In) s.Filters.Add((f.Filter, f.In, Math.Clamp(share, 0, 1)));
                    break;
                case ScaleBehavior c:
                {
                    // "to" names a size, "by" makes larger or smaller what there is
                    var from = c.From ?? (s.ScaleX, s.ScaleY);
                    if (c.To is { } to) (s.ScaleX, s.ScaleY) = (from.X + (to.X - from.X) * share, from.Y + (to.Y - from.Y) * share);
                    else if (c.By is { } by) (s.ScaleX, s.ScaleY) = (from.X * (1 + (by.X - 1) * share), from.Y * (1 + (by.Y - 1) * share));
                    break;
                }
                case RotateBehavior r:
                    s.Turn += r.To is { } angle ? (r.From ?? 0) + (angle - (r.From ?? 0)) * share : (r.From ?? 0) + (r.By ?? 0) * share;
                    break;
                case MotionBehavior when p.Path is { } path:
                {
                    // a path starts where the shape was laid out, not where an earlier one has left it
                    var at = path.At(share);
                    (s.X, s.Y) = (at.X, at.Y);
                    break;
                }
            }
        }
        foreach (var l in _looks)
        {
            if (Pace.Of(l.Pace, time) is not { } share) continue;
            if (l.Keys.Length == 0) Add(l.Change, l.Pace is SetBehavior ? 1 : share);
            else
            {
                LookChange? now = null;
                foreach (var (at, change) in l.Keys)
                    if (share >= at - 1e-9) now = change;
                if (now is not null) Add(now, 1);
            }
        }

        void Add(LookChange change, double share)
        {
            if (share > 0.0005) s.Looks.Add((change, Math.Min(share, 1)));
        }
    }

    private static (double Time, Formula? Value, string Word, Formula? Bend) Key(PlannedBehavior p, double share)
    {
        var found = p.Keys.Length > 0 ? p.Keys[0] : default;
        foreach (var k in p.Keys)
            if (share >= k.Time - 1e-9) found = k;
        return found with { Word = found.Word ?? "" };
    }

    private static void Animate(ActorState s, PlannedBehavior p, AnimateBehavior a, double share, ref FormulaValues v)
    {
        var now = a.Attribute switch
        {
            "ppt_x" => v.BaseX + s.X, "ppt_y" => v.BaseY + s.Y, "ppt_w" => v.BaseW * s.W, "ppt_h" => v.BaseH * s.H, "ppt_r" or "r" => s.Turn, "style.rotation" => s.Angle, "style.opacity" => s.Opacity, "xshear" => s.Shear, "style.fontSize" => s.TextSize, _ => 1,
        };
        double value;
        if (p.Keys.Length > 0)
        {
            if (Between(p, a, share, ref v) is not { } between) return;
            value = a.Adds ? now + between : between;
        }
        else if (p.To is { } to)
        {
            var from = p.From?.Compute(v) ?? now;
            value = from + (to.Compute(v) - from) * share;
            if (a.Adds) value += now;
        }
        else if (p.By is { } by) value = (p.From?.Compute(v) ?? now) + by.Compute(v) * share;
        else return;
        Put(s, a.Attribute, value, v);
    }

    /// <summary>Gives a property the value a file states.</summary>
    private static void Put(ActorState s, string attribute, double value, in FormulaValues v)
    {
        switch (attribute)
        {
            case "ppt_x": s.X = value - v.BaseX; break;
            case "ppt_y": s.Y = value - v.BaseY; break;
            // a line has no height: it stays the line it is
            case "ppt_w": s.W = v.BaseW > 1e-9 ? value / v.BaseW : 1; break;
            case "ppt_h": s.H = v.BaseH > 1e-9 ? value / v.BaseH : 1; break;
            case "ppt_r" or "r": s.Turn = value; break;
            case "style.rotation": s.Angle = value; break;
            case "style.opacity": s.Opacity = Math.Clamp(value, 0, 1); break;
            case "xshear": s.Shear = value; break;
            case "style.fontSize": s.TextSize = Math.Clamp(value, 0.01, 20); break;
        }
    }

    private static double? Between(PlannedBehavior p, AnimateBehavior a, double share, ref FormulaValues v)
    {
        var keys = p.Keys;
        var i = 0;
        // smooth ones end inside of their last stretch: a formula that stands at its beginning also says where it ends
        while (i + (a.Discrete ? 1 : 2) < keys.Length && share >= keys[i + 1].Time - 1e-9) i++;
        if (keys[i].Value is not { } start) return null;
        var value = start.Compute(v);
        if (i + 1 < keys.Length && !a.Discrete && keys[i + 1].Value is { } end && keys[i + 1].Time > keys[i].Time)
            value += (end.Compute(v) - value) * (share - keys[i].Time) / (keys[i + 1].Time - keys[i].Time);
        if (keys[i].Bend is not { } bend) return value;
        v.Value = value;
        return bend.Compute(v);
    }
}
