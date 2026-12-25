using System.Collections.Immutable;
using System.Windows;
using BetterNotepad.Slides.Timing;

namespace BetterNotepad.Slides.Wpf.Show.Engine;

/// <summary>A part of a slide that moves for itself: a whole shape, its body without the text, or a run of its paragraphs.</summary>
internal sealed class Actor(EffectTarget target)
{
    public EffectTarget Target => target;

    public ActorState State { get; } = new();

    /// <summary>One state for each letter or word while they move one by one; empty = all look like <see cref="State"/>.</summary>
    public IReadOnlyList<ActorState> Parts { get; internal set; } = [];

    /// <summary>How its text is taken apart now.</summary>
    public IterationKind PartKind { get; internal set; }

    internal bool Hidden { get; set; }

    internal List<ActorState> PartStates { get; } = [];
}

/// <summary>Something for the ears or a player, at its moment.</summary>
/// <param name="Shape">The film or sound meant; 0 for the sound of an effect.</param>
/// <param name="Command">"playFrom(0.0)", "togglePause", "stop"; for a sound "sound".</param>
internal readonly record struct ShowCue(int Shape, string Command, string? SoundRelId = null);

/// <summary>
/// The animations of one slide while it is shown: what has been started and when, and from that how every part of the slide looks at any
/// moment. Has no clock and no window: the time (milliseconds) is always given from outside, so a test or a picture can ask for any moment.
/// Going back is taking a step away; nothing is ever played backwards.
/// </summary>
internal sealed class SlideRun
{
    /// <summary>One click: effects and when they begin.</summary>
    private sealed record Step(bool OnClick, (EffectPlan Plan, double At)[] Effects);

    private sealed class Sequence(int trigger, Step[] steps)
    {
        public int Trigger => trigger;
        public Step[] Steps => steps;
        public int Done;
    }

    /// <summary>An effect that was started.</summary>
    private sealed class Started(EffectPlan plan, Sequence of, int step, double at)
    {
        public EffectPlan Plan => plan;
        public Sequence Of => of;
        public int Step => step;
        public double At => at;
        /// <summary>The speaker went on: it is at its end, however much was left of it.</summary>
        public bool Finished;
        /// <summary>When the next step of its sequence began.</summary>
        public double Next = double.PositiveInfinity;
        public double CuesUntil = double.NegativeInfinity;
    }

    private readonly IEffectStage _stage;
    private readonly Sequence _main;
    private readonly Sequence[] _triggered;
    private readonly List<Started> _started = [];
    private readonly List<ShowCue> _cues = [];
    private readonly List<Actor> _actors = [];
    private readonly HashSet<int> _split = [];

    /// <param name="only">Only a part of the main sequence, for a preview: the first effect and how many.</param>
    /// <param name="silent">Sounds that are not played in this show: nobody waits for them either.</param>
    public SlideRun(SlideTiming timing, IEffectStage stage, (int First, int? Count)? only = null, IReadOnlySet<int>? silent = null)
    {
        _stage = stage;
        var effects = timing.Effects;
        if (only is var (first, count)) effects = [.. effects.Skip(first).Take(count ?? int.MaxValue)];
        _main = new Sequence(0, StepsOf(effects));
        _triggered = only is null ? [.. timing.Triggered.Select(t => new Sequence(t.Trigger, StepsOf(t.Effects))).Where(static s => s.Steps.Length > 0)] : [];
        MakeActors([.. _main.Steps.Concat(_triggered.SelectMany(static t => t.Steps)).SelectMany(static s => s.Effects).Select(static e => e.Plan)]);

        Step[] StepsOf(ImmutableArray<AnimationEffect> list)
        {
            // a chart that comes series by series comes as a whole with the first one and goes with the last one
            var elements = new HashSet<int>();
            var made = new List<Step>();
            List<(EffectPlan, double)>? now = null;
            var click = false;
            double from = 0, end = 0;
            var last = list.Where(static e => e.Target.IsElement && e.Class == EffectClass.Exit).GroupBy(static e => e.Target.Shape).ToDictionary(static g => g.Key, static g => g.Last());
            foreach (var e in list)
            {
                if (now is null || e.Start == EffectStart.OnClick)
                {
                    if (now is not null) made.Add(new Step(click, [.. now]));
                    now = [];
                    click = e.Start == EffectStart.OnClick;
                    from = end = 0;
                }
                else if (e.Start == EffectStart.AfterPrevious) from = end;
                var playable = _stage.Has(e.Target.Shape) && (!e.Target.IsElement || (e.Class == EffectClass.Exit ? ReferenceEquals(last[e.Target.Shape], e) : elements.Add(e.Target.Shape)));
                if (!playable || (silent?.Contains(e.Target.Shape) == true && e.Behaviors.All(static b => b is CommandBehavior))) continue;
                if (IsInTwo(e))
                {
                    // first the box as a whole, then - "after previous", with the same delay once more - the letters. What comes "with previous" next comes with the letters
                    Add(At(e, new EffectTarget(e.Target.Shape) { ShapeOnly = true }) with { Iteration = null });
                    from = end;
                    Add(At(e, new EffectTarget(e.Target.Shape, 0, Math.Max(0, _stage.ParagraphsOf(e.Target.Shape) - 1))) with { SoundRelId = null });
                }
                else Add(e.Target.IsElement ? At(e, new EffectTarget(e.Target.Shape)) : e);
            }
            if (now is not null) made.Add(new Step(click, [.. now]));
            return [.. made];

            void Add(AnimationEffect e)
            {
                var plan = new EffectPlan(e, _stage);
                now!.Add((plan, from + e.Delay));
                end = Math.Max(end, from + e.Delay + plan.Length);
            }
        }

        static AnimationEffect At(AnimationEffect e, EffectTarget target) => e with { Target = target, Behaviors = [.. e.Behaviors.Select(b => b with { Target = target })] };
    }

    /// <summary>
    /// An effect by letter or word on a shape with a fill or a line is played as two, coming and going, whatever p:bldP says about the
    /// background (seen in films PowerPoint made). Without anything to see behind the letters there are only the letters. Emphasis that is
    /// said to be for the text alone begins with the letters at once.
    /// </summary>
    private bool IsInTwo(AnimationEffect e) =>
        e is { Iteration: { } by, Target: { IsText: false, ShapeOnly: false, IsElement: false } } && !(e.TextOnly && e.Class == EffectClass.Emphasis) && _stage.HasBody(e.Target.Shape) && _stage.PartsOf(e.Target, by.Kind).Count > 0;

    // ───────────── parts of the slide ─────────────

    private void MakeActors(IReadOnlyList<EffectPlan> plans)
    {
        foreach (var of in plans.GroupBy(static p => p.Target.Shape))
        {
            var whole = new Actor(new EffectTarget(of.Key));
            _actors.Add(whole);
            var texts = of.Where(static p => p.Target.IsText).Select(static p => p.Target).Distinct().ToList();
            if (texts.Count > 0 || of.Any(static p => p.Target.ShapeOnly))
            {
                _split.Add(of.Key);
                _actors.Add(new Actor(new EffectTarget(of.Key) { ShapeOnly = true }));
                // where one effect moves three paragraphs and another one only the second, each stretch between their ends is a part of its own
                var count = _stage.ParagraphsOf(of.Key);
                var cuts = new SortedSet<int> { 0, count };
                foreach (var t in texts)
                {
                    cuts.Add(Math.Clamp(t.FirstParagraph, 0, count));
                    cuts.Add(Math.Clamp(t.LastParagraph + 1, 0, count));
                }
                var list = cuts.ToList();
                for (var i = 0; i + 1 < list.Count; i++) _actors.Add(new Actor(new EffectTarget(of.Key, list[i], list[i + 1] - 1)));
            }
        }
        foreach (var a in _actors) a.Hidden = !IsHolder(a) && plans.Where(p => Moves(p.Target, a.Target) || Holds(p.Target, a.Target)).Select(static p => p.Shows).FirstOrDefault(static s => s is not null) == true;
    }

    /// <summary>A shape whose body and paragraphs move for themselves. Whether they are seen is up to each of them: one that went as a whole can come back in parts.</summary>
    private bool IsHolder(Actor a) => a.Target is { IsText: false, ShapeOnly: false } && _split.Contains(a.Target.Shape);

    /// <summary>The effect is on the whole shape the part belongs to.</summary>
    private static bool Holds(EffectTarget effect, EffectTarget part) => effect.Shape == part.Shape && effect is { IsText: false, ShapeOnly: false } && (part.IsText || part.ShapeOnly);

    private static bool Moves(EffectTarget effect, EffectTarget part)
    {
        if (effect.Shape != part.Shape) return false;
        if (effect.IsText) return part.IsText && part.FirstParagraph >= effect.FirstParagraph && part.LastParagraph <= effect.LastParagraph;
        return effect.ShapeOnly == part.ShapeOnly && !part.IsText;
    }

    /// <summary>Everything that moves at some time; a shape comes before its body and paragraphs.</summary>
    public IReadOnlyList<Actor> Actors => _actors;

    /// <summary>Its text moves for itself.</summary>
    public bool IsSplit(int shape) => _split.Contains(shape);

    // ───────────── steps ─────────────

    public int Steps => _main.Steps.Length;

    /// <summary>Steps that were started.</summary>
    public int Done => _main.Done;

    /// <summary>The first step does not wait for a click.</summary>
    private int Automatic => _main.Steps is [{ OnClick: false }, ..] ? 1 : 0;

    public bool AtEnd => Done >= Steps;

    /// <summary>The slide is there: what starts by itself starts.</summary>
    public void Begin(double now)
    {
        if (Done == 0 && Automatic > 0) Start(_main, now);
    }

    /// <summary>Goes on by one click. What still runs is finished at once, as in PowerPoint. False = there is nothing left.</summary>
    public bool Next(double now)
    {
        if (AtEnd) return false;
        Start(_main, now);
        return true;
    }

    /// <summary>Back to before the last click. False = the slide is at its beginning.</summary>
    public bool Back(double now)
    {
        if (Done <= Automatic) return false;
        _main.Done--;
        foreach (var gone in _started.Where(s => s.Of == _main && s.Step == _main.Done)) Undo(gone);
        _started.RemoveAll(s => s.Of == _main && s.Step == _main.Done);
        foreach (var s in _started)
            if (s.Of == _main && s.Step == _main.Done - 1) s.Next = double.PositiveInfinity;
        Finish(now);
        return true;

        void Undo(Started s)
        {
            foreach (var c in s.Plan.Effect.Behaviors.OfType<CommandBehavior>())
                if (c.Command.StartsWith("play", StringComparison.Ordinal)) _cues.Add(new ShowCue(c.Target.Shape, "stop"));
        }
    }

    /// <summary>As if everything had been clicked through: a slide one comes back to.</summary>
    public void ToEnd(double now) => To(Steps, now);

    /// <summary>As if so many steps had been clicked through.</summary>
    public void To(int steps, double now)
    {
        Reset();
        while (Done < Math.Min(steps, Steps)) Start(_main, now);
        Finish(now);
        // nobody wants to hear what was skipped
        foreach (var s in _started) s.CuesUntil = double.PositiveInfinity;
        _cues.Clear();
    }

    public void Reset()
    {
        _started.Clear();
        _cues.Clear();
        _main.Done = 0;
        foreach (var t in _triggered) t.Done = 0;
    }

    public bool HasTrigger(int shape) => _triggered.Any(t => t.Trigger == shape);

    /// <summary>A click on a shape that starts something. After its last step it begins again.</summary>
    public bool Trigger(int shape, double now)
    {
        var any = false;
        foreach (var t in _triggered)
        {
            if (t.Trigger != shape) continue;
            if (t.Done >= t.Steps.Length)
            {
                _started.RemoveAll(s => s.Of == t);
                t.Done = 0;
            }
            Start(t, now);
            any = true;
        }
        return any;
    }

    private void Start(Sequence q, double now)
    {
        foreach (var s in _started)
        {
            if (s.Of != q) continue;
            // the ones that were skipped are heard and set off all the same
            Cues(s, double.PositiveInfinity);
            s.Finished = true;
            if (double.IsInfinity(s.Next)) s.Next = now;
        }
        foreach (var (plan, at) in q.Steps[q.Done].Effects) _started.Add(new Started(plan, q, q.Done, now + at));
        q.Done++;
    }

    /// <summary>Everything that runs and has an end is at its end.</summary>
    public void Finish(double now)
    {
        foreach (var s in _started)
        {
            if (!s.Finished) Cues(s, double.PositiveInfinity);
            s.Finished = true;
        }
    }

    // ───────────── a moment ─────────────

    /// <summary>When everything that has an end is over; before now = nothing runs.</summary>
    public double EndsAt => _started.Where(static s => !s.Finished).Select(static s => s.At + s.Plan.Length).DefaultIfEmpty(double.NegativeInfinity).Max();

    /// <summary>Something looks different a moment later: pictures have to be made.</summary>
    public bool IsMoving(double now) => _started.Exists(s => s.Plan.HasPicture && now >= s.At && ((!s.Finished && now < s.At + s.Plan.Length) || (s.Plan.IsEndless && !IsStopped(s))));

    /// <summary>When the next effect of what was started begins or tells a film something, while nothing moves; infinity = there is none.</summary>
    public double WakesAt(double now)
    {
        var next = double.PositiveInfinity;
        foreach (var s in _started)
        {
            if (s.Finished) continue;
            if (s.At > now) next = Math.Min(next, s.At);
            foreach (var b in s.Plan.Effect.Behaviors)
                if (b is CommandBehavior && s.At + b.Delay > now) next = Math.Min(next, s.At + b.Delay);
        }
        return next;
    }

    private static bool IsStopped(Started s) => s.Plan.Effect.UntilNextClick && s.Finished;

    /// <summary>What has to be heard or played since the last time this was asked.</summary>
    public IReadOnlyList<ShowCue> TakeCues(double now)
    {
        foreach (var s in _started) Cues(s, now - s.At);
        if (_cues.Count == 0) return [];
        ShowCue[] due = [.. _cues];
        _cues.Clear();
        return due;
    }

    private void Cues(Started s, double time)
    {
        if (time <= s.CuesUntil || time < 0) return;
        var e = s.Plan.Effect;
        if (e.SoundRelId is { } sound && s.CuesUntil < 0) _cues.Add(new ShowCue(0, "sound", sound));
        foreach (var b in e.Behaviors)
            if (b is CommandBehavior c && c.Delay <= time && c.Delay > s.CuesUntil) _cues.Add(new ShowCue(c.Target.Shape, c.Command));
        s.CuesUntil = time;
    }

    /// <summary>Works out how all <see cref="Actors"/> look.</summary>
    public void Compute(double now)
    {
        foreach (var a in _actors)
        {
            var box = _stage.BoxOf(a.Target);
            var middle = new Point(box.X + box.Width / 2, box.Y + box.Height / 2);
            a.State.Reset(!a.Hidden, middle);
            a.Parts = [];
            var one = _started.FindIndex(s => s.Plan.Parts > 0 && Moves(s.Plan.Target, a.Target) && IsInParts(s, now));
            if (one >= 0) ComputeParts(a, _started[one], now, middle);
            foreach (var s in _started) Apply(a.State, a, s, now, -1);
            if (IsHolder(a)) a.State.Visible = true;
        }
    }

    private static void Apply(ActorState state, Actor a, Started s, double now, int part)
    {
        if (Moves(s.Plan.Target, a.Target)) Apply(state, s, now, part);
        else if (Holds(s.Plan.Target, a.Target))
        {
            // of what happens to the whole shape a part only takes whether it is seen; the rest is done to the shape around it
            var whole = new ActorState();
            whole.Reset(state.Visible, default);
            Apply(whole, s, now, -1);
            state.Visible = whole.Visible;
        }
    }

    /// <summary>Its letters look different from each other at this moment.</summary>
    private static bool IsInParts(Started s, double now) => now >= s.At && (s.Plan.IsEndless ? !IsStopped(s) : !s.Finished && now < s.At + s.Plan.Length);

    private void ComputeParts(Actor a, Started by, double now, Point middle)
    {
        var n = by.Plan.Parts;
        // the parts of a stretch of paragraphs inside of a longer target
        var skip = 0;
        if (a.Target.IsText && a.Target.FirstParagraph > by.Plan.Target.FirstParagraph) skip = _stage.PartsOf(by.Plan.Target with { LastParagraph = a.Target.FirstParagraph - 1 }, by.Plan.Effect.Iteration!.Kind).Count;
        var own = a.Target.IsText ? _stage.PartsOf(a.Target, by.Plan.Effect.Iteration!.Kind).Count : n;
        while (a.PartStates.Count < own) a.PartStates.Add(new ActorState());
        if (a.PartStates.Count > own) a.PartStates.RemoveRange(own, a.PartStates.Count - own);
        for (var i = 0; i < own; i++)
        {
            var state = a.PartStates[i];
            state.Reset(!a.Hidden, middle);
            foreach (var s in _started) Apply(state, a, s, now, s.Plan.Parts == n ? skip + i : -1);
        }
        a.Parts = a.PartStates;
        a.PartKind = by.Plan.Effect.Iteration!.Kind;
    }

    private static void Apply(ActorState state, Started s, double now, int part)
    {
        var plan = s.Plan;
        var time = now - s.At;
        if (s.Finished && (!plan.IsEndless || IsStopped(s))) time = double.PositiveInfinity;
        if (time < 0) return;
        plan.Apply(state, time, part);
        if (plan.Effect.After is not { } after || (double.IsFinite(time) && time < plan.Length)) return;
        if (after.OnNextClick && now < s.Next) return;
        if (after.Dim is null) state.Visible = false;
        else if (plan.Dim is { } dim) state.Looks.Add((dim, 1));
    }
}
