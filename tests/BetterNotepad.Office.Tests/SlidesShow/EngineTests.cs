using System.Windows;
using BetterNotepad.Slides.Timing;
using BetterNotepad.Slides.Wpf.Show.Engine;
using static BetterNotepad.Office.Tests.SlidesShow.EffectFiles;

namespace BetterNotepad.Office.Tests.SlidesShow;

/// <summary>What an effect does at which time, with a clock given from outside; the effects are the ones PowerPoint writes.</summary>
public sealed class EngineTests
{
    private static ActorState At(SlideRun run, double now, Func<Actor, bool>? which = null)
    {
        run.Compute(now);
        return run.Actors.First(which ?? (static _ => true)).State;
    }

    // ───────────── formulas ─────────────

    [Theory]
    [InlineData("1+#ppt_h/2", 1.1), InlineData("0-#ppt_w/2", -0.2), InlineData("#ppt_w*sin(2.5*pi*$)", 0.4), InlineData("(6*min(max(#ppt_w*#ppt_h,.3),1)-7.4)/-.7*#ppt_h", 1.6), InlineData("-ppt_w", -0.8)]
    [InlineData("#ppt_x+-0.0500*(#ppt_x*0.9511+(1-#ppt_y)*0.3090)", 0.4685), InlineData("2/3*ppt_w", 0.53333), InlineData("2^3^2", 512), InlineData("-2^2", -4), InlineData("1e-2*.5", 0.005), InlineData(" ( ppt_x ) ", 0.25)]
    public void Formulas_are_computed(string text, double expected)
    {
        var v = new FormulaValues { BaseX = 0.5, BaseY = 0.5, BaseW = 0.4, BaseH = 0.2, X = 0.25, Y = 0.1, W = 0.8, H = 0.2, Value = 1 };
        Assert.Equal(expected, Formula.Parse(text)!.Compute(v), 4);
    }

    [Theory, InlineData(""), InlineData("ppt_q"), InlineData("1+"), InlineData("(1"), InlineData("Times New Roman"), InlineData("sin 3"), InlineData("max(1,)")]
    public void Whatever_is_no_formula_is_left_out(string text) => Assert.Null(Formula.Parse(text));

    [Fact]
    public void Time_gets_faster_slower_and_bends()
    {
        Assert.Equal((0, 1), (Pace.Smooth(0, 0.3, 0.3), Pace.Smooth(1, 0.3, 0.3)));
        Assert.Equal(0.5, Pace.Smooth(0.5, 0.3, 0.3), 9);
        Assert.True(Pace.Smooth(0.1, 0.3, 0) < 0.1 && Pace.Smooth(0.9, 0, 0.3) > 0.9);
        for (var i = 1; i <= 100; i++) Assert.True(Pace.Smooth(i / 100.0, 0.7, 0.6) > Pace.Smooth((i - 1) / 100.0, 0.7, 0.6));
        Assert.Equal(0.25, Pace.Bend(0.1, [(0, 0), (.2, .5), (.8, .5), (1, 0)]), 9);
        Assert.Equal(0.5, Pace.Bend(0.5, [(0, 0), (.2, .5), (.8, .5), (1, 0)]), 9);
    }

    [Fact]
    public void A_path_is_walked_at_an_even_speed()
    {
        var p = MotionPath.Parse("M 0 0 L 0.1 0 L 0.4 0 E")!;
        Assert.Equal(0.2, p.At(0.5).X, 9);
        var round = MotionPath.Parse("M 0,0 C 0.069 0 0.125 0.056 0.125 0.125 c 0 0.069 -0.056 0.125 -0.125 0.125 Z")!;
        Assert.Equal(default, round.At(1));
        Assert.Equal(new Point(0, 0.25), round.Points[^2]);
        Assert.Null(MotionPath.Parse("nonsense"));
    }

    // ───────────── every effect PowerPoint has ─────────────

    /// <summary>Attributes this app knows and leaves out: a filled shape is filled anyway, letters keep their font.</summary>
    private static readonly HashSet<string> LeftOut = ["fill.type", "style.fontFamily"];

    [Theory, MemberData(nameof(Animations), MemberType = typeof(EffectFiles))]
    public void Every_effect_begins_and_ends_as_it_should(string name)
    {
        if (name.Length == 0) return;
        var timing = Animation(name);
        Assert.True(timing.IsReadable);
        var effects = timing.Effects.Concat(timing.Triggered.SelectMany(static t => t.Effects)).ToList();
        Assert.NotEmpty(effects);
        foreach (var e in effects)
        {
            foreach (var a in e.Behaviors.OfType<AnimateBehavior>())
            {
                if (LeftOut.Contains(a.Attribute) || a.Discrete) continue;
                foreach (var text in a.Keys.SelectMany(static k => new[] { k.Value, k.Formula }).Concat([a.From, a.To, a.By]).Where(static t => !string.IsNullOrEmpty(t))) Assert.True(Formula.Parse(text) is not null, text);
            }
            foreach (var m in e.Behaviors.OfType<MotionBehavior>()) Assert.NotNull(MotionPath.Parse(m.Path));
        }

        var stage = new FakeStage();
        var run = new SlideRun(timing, stage);
        var first = effects[0];
        var trigger = timing.Effects.IsEmpty ? timing.Triggered[0].Trigger : 0;
        // by letter on a filled box: the box is a part of its own
        var inTwo = first.Iteration is not null && !first.Target.IsText && run.IsSplit(first.Target.Shape);
        bool On(Actor a) => a.Target.Shape == first.Target.Shape && (first.Target.IsText ? a.Target.FirstParagraph == first.Target.FirstParagraph : a.Target.ShapeOnly == (first.Target.ShapeOnly || inTwo) && !a.Target.IsText);
        var before = At(run, 0, On);
        Assert.Equal(first.Class != EffectClass.Entrance, before.Visible);

        if (trigger > 0) Assert.True(run.Trigger(trigger, 1000));
        else
        {
            run.Begin(1000);
            if (run.Done == 0) Assert.True(run.Next(1000));
        }
        // in between everything stays computable, and something is different from how it was laid out
        var length = run.EndsAt - 1000;
        var moved = false;
        for (var i = 0; i <= 40; i++)
        {
            var s = At(run, 1000 + length * i / 40, On);
            var m = s.Move(stage.Size, 0);
            Assert.True(double.IsFinite(m.M11 + m.M12 + m.M21 + m.M22 + m.OffsetX + m.OffsetY));
            Assert.InRange(s.Opacity, 0, 1);
            moved |= !s.IsPlain || run.Actors.Any(static a => a.Parts.Any(static p => !p.IsPlain));
            foreach (var a in run.Actors.SelectMany(static a => a.Parts)) Assert.True(double.IsFinite(a.X + a.Y + a.W + a.H + a.Turn));
        }
        Assert.True(moved || first.Class == EffectClass.Entrance && length <= 1 || name is "anim.changeFont" or "anim.flashOnce");

        while (!run.AtEnd) run.Next(1000 + length);
        var end = At(run, double.IsFinite(run.EndsAt) ? Math.Max(run.EndsAt, 1000 + length) + 1 : 1e9, On);
        if (name.Contains("rewind") || name == "anim.flashOnce") Assert.False(end.Visible);
        // these run through and out at the top
        else if (name == "anim.credits") Assert.Equal(-1, end.Y, 6);
        else if (name.Contains("after")) Assert.True(end.Visible != name.EndsWith("hide"));
        else if (name.EndsWith("paragraph-exit")) Assert.False(end.Visible);
        else if (first.Class == EffectClass.Exit) Assert.False(end.Visible);
        else if (first.Class == EffectClass.Entrance)
        {
            Assert.True(end.Visible && end.Filters.Count == 0 && end.Opacity == 1);
            Assert.True(end.Move(stage.Size, 0) is var m && Math.Abs(m.M11 - 1) + Math.Abs(m.M12) + Math.Abs(m.M21) + Math.Abs(m.M22 - 1) + Math.Abs(m.OffsetX) + Math.Abs(m.OffsetY) < 1e-6, name + " ends somewhere else: " + m);
        }
        else Assert.True(end.Visible);
    }

    [Fact]
    public void The_way_into_the_slide()
    {
        if (Folder is null) return;
        // from the bottom: it begins under the lower edge and moves only upwards
        var run = new SlideRun(Animation("anim.fly.dir3"), new FakeStage());
        run.Next(0);
        var start = At(run, 0);
        Assert.Equal((0, 540 + 60 - 120), (start.X, Math.Round(start.Y * 540, 6)));
        Assert.Equal(240, At(run, 250).Y * 540, 6);

        // turned by a quarter and tiny, then straight and whole
        run = new SlideRun(Animation("anim.growAndTurn"), new FakeStage());
        run.Next(0);
        var half = At(run, 500);
        Assert.Equal((0.5, 0.5, 45, 0.5), (Math.Round(half.W, 9), Math.Round(half.H, 9), Math.Round(half.Angle, 9), Math.Round(half.Opacity, 9)));

        // from the left: the left edge first
        run = new SlideRun(Animation("anim.wipe.dir4"), new FakeStage());
        run.Next(0);
        Assert.Equal([("wipe(left)", true, 0.5)], At(run, 250).Filters);
    }

    [Fact]
    public void Emphasis_stays_or_goes_back()
    {
        if (Folder is null) return;
        Assert.Equal((1.5, 1.5), (End("anim.growShrink").ScaleX, End("anim.growShrink").ScaleY));
        Assert.Equal(360, End("anim.spin").Turn);
        Assert.Equal(0, End("anim.teeter").Turn, 9);
        Assert.Equal(1, End("anim.flashBulb").ScaleX, 9);
        Assert.Equal(1, End("anim.flashBulb").Opacity, 9);
        Assert.Equal(0.5, End("anim.transparency").Opacity);
        Assert.Equal(-90, End("option.emph.spin-90").Turn);
        Assert.Equal(new ColorChange(null, 0, -0.12549, -0.25098), Assert.Single(End("anim.darken").Looks).Change.Fill);
        Assert.True(Assert.Single(End("anim.boldReveal").Looks).Change.Bold);
        // a wave of color leaves the letters as they were
        Assert.Empty(End("anim.colorWave").Looks);

        static ActorState End(string name)
        {
            var run = new SlideRun(Animation(name), new FakeStage());
            run.Next(0);
            return At(run, 100000);
        }
    }

    [Fact]
    public void Letters_come_one_after_the_other()
    {
        if (Folder is null) return;
        var run = new SlideRun(Animation("option.text.by-letter"), new FakeStage { Filled = false });
        run.Next(0);
        run.Compute(100);
        var a = run.Actors[0];
        Assert.Equal(24, a.Parts.Count);
        Assert.Equal([0.2, 0.1, 0, 0], a.Parts.Take(4).Select(static p => p.Visible ? Math.Round(p.Opacity, 9) : 0));
        Assert.Equal(500 + 23 * 50, run.EndsAt);
        run.Compute(run.EndsAt);
        Assert.Empty(a.Parts);
        Assert.True(a.State.IsPlain);

        // the box has a fill: it comes first, without its text, and then the letters
        run = new SlideRun(Animation("option.text.by-letter"), new FakeStage());
        run.Next(0);
        Actor body = run.Actors.Single(static x => x.Target.ShapeOnly), text = run.Actors.Single(static x => x.Target.IsText);
        run.Compute(250);
        Assert.Equal((true, 0.5, false), (body.State.Visible, body.State.Opacity, text.State.Visible));
        run.Compute(600);
        Assert.Equal((true, 1), (body.State.Visible, body.State.Opacity));
        Assert.Equal([0.2, 0.1, 0, 0], text.Parts.Take(4).Select(static p => p.Visible ? Math.Round(p.Opacity, 9) : 0));
        Assert.Equal(500 + 500 + 23 * 50, run.EndsAt);
        run.Compute(run.EndsAt);
        Assert.True(body.State.IsPlain && text.State.IsPlain && text.Parts.Count == 0);
    }

    /// <summary>
    /// Six boxes with effects by letter or word (400 ms, half of it from one part to the next, after 300 ms), each followed by a mark that comes with it and one
    /// that comes after it. The times are those of a film PowerPoint made of the same slide, 33 ms from picture to picture.
    /// </summary>
    [Fact]
    public void Boxes_come_before_their_letters_and_go_before_them()
    {
        const string letters = "<p:iterate type=\"lt\"><p:tmPct val=\"50000\"/></p:iterate>", words = "<p:iterate type=\"wd\"><p:tmPct val=\"50000\"/></p:iterate>", back = "<p:iterate type=\"lt\" backwards=\"1\"><p:tmPct val=\"50000\"/></p:iterate>";
        (int Shape, string Do, string Kind, string By)[] boxes = [(2, FadeIn(2, 400), "entr", letters), (3, FadeIn(3, 400), "entr", words), (4, FadeIn(4, 400), "entr", letters), (5, Filter(5, "fade", 400, false), "exit", letters), (6, FadeIn(6, 400), "entr", back), (7, FadeIn(7, 400), "entr", letters)];
        // the third box is not said to have a background that takes part, which changes nothing; the last one has none
        var effects = boxes.SelectMany(static (b, i) => new[] { Effect(b.Do, i == 0 ? "withEffect" : "afterEffect", b.Kind, 10, 300, more: b.By), Effect(Appear(20 + 2 * i), "withEffect"), Effect(Appear(21 + 2 * i), "afterEffect") }).ToArray();
        var builds = string.Concat(boxes.Select(static b => $"<p:bldP spid=\"{b.Shape}\" grpId=\"0\"{(b.Shape == 4 ? "" : " animBg=\"1\"")}/>"));
        var run = new SlideRun(Timing(TimingXml("", effects).Replace("</p:timing>", $"<p:bldLst>{builds}</p:bldLst></p:timing>")), new SixLetters());
        run.Begin(0);
        double[] film = [1772, 1823, 1844, 1878, 1899, 1951, 1972, 2023, 2044, 2096, 2096, 2147];
        for (var i = 0; i < film.Length; i++)
        {
            // counted from the first mark
            var at = 700 + (film[i] - film[0]) * 33;
            Assert.False(At(run, at - 50, a => a.Target.Shape == 20 + i).Visible, $"mark {i} too early");
            Assert.True(At(run, at + 50, a => a.Target.Shape == 20 + i).Visible, $"mark {i} too late");
        }
    }

    /// <summary>Two words of three letters; one shape has no fill.</summary>
    private sealed class SixLetters : IEffectStage
    {
        private readonly FakeStage _all = new();
        public Size Size => _all.Size;
        public bool Has(int shape) => true;
        public int ParagraphsOf(int shape) => 1;
        public bool HasBody(int shape) => shape != 7;
        public Rect BoxOf(EffectTarget t) => _all.BoxOf(t);
        public IReadOnlyList<Rect> PartsOf(EffectTarget t, IterationKind kind) => [.. _all.PartsOf(t, IterationKind.Letter).Take(kind == IterationKind.Letter ? 6 : 3)];
        public BetterNotepad.Office.Drawing.Rgba? ColorOf(BetterNotepad.Office.Xml.XElem color) => null;
    }

    [Fact]
    public void What_went_as_a_whole_can_come_back_in_parts()
    {
        const string letters = "<p:iterate type=\"lt\"><p:tmPct val=\"50000\"/></p:iterate>";
        var run = new SlideRun(Timing(TimingXml("", Effect(Filter(2, "fade", 400, false), kind: "exit"), Effect(FadeIn(2, 400), more: letters), Effect(Filter(2, "fade", 400, false), kind: "exit"))), new FakeStage());
        Actor body = run.Actors.Single(static x => x.Target.ShapeOnly), text = run.Actors.Single(static x => x.Target.IsText), whole = run.Actors[0];
        bool Seen(Actor a, double now)
        {
            run.Compute(now);
            return whole.State.Visible && whole.State.Opacity > 0 && a.State.Visible;
        }
        Assert.True(Seen(body, 0) && Seen(text, 0));
        run.Next(0);
        Assert.True(!Seen(body, 1000) && !Seen(text, 1000));
        run.Next(1000);
        Assert.True(Seen(body, 1300) && !Seen(text, 1300));
        Assert.True(Seen(body, 20000) && Seen(text, 20000));
        run.Next(20000);
        Assert.True(!Seen(body, 21000) && !Seen(text, 21000));
        run.Back(22000);
        Assert.True(Seen(body, 22000) && Seen(text, 22000));
    }

    // ───────────── order ─────────────

    private static SlideTiming Three => Timing(TimingXml("", Effect(FadeIn(2, 500)), Effect(FadeIn(3, 400), "afterEffect", delay: 100), Effect(FadeIn(4, 300), "withEffect"), Effect(FadeIn(5, 200))));

    [Fact]
    public void With_and_after()
    {
        var run = new SlideRun(Three, new FakeStage());
        Assert.Equal(2, run.Steps);
        run.Next(1000);
        Assert.Equal(1000 + 500 + 100 + 400, run.EndsAt);
        double Seen(int shape, double now)
        {
            run.Compute(now);
            var s = run.Actors.First(a => a.Target.Shape == shape).State;
            return s.Visible ? s.Opacity : 0;
        }
        Assert.Equal(0.5, Seen(2, 1250));
        Assert.Equal(0, Seen(3, 1599));
        Assert.Equal(0.5, Seen(3, 1800), 9);
        // together with the one before means: counted from where that one was allowed to begin
        Assert.Equal(1.0 / 3, Seen(4, 1600), 9);
        Assert.Equal(0, Seen(5, 5000));
        Assert.True(run.IsMoving(1100));
        Assert.False(run.IsMoving(2100));

        // going on in the middle finishes what runs
        run.Reset();
        run.Next(0);
        run.Next(100);
        Assert.Equal((1, 1, 1), (Seen(2, 100), Seen(3, 100), Seen(4, 100)));
        Assert.Equal(0.5, Seen(5, 200));
        Assert.False(run.Next(300));

        // and back
        Assert.True(run.Back(400));
        Assert.Equal((1, 0), (Seen(2, 400), Seen(5, 400)));
        Assert.True(run.Back(500));
        Assert.Equal((0, 0), (Seen(2, 500), Seen(5, 500)));
        Assert.False(run.Back(600));
        run.ToEnd(700);
        Assert.Equal((1, 1), (Seen(2, 700), Seen(5, 700)));
        Assert.True(run.AtEnd);
    }

    [Fact]
    public void Effects_that_need_no_click_begin_with_the_slide()
    {
        var run = new SlideRun(Timing(TimingXml("", Effect(FadeIn(2, 500), "withEffect", delay: 1000), Effect(FadeIn(3, 400)))), new FakeStage());
        run.Begin(0);
        Assert.Equal(1, run.Done);
        // nothing to draw while it waits
        Assert.False(run.IsMoving(10));
        Assert.Equal(1000, run.WakesAt(10));
        Assert.True(run.IsMoving(1000));
        run.Next(5000);
        Assert.True(run.Back(6000));
        Assert.False(run.Back(6000));
    }

    [Fact]
    public void Repeats_until_the_next_click_or_the_end_of_the_slide()
    {
        const string turn = "<p:animRot by=\"21600000\"><p:cBhvr><p:cTn id=\"6\" dur=\"1000\" fill=\"hold\"/><p:tgtEl><p:spTgt spid=\"2\"/></p:tgtEl><p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>";
        const string untilClick = "<p:endCondLst><p:cond evt=\"onNext\" delay=\"0\"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:endCondLst>";
        var run = new SlideRun(Timing(TimingXml("", Effect(turn, kind: "emph", preset: 8, attributes: "repeatCount=\"indefinite\""), Effect(FadeIn(3, 100)))), new FakeStage());
        run.Next(0);
        run.Next(10000);
        Assert.True(run.IsMoving(20000));
        Assert.Equal(90, At(run, 20250).Turn, 6);

        run = new SlideRun(Timing(TimingXml("", Effect(turn, kind: "emph", preset: 8, attributes: "repeatCount=\"indefinite\"", more: untilClick), Effect(FadeIn(3, 100)))), new FakeStage());
        run.Next(0);
        Assert.True(run.IsMoving(9000));
        run.Next(10250);
        Assert.False(run.IsMoving(20000));
        Assert.Equal(360, At(run, 20250).Turn, 6);

        run = new SlideRun(Timing(TimingXml("", Effect(turn, kind: "emph", preset: 8, attributes: "repeatCount=\"3000\" autoRev=\"1\""))), new FakeStage());
        run.Next(0);
        Assert.Equal(6000, run.EndsAt);
        Assert.Equal(180, At(run, 3500).Turn, 6);
        Assert.Equal(0, At(run, 6000).Turn, 6);
    }

    [Fact]
    public void A_shape_starts_something()
    {
        var timing = Timing(TimingXml(Triggered(3, Effect(FadeIn(2, 100)), Effect(Appear(2, value: "hidden"), kind: "exit"))));
        var run = new SlideRun(timing, new FakeStage());
        Assert.True(run.HasTrigger(3) && !run.HasTrigger(2) && run.AtEnd);
        Assert.False(At(run, 0).Visible);
        Assert.True(run.Trigger(3, 0));
        Assert.True(At(run, 200).Visible);
        Assert.True(run.Trigger(3, 300));
        Assert.False(At(run, 400).Visible);
        Assert.True(run.Trigger(3, 500));
        Assert.True(At(run, 700).Visible);
        Assert.False(run.Trigger(4, 0));
    }

    [Fact]
    public void Paragraphs_move_for_themselves()
    {
        var run = new SlideRun(Timing(TimingXml("", Effect(FadeIn(2, 100, "<p:bg/>")), Effect(FadeIn(2, 100, Paragraphs(0, 0))), Effect(FadeIn(2, 100, Paragraphs(1, 2))), Effect(Appear(2, Paragraphs(2, 2), "hidden"), kind: "exit"))), new FakeStage());
        Assert.True(run.IsSplit(2));
        // the whole, its body, and three stretches, because the last effect takes one paragraph out of two
        Assert.Equal([(-1, -1, false), (-1, -1, true), (0, 0, false), (1, 1, false), (2, 2, false)], run.Actors.Select(static a => (a.Target.FirstParagraph, a.Target.LastParagraph, a.Target.ShapeOnly)));
        bool[] Seen(double now)
        {
            run.Compute(now);
            return [.. run.Actors.Select(static a => a.State.Visible)];
        }
        Assert.Equal([true, false, false, false, false], Seen(0));
        run.To(3, 0);
        Assert.Equal([true, true, true, true, true], Seen(0));
        run.Next(0);
        Assert.Equal([true, true, true, true, false], Seen(200));
    }

    [Fact]
    public void A_chart_comes_as_a_whole()
    {
        static string Series(int n) => $"<p:graphicEl><a:chart seriesIdx=\"{n}\" categoryIdx=\"-3\" bldStep=\"series\"/></p:graphicEl>";
        var run = new SlideRun(Timing(TimingXml("", Effect(FadeIn(2, 100, Series(0))), Effect(FadeIn(2, 100, Series(1))), Effect(FadeIn(2, 100, Series(2))))), new FakeStage());
        Assert.Equal(3, run.Steps);
        Assert.False(At(run, 0).Visible);
        run.Next(0);
        Assert.True(At(run, 200).IsPlain);
        run.Next(300);
        Assert.True(At(run, 310).IsPlain);
    }

    [Fact]
    public void Sounds_and_films_are_told_once()
    {
        const string sound = "<p:subTnLst><p:audio><p:cMediaNode><p:cTn display=\"0\" masterRel=\"sameClick\"/><p:tgtEl><p:sndTgt r:embed=\"rId7\" name=\"applause.wav\"/></p:tgtEl></p:cMediaNode></p:audio></p:subTnLst>";
        var with = Effect(FadeIn(2, 500)).Replace("</p:childTnLst></p:cTn></p:par>", "</p:childTnLst>" + sound + "</p:cTn></p:par>");
        var run = new SlideRun(Timing(TimingXml("", with, Effect(Command(4, "playFrom(0.0)"), kind: "mediacall", delay: 200))), new FakeStage());
        run.Next(0);
        Assert.Equal([new ShowCue(0, "sound", "rId7")], run.TakeCues(10));
        Assert.Empty(run.TakeCues(20));
        run.Next(1000);
        Assert.Empty(run.TakeCues(1100));
        Assert.Equal([new ShowCue(4, "playFrom(0.0)")], run.TakeCues(1201));
        run.Back(2000);
        Assert.Equal([new ShowCue(4, "stop")], run.TakeCues(2000));
        run.ToEnd(3000);
        Assert.Empty(run.TakeCues(4000));
    }
}
