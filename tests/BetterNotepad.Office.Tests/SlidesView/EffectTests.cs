using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Timing;
using BetterNotepad.Slides.Wpf.View;
using DeckView = BetterNotepad.Slides.Wpf.View.SlidesView;

namespace BetterNotepad.Office.Tests.SlidesViews;

/// <summary>Transitions and animations made and changed through the ribbon's commands.</summary>
public sealed class EffectTests
{
    private static readonly string Two = Deck.Shape(2, 100, 100, 200, 100, text: "Pierwszy\nDrugi\nTrzeci") + Deck.Shape(3, 500, 250, 150, 120, text: "Inny");

    private static object? Value(SlidesHarness h, string id) => h.View.Commands.State(id).Value;

    [Fact]
    public void Every_transition_of_the_gallery_with_every_option() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two, Two]);
        Assert.Equal("none", Value(h, "slides.transition"));
        foreach (var t in h.View.Commands.Choices("slides.transition").Select(static c => (string)c.Value).Where(static v => v != "none"))
        {
            h.View.RunCommand("slides.transition", t);
            Assert.Equal(t, Value(h, "slides.transition"));
            foreach (var o in h.View.Commands.Choices("slides.transition.effect").Select(static c => (string)c.Value))
            {
                h.View.RunCommand("slides.transition.effect", o);
                Assert.Equal((t, o), (Value(h, "slides.transition"), Value(h, "slides.transition.effect")));
            }
        }
        // it is tried out at once, and an edit ends that
        Assert.True(h.View.IsPlaying);
        h.View.RunCommand("slides.transition.duration", 2.5);
        Assert.False(h.View.IsPlaying);
        Assert.Equal(2.5, Value(h, "slides.transition.duration"));
        h.View.RunCommand("slides.advance.after", 7.0);
        h.View.RunCommand("slides.advance.click", false);
        Assert.Equal((7000.0, false), (h.View.FrontSlide!.Transition!.After, h.View.FrontSlide.Transition.OnClick));
        h.View.RunCommand("slides.transition.all");
        Assert.All(h.Document.Slides, static s => Assert.Equal(7000, s.Transition!.After));
        h.Editor.Undo();
        Assert.Null(h.Document.Slides[1].Transition);
        h.View.RunCommand("slides.transition", "none");
        Assert.Equal("none", Value(h, "slides.transition"));
    });

    [Fact]
    public void Every_animation_of_the_gallery_with_every_option() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        h.View.Choose(3, false);
        Assert.Equal("none", Value(h, "slides.anim"));
        var unreadable = new List<string>();
        foreach (var a in h.View.Commands.Choices("slides.anim").Select(static c => (string)c.Value).Where(static v => v != "none"))
        {
            h.View.RunCommand("slides.anim", a);
            Assert.Equal(a, Value(h, "slides.anim"));
            // choosing another one replaces it
            Assert.Single(h.View.FrontSlide!.Timing.Effects);
            if (!h.View.Commands.State("slides.anim.effect").Enabled) continue;
            foreach (var o in h.View.Commands.Choices("slides.anim.effect").Select(static c => (string)c.Value))
            {
                h.View.RunCommand("slides.anim.effect", o);
                Assert.Equal(a, Value(h, "slides.anim"));
                if ((string?)Value(h, "slides.anim.effect") != o) unreadable.Add(a + " " + o);
            }
        }
        // the amount of a transparency is made but not shown as chosen
        Assert.All(unreadable, static u => Assert.StartsWith("emph.transparency", u));
        Assert.Empty(h.Notices);
        Assert.Null(h.Broken);
    });

    [Fact]
    public void Order_times_and_removal_with_undo() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two], options: new SlidesViewOptions { AutoPreview = false });
        AnimationEffect[] E() => [.. h.View.FrontSlide!.Timing.Effects];
        h.View.Side = SidePane.Animation;
        h.View.Choose(2, false);
        h.View.RunCommand("slides.anim", "in.fade");
        h.View.Choose(3, false);
        h.View.RunCommand("slides.anim", "in.fly");
        h.View.RunCommand("slides.anim.add", "emph.spin");
        Assert.Equal([2, 3, 3], E().Select(static e => e.Target.Shape));
        Assert.False(h.View.IsPlaying);

        h.View.ChooseEffect(2);
        h.View.RunCommand("slides.anim.start", "after");
        h.View.RunCommand("slides.anim.duration", 3.0);
        h.View.RunCommand("slides.anim.delay", 0.5);
        Assert.Equal((EffectStart.AfterPrevious, 3000.0, 500.0), (E()[2].Start, E()[2].Duration, E()[2].Delay));
        Assert.Equal([1, 2, 2], DeckView.ClicksOf(h.View.FrontSlide!.Timing));
        h.View.RunCommand("slides.anim.effect", "counterclockwise.half");
        Assert.Equal(-180, E()[2].Behaviors.OfType<RotateBehavior>().First().By);

        // to the front; what is chosen goes along
        h.View.RunCommand("slides.anim.earlier");
        h.View.RunCommand("slides.anim.earlier");
        Assert.Equal((EffectClass.Emphasis, 0), (E()[0].Class, h.View.ChosenEffect));
        Assert.False(h.View.Commands.State("slides.anim.earlier").Enabled);
        h.Settle();
        h.Save("side-animations-edit");
        h.View.RunCommand("slides.anim.remove");
        Assert.Equal(2, E().Length);
        h.Editor.Undo();
        Assert.Equal((3, EffectClass.Emphasis), (E().Length, E()[0].Class));
        while (h.Editor.Undo())
        {
        }
        Assert.Empty(E());
        while (h.Editor.Redo())
        {
        }
        Assert.Equal(2, E().Length);
    });

    [Fact]
    public void Text_comes_paragraph_by_paragraph() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        h.View.Choose(2, false);
        h.View.RunCommand("slides.anim", "in.fade");
        Assert.Equal("one", Value(h, "slides.anim.sequence"));
        h.View.RunCommand("slides.anim.sequence", "paragraph");
        Assert.Equal("paragraph", Value(h, "slides.anim.sequence"));
        // the shape has a fill: it comes first, then its three paragraphs
        Assert.Equal([1, 2, 3, 4], DeckView.ClicksOf(h.View.FrontSlide!.Timing).Distinct().Where(static c => c > 0));
        h.View.RunCommand("slides.anim.sequence", "all");
        Assert.Equal("all", Value(h, "slides.anim.sequence"));
        h.View.RunCommand("slides.anim.sequence", "one");
        Assert.Equal("one", Value(h, "slides.anim.sequence"));
        Assert.Single(h.View.FrontSlide!.Timing.Effects);
    });

    [Fact]
    public void The_painter_gives_an_object_the_animations_of_another() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        h.View.Choose(2, false);
        h.View.RunCommand("slides.anim", "in.wipe");
        h.View.RunCommand("slides.anim.delay", 1.0);
        h.View.RunCommand("slides.anim.painter");
        Assert.Equal(true, h.View.Commands.State("slides.anim.painter").Checked);
        h.Click(630, 350);
        Assert.Equal([2, 3], h.View.FrontSlide!.Timing.Effects.Select(static e => e.Target.Shape));
        Assert.Equal((22, 1000.0), (h.View.FrontSlide.Timing.Effects[1].Preset, h.View.FrontSlide.Timing.Effects[1].Delay));
        Assert.Equal(false, h.View.Commands.State("slides.anim.painter").Checked);
        // one step
        h.Editor.Undo();
        Assert.Single(h.View.FrontSlide!.Timing.Effects);
    });
}
