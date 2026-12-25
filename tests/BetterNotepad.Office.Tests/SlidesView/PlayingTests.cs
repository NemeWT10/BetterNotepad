using System.Windows.Input;
using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Timing;
using BetterNotepad.Slides.Wpf.View;
using BetterNotepad.Slides.Wpf.View.Panels;
using DeckView = BetterNotepad.Slides.Wpf.View.SlidesView;

namespace BetterNotepad.Office.Tests.SlidesViews;

/// <summary>Transitions and animations tried out on the canvas, and the list of them.</summary>
public sealed class PlayingTests
{
    [Fact]
    public void Animations_are_listed_numbered_and_chosen() => SlidesHarness.Run(() =>
    {
        if (SlidesHarness.Corpus("15") is not { } file) return;
        using var h = SlidesHarness.Open(file);
        h.View.Side = SidePane.Animation;
        var seen = 0;
        for (var i = 0; i < h.Document.Slides.Length; i++)
        {
            h.View.GoToSlide(i);
            h.Settle();
            var effects = h.View.FrontSlide!.Timing.Effects;
            var pane = Assert.IsType<AnimationPane>(h.View.SideContent);
            // one row for each, with a name: no key of a missing text among them
            Assert.Equal(effects.Length, pane.Names.Count);
            Assert.DoesNotContain(pane.Names, static n => n.StartsWith("anim.", StringComparison.Ordinal) || n.StartsWith(':'));
            Assert.Equal(effects.Length, DeckView.ClicksOf(h.View.FrontSlide.Timing).Count);
            if (effects.IsEmpty) continue;
            seen++;
            h.View.ChooseEffect(effects.Length - 1);
            Assert.Equal([effects[^1].Target.Shape], h.Selected);
            Assert.Equal(effects.Length - 1, h.View.ChosenEffect);
            if (seen == 1) h.Save("side-animations");
        }
        Assert.True(seen > 0);
        // another slide: nothing is chosen there
        h.View.GoToSlide(0);
        Assert.True(h.View.ChosenEffect < 0 || h.View.FrontSlide!.Timing.Effects.Length > 0);
    });

    [Fact]
    public void Numbers_count_the_clicks()
    {
        var target = new EffectTarget(2);
        AnimationEffect E(EffectStart s) => new() { Target = target, Class = EffectClass.Entrance, Preset = 10, Start = s, Duration = 500 };
        Assert.Equal([0, 0, 1, 1, 2], SlideTiming.StepsOf([E(EffectStart.WithPrevious), E(EffectStart.AfterPrevious), E(EffectStart.OnClick), E(EffectStart.WithPrevious), E(EffectStart.OnClick)])
            .Aggregate((List: new List<int>(), Click: 0), static (a, s) =>
            {
                if (s.OnClick) a.Click++;
                a.List.AddRange(Enumerable.Repeat(a.Click, s.Effects.Length));
                return a;
            }).List);
    }

    [Fact]
    public void A_preview_lies_over_the_slide_and_ends_with_Esc() => SlidesHarness.Run(() =>
    {
        if (SlidesHarness.Corpus("14") is not { } file) return;
        using var h = SlidesHarness.Open(file);
        var i = h.Document.Slides.ToList().FindIndex(static s => s.Transition is not null);
        h.View.GoToSlide(i);
        h.Settle();
        Assert.True(h.View.Commands.State("slides.transition.preview").Enabled);
        var before = h.Document;
        h.View.RunCommand("slides.transition.preview");
        Assert.True(h.View.IsPlaying);
        Assert.True(h.Key(Key.Escape));
        Assert.False(h.View.IsPlaying);
        // a click on the slide ends it as well, another slide too
        h.View.RunCommand("slides.transition.preview");
        h.Click(20, 20);
        Assert.False(h.View.IsPlaying);
        h.View.RunCommand("slides.transition.preview");
        h.View.GoToSlide(i == 0 ? 1 : 0);
        Assert.False(h.View.IsPlaying);
        Assert.Same(before, h.Document);
    });

    [Fact]
    public void Slides_without_effects_offer_no_preview() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Deck.Shape(2, 100, 100, 200, 100)]);
        Assert.False(h.View.Commands.State("slides.transition.preview").Enabled);
        Assert.False(h.View.Commands.State("slides.anim.preview").Enabled);
        h.View.Side = SidePane.Animation;
        Assert.Empty(Assert.IsType<AnimationPane>(h.View.SideContent).Names);
    });

    [Fact]
    public void Every_effect_of_PowerPoint_has_a_name_of_its_own()
    {
        var ribbon = SlidesEffects.Animations(new RibbonLabels(), none: false).Select(static c => SlidesEffects.Preset((string)c.Value)).ToHashSet();
        foreach (var e in EffectGallery.All)
            foreach (var polish in new[] { true, false })
            {
                var offered = ribbon.Any(p => p is { } x && x.Id == e.Preset && x.Class == (e.Class switch { EffectClass.Entrance => "entr", EffectClass.Exit => "exit", EffectClass.Emphasis => "emph", _ => "path" })) || e.Class is EffectClass.Entrance or EffectClass.Exit && e.Preset is 42 or 47;
                if (!offered) Assert.False(string.IsNullOrEmpty(EffectNames.Of(e.Class, e.Preset, polish)), $"{e.Class} {e.Preset} {e.Name}");
            }
        Assert.Equal(("Żaluzje", "Blinds", "Collapse", "Line up"), (EffectNames.Of(EffectClass.Entrance, 3, true), EffectNames.Of(EffectClass.Exit, 3, false), EffectNames.Of(EffectClass.Exit, 17, false), EffectNames.Of(EffectClass.Motion, 64, false)));
        Assert.Null(EffectNames.Of(EffectClass.Motion, 0, false));
    }
}
