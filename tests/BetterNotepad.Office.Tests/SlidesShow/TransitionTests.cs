using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Slides.Timing;
using BetterNotepad.Slides.Wpf.Rendering;
using BetterNotepad.Slides.Wpf.Show.Engine;
using BetterNotepad.Slides.Wpf.Show.Stage;
using BetterNotepad.Slides.Wpf.Typesetting;

namespace BetterNotepad.Office.Tests.SlidesShow;

/// <summary>Every transition element PowerPoint writes, from a red slide to a blue one: it begins with the old slide, ends with the new one, and in between both are seen.</summary>
public sealed class TransitionTests
{
    private const int Width = 192, Height = 108;

    private static readonly Color Red = Color.FromRgb(255, 0, 0), Blue = Color.FromRgb(0, 0, 255);

    /// <summary>The share of the picture that is of the old slide, of the new one, and black.</summary>
    private static (double Old, double New, double Black) Count(Visual v)
    {
        var b = new System.Windows.Media.Imaging.RenderTargetBitmap(Width, Height, 96, 96, PixelFormats.Pbgra32);
        b.Render(v);
        var d = new byte[Width * Height * 4];
        b.CopyPixels(d, Width * 4, 0);
        double old = 0, fresh = 0, black = 0;
        for (var i = 0; i < d.Length; i += 4)
        {
            fresh += d[i] / 255.0;
            old += d[i + 2] / 255.0;
            if (d[i] < 8 && d[i + 1] < 8 && d[i + 2] < 8) black++;
        }
        return (old / (Width * Height), fresh / (Width * Height), black / (Width * Height));
    }

    [Fact]
    public void Every_transition_leads_from_one_slide_to_the_other() => ShowHarness.Run(() =>
    {
        var all = EffectFiles.Transitions();
        var known = 0;
        var (package, p) = Deck.Of(Deck.Shape(2, -10, -10, 980, 560, Deck.Red), Deck.Shape(2, -10, -10, 980, 560, Deck.Blue));
        using (package)
        {
            var renderer = new SlideRenderer(package, new TextLayouter());
            PreparedSlide a = PreparedSlide.Make(renderer, p, p.Slides[0], 0.2, false), b = PreparedSlide.Make(renderer, p, p.Slides[1], 0.2, false);
            foreach (var (value, xml) in all)
            {
                var t = EffectFiles.TransitionOf(xml);
                Assert.NotNull(t);
                Assert.Equal(2000, t.Duration);
                if (TransitionStage.Knows(t)) known++;
                SlideStage from = new(a, new SlideRun(SlideTiming.None, a)), to = new(b, new SlideRun(SlideTiming.None, b));
                from.Show(0);
                to.Show(0);
                var stage = new TransitionStage(from, to, t) { Pixel = 5 };
                var holder = new ContainerVisual { Transform = new ScaleTransform(0.2, 0.2), Children = { stage } };
                (double Old, double New, double Black) At(double share)
                {
                    stage.Show(share);
                    return Count(holder);
                }
                var name = value + " " + (t.Element ?? "");
                if (t.Kind != TransitionKind.Cut)
                {
                    var begin = At(0);
                    Assert.True(begin.Old > 0.98 && begin.New < 0.02, name + " begins with " + begin);
                    // what is pulled away to a corner is gone by then
                    var half = At(t.Kind == TransitionKind.Uncover && t.Direction?.Length == 2 ? 0.25 : 0.5);
                    // a box begins or is over then; behind fields that turn there is nothing, and a little beside slats
                    if (t.Kind == TransitionKind.Checkerboard) Assert.True(half.Old > 0.1 && half.New > 0.1 && half.Black is > 0.02 and < 0.5, name + " in the middle: " + half);
                    else if (t.Kind == TransitionKind.Blinds) Assert.True(half.Old > 0.1 && half.New > 0.1 && half.Black < 0.1, name + " in the middle: " + half);
                    else if (!t.ThroughBlack && t.Kind is not (TransitionKind.Flash or TransitionKind.Zoom)) Assert.True(half.Old > 0.02 && half.New > 0.1 && half.Black < 0.01, name + " in the middle: " + half);
                }
                var end = At(1);
                Assert.True(end.New > 0.995 && end.Old < 0.005, name + " ends with " + end);
                stage.Release();
                // nothing of it sticks to the slide
                Assert.Equal((1, null, null), (to.Content.Opacity, to.Content.Transform, to.Content.OpacityMask));
                Assert.Equal(new Visual[] { to.Backdrop, to.Content }, to.Root.Children.Cast<Visual>());
                Assert.Null(VisualTreeHelper.GetParent(to.Root));
            }
        }
        // the rest are the ones with depth and paper, and morph: a fade stands for them
        if (all.Count > 0) Assert.InRange(known, 60, all.Count - 40);
    });
}
