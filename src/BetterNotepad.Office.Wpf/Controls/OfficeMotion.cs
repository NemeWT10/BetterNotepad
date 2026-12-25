using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Animation;

namespace BetterNotepad.Office.Wpf.Controls;

/// <summary>The app's micro-interactions (same curves and timings as BetterNotepad.UI.Motion), gated by the Animations switch.</summary>
public static class OfficeMotion
{
    /// <summary>The app connects this to its Animations setting.</summary>
    public static Func<bool> Enabled { get; set; } = static () => SystemParameters.ClientAreaAnimation;

    public static readonly IEasingFunction EaseOut = Freeze(new CubicEase { EasingMode = EasingMode.EaseOut });
    public static readonly IEasingFunction EaseBack = Freeze(new BackEase { EasingMode = EasingMode.EaseOut, Amplitude = 0.35 });

    private static IEasingFunction Freeze(EasingFunctionBase e)
    {
        e.Freeze();
        return e;
    }

    internal static (ScaleTransform Scale, TranslateTransform Translate) Transforms(UIElement el)
    {
        if (el.RenderTransform is TransformGroup { IsFrozen: false, Children: [ScaleTransform s, TranslateTransform t] }) return (s, t);
        var scale = new ScaleTransform();
        var translate = new TranslateTransform();
        el.RenderTransform = new TransformGroup { Children = { scale, translate } };
        el.RenderTransformOrigin = new Point(0.5, 0.5);
        return (scale, translate);
    }

    /// <summary>Runs to <paramref name="to"/> and then lets go: the property keeps a plain value and nothing stays on the clock.</summary>
    internal static void To(DependencyObject target, DependencyProperty dp, double to, double ms, IEasingFunction? ease = null, double? from = null)
    {
        var animatable = (IAnimatable)target;
        var start = from ?? (double)target.GetValue(dp);
        target.SetValue(dp, to);
        if (!Enabled() || start == to)
        {
            animatable.BeginAnimation(dp, null);
            return;
        }
        animatable.BeginAnimation(dp, new DoubleAnimation(start, to, TimeSpan.FromMilliseconds(ms)) { EasingFunction = ease ?? EaseOut, FillBehavior = FillBehavior.Stop });
    }

    /// <summary>Popup / panel: fade, small rise, spring scale.</summary>
    internal static void Appear(UIElement el, double rise = -8, double fromScale = 0.97, double ms = 220)
    {
        el.Opacity = 1;
        if (!Enabled()) return;
        var (s, t) = Transforms(el);
        To(el, UIElement.OpacityProperty, 1, ms * 0.7, EaseOut, 0);
        To(t, TranslateTransform.YProperty, 0, ms, EaseBack, rise);
        To(s, ScaleTransform.ScaleXProperty, 1, ms, EaseBack, fromScale);
        To(s, ScaleTransform.ScaleYProperty, 1, ms, EaseBack, fromScale);
    }

    /// <summary>Content of a tab: fade and a short glide from the side the new tab lies on.</summary>
    internal static void Glide(UIElement el, double fromX, double ms = 200)
    {
        el.Opacity = 1;
        if (!Enabled()) return;
        var (_, t) = Transforms(el);
        To(el, UIElement.OpacityProperty, 1, ms * 0.8, EaseOut, 0);
        To(t, TranslateTransform.XProperty, 0, ms, EaseOut, fromX);
    }

    /// <summary>1 → peak → a touch below → 1: the answer to a hover (small peak) or to switching something on. Ends at exactly 1, so lines stay sharp at rest.</summary>
    internal static void Pop(ScaleTransform s, double peak, double ms)
    {
        if (!Enabled()) return;
        foreach (var dp in new[] { ScaleTransform.ScaleXProperty, ScaleTransform.ScaleYProperty })
        {
            var a = new DoubleAnimationUsingKeyFrames { FillBehavior = FillBehavior.Stop };
            a.KeyFrames.Add(new EasingDoubleKeyFrame(peak, KeyTime.FromTimeSpan(TimeSpan.FromMilliseconds(ms * 0.35)), EaseOut));
            a.KeyFrames.Add(new EasingDoubleKeyFrame(1 - (peak - 1) * 0.25, KeyTime.FromTimeSpan(TimeSpan.FromMilliseconds(ms * 0.7)), EaseOut));
            a.KeyFrames.Add(new EasingDoubleKeyFrame(1, KeyTime.FromTimeSpan(TimeSpan.FromMilliseconds(ms)), EaseOut));
            s.BeginAnimation(dp, a);
        }
    }
}
