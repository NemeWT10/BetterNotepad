using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Animation;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Office.Wpf.Viewing;

/// <summary>How bars and cards of the view come in: a short fade with a small rise. Follows the app's Animations switch.</summary>
internal static class ViewMotion
{
    public static void Appear(UIElement el, double rise = 8, double ms = 200)
    {
        if (!OfficeMotion.Enabled() || !el.IsVisible) return;
        var move = new TranslateTransform();
        el.RenderTransform = move;
        // both end at the plain value and leave nothing on the clock
        el.BeginAnimation(UIElement.OpacityProperty, new DoubleAnimation(0, 1, TimeSpan.FromMilliseconds(ms * 0.7)) { EasingFunction = OfficeMotion.EaseOut, FillBehavior = FillBehavior.Stop });
        move.BeginAnimation(TranslateTransform.YProperty, new DoubleAnimation(rise, 0, TimeSpan.FromMilliseconds(ms)) { EasingFunction = OfficeMotion.EaseBack, FillBehavior = FillBehavior.Stop });
    }
}
