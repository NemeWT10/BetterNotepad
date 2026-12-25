using System.Globalization;
using BetterNotepad.Office.Wpf.Viewing;

namespace BetterNotepad.Slides.Wpf.View;

/// <summary>Texts of the view of a presentation. The app connects <see cref="ViewLabels.Text"/> to its PL / EN resources (<see cref="SlidesViewTexts.All"/>); English is the fallback.</summary>
public sealed class SlidesViewLabels() : ViewLabels(SlidesViewTexts.Prefix, static key => SlidesViewTexts.All.TryGetValue(key, out var t) ? t.En : null)
{
    /// <summary>The Polish texts built in, for samples and tests.</summary>
    public static SlidesViewLabels InPolish { get; } = new() { Text = static key => SlidesViewTexts.All.TryGetValue(key, out var t) ? t.Pl : null, Culture = CultureInfo.GetCultureInfo("pl-PL"), Polish = true };
}
