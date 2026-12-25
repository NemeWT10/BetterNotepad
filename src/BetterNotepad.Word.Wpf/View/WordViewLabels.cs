using System.Globalization;

namespace BetterNotepad.Word.Wpf.View;

/// <summary>Texts of the page view. The app connects <see cref="ViewLabels.Text"/> to its PL / EN resources (<see cref="WordViewTexts.All"/>); English is the fallback.</summary>
public sealed class WordViewLabels() : ViewLabels(WordViewTexts.Prefix, static key => WordViewTexts.All.TryGetValue(key, out var t) ? t.En : null)
{
    /// <summary>The Polish texts built in, for samples and tests.</summary>
    public static WordViewLabels InPolish { get; } = new() { Text = static key => WordViewTexts.All.TryGetValue(key, out var t) ? t.Pl : null, Culture = CultureInfo.GetCultureInfo("pl-PL"), Polish = true };
}
