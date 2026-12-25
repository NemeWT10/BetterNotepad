namespace BetterNotepad.Modules.Office;

/// <summary>
/// People write Polish and English in one document and rarely tell Word which is which. So a word that the language of the text does not
/// know is still fine when it is right in Polish or in English. The dictionaries come in as functions, so that the rules can be tested
/// without those of Windows.
/// </summary>
internal static class SpellingRules
{
    private static readonly string[] Usual = ["pl-PL", "en-US"];

    /// <summary>Common English words that are no Polish ones: a sentence with one of them and with many words Polish does not know is English.</summary>
    private static readonly HashSet<string> English = new(StringComparer.OrdinalIgnoreCase)
    {
        "the", "of", "and", "is", "are", "were", "this", "that", "these", "those", "with", "for", "from", "it", "its", "you", "your", "they", "their", "there", "then", "than", "have", "has", "had",
        "will", "would", "can", "could", "should", "be", "been", "an", "at", "or", "if", "which", "what", "when", "who", "how", "every", "our", "his", "her", "she", "him", "but", "about",
        "into", "each",
    };

    public delegate IReadOnlyList<(int Start, int Length)> Checker(string text, string language);

    private static IEnumerable<string> Others(string language, Func<string, bool> supports) =>
        Usual.Where(o => !language.StartsWith(o[..2], StringComparison.OrdinalIgnoreCase) && supports(o));

    /// <summary>The words that neither the named language nor Polish nor English knows.</summary>
    public static IReadOnlyList<(int Start, int Length)> Check(string text, string language, Checker check, Func<string, bool> supports)
    {
        var errors = check(text, language);
        foreach (var other in Others(language, supports))
        {
            if (errors.Count == 0) break;
            var there = check(text, other); // once for the whole text: a foreign sentence has an error in every word
            errors = [.. errors.Where(e => there.Any(t => t.Start < e.Start + e.Length && e.Start < t.Start + t.Length))];
        }
        // many a Windows has no English dictionary: then nothing can be said about English sentences, and nothing is
        return errors.Count == 0 || supports("en-US") ? errors : [.. errors.Where(e => !IsForeign(text, e, errors))];
    }

    /// <summary>Where the sentence around a place begins and ends.</summary>
    private static (int From, int To) SentenceAt(string text, int from, int to)
    {
        const string ends = ".!?\n\v\f\r";
        while (from > 0 && !ends.Contains(text[from - 1])) from--;
        while (to < text.Length && !ends.Contains(text[to])) to++;
        return (from, to);
    }

    /// <summary>The sentence of an unknown word is English, or in some other language altogether: at least four words and most of them unknown.</summary>
    private static bool IsForeign(string text, (int Start, int Length) error, IReadOnlyList<(int Start, int Length)> errors)
    {
        var (from, to) = SentenceAt(text, error.Start, error.Start + error.Length);
        int words = 0, english = 0;
        for (var i = from; i < to; i++)
        {
            if (!char.IsLetter(text[i])) continue;
            var start = i;
            while (i < to && (char.IsLetter(text[i]) || text[i] is '\'' or '’')) i++;
            words++;
            if (English.Contains(text[start..i])) english++;
        }
        var unknown = errors.Count(e => e.Start >= from && e.Start < to);
        return english > 0 && unknown * 4 >= words || words >= 4 && unknown * 2 > words;
    }

    /// <summary>The language a sentence is written in, for suggestions: the one that knows most of its words; the named one when they are even.</summary>
    public static string LanguageOf(string sentence, string language, Checker check, Func<string, bool> supports)
    {
        var (best, unknown) = (language, supports(language) ? check(sentence, language).Count : int.MaxValue);
        foreach (var other in Others(language, supports))
            if (check(sentence, other).Count is var n && n < unknown) (best, unknown) = (other, n);
        return best;
    }
}
