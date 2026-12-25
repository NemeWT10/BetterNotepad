using System.Text.RegularExpressions;
using BetterNotepad.Modules.Office;

namespace BetterNotepad.Tests;

/// <summary>Polish and English in one document, with little dictionaries of our own.</summary>
public class SpellingRulesTests
{
    private static readonly Dictionary<string, string[]> Words = new(StringComparer.OrdinalIgnoreCase)
    {
        ["pl-PL"] = ["Raport", "jest", "gotowy", "do", "druku", "na"], ["en-US"] = ["The", "report", "is", "ready", "to", "print", "do"], ["de-DE"] = ["Der", "Bericht", "ist", "fertig"],
    };

    private static IReadOnlyList<(int Start, int Length)> Look(string text, string language) =>
        [.. Regex.Matches(text, @"\w+").Where(m => !Words[language].Contains(m.Value, StringComparer.OrdinalIgnoreCase)).Select(m => (m.Index, m.Length))];

    private static string Unknown(string text, string language, Func<string, bool>? supports = null) =>
        string.Join(' ', SpellingRules.Check(text, language, Look, supports ?? Words.ContainsKey).Select(e => text.Substring(e.Start, e.Length)));

    [Theory]
    [InlineData("The report is ready", "pl-PL", "")]
    [InlineData("Raport jest gotowy", "en-US", "")]
    [InlineData("The reprot is ready, raport jest gotowi", "pl-PL", "reprot gotowi")]
    [InlineData("Der Bericht ist ready", "de-DE", "")]
    [InlineData("Der Berict ist fertig", "de-DE", "Berict")]
    [InlineData("Der Bericht", "pl-PL", "Der Bericht")]
    public void A_word_right_in_Polish_or_English_is_fine(string text, string language, string unknown) => Assert.Equal(unknown, Unknown(text, language));

    /// <summary>A Windows with Polish alone: English sentences are left in peace, Polish ones are checked as ever.</summary>
    [Theory]
    [InlineData("The report is ready to print", "")]
    [InlineData("Der Bericht ist fertig", "")]
    [InlineData("Raprot jest gotowy do druku", "Raprot")]
    [InlineData("Raprot gotowi", "Raprot gotowi")]
    [InlineData("The report is ready. Raprot jest gotowy.", "Raprot")]
    [InlineData("Raport jest gotowy na of", "of")]
    public void Without_an_English_dictionary_English_sentences_are_not_marked(string text, string unknown) => Assert.Equal(unknown, Unknown(text, "pl-PL", static l => l == "pl-PL"));

    [Theory]
    [InlineData("The reprot is ready", "pl-PL", "en-US")]
    [InlineData("Raport jest gotowi", "en-US", "pl-PL")]
    [InlineData("Raport jest gotowi", "pl-PL", "pl-PL")]
    [InlineData("do", "pl-PL", "pl-PL")]
    [InlineData("do", "en-US", "en-US")]
    public void Suggestions_come_in_the_language_of_the_sentence(string sentence, string named, string language) =>
        Assert.Equal(language, SpellingRules.LanguageOf(sentence, named, Look, Words.ContainsKey));
}
