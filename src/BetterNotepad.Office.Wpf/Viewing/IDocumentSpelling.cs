namespace BetterNotepad.Office.Wpf.Viewing;

/// <summary>A word the checker does not know: where it stands in the text it was given.</summary>
public readonly record struct Misspelling(int Start, int Length);

/// <summary>Spell checking supplied by the app (Windows has one built in). Called on a background thread, one call at a time.</summary>
public interface IDocumentSpelling
{
    /// <summary>Is there a dictionary for this language ("pl-PL")?</summary>
    bool Supports(string language);

    IReadOnlyList<Misspelling> Check(string text, string language);

    /// <summary>The language a sentence is really written in, when the one named in the document may be wrong: suggestions are asked in it.</summary>
    string LanguageOf(string sentence, string language) => language;

    IReadOnlyList<string> Suggest(string word, string language);

    void AddToDictionary(string word, string language);

    void Ignore(string word, string language);
}
