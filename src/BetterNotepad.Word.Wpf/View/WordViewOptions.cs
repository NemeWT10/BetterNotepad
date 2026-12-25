using System.Windows;
using BetterNotepad.Office.Wpf;

namespace BetterNotepad.Word.Wpf.View;

/// <summary>How a document is shown and how typing behaves; the app keeps these per user or per tab.</summary>
public sealed record WordViewOptions
{
    /// <summary>Everything can be read, selected and copied, nothing changed.</summary>
    public bool ReadOnly { get; init; }
    /// <summary>A small pinned window: only the pages.</summary>
    public bool Compact { get; init; }
    /// <summary>In dark themes the paper takes the theme's colors (on the screen only).</summary>
    public bool DarkPaper { get; init; }
    public bool Comments { get; init; } = true;
    public bool Ruler { get; init; } = true;
    public bool VerticalRuler { get; init; }
    /// <summary>¶, dots for spaces, arrows for tabs.</summary>
    public bool Marks { get; init; }
    public bool Navigation { get; init; }
    public bool Spelling { get; init; } = true;

    // smart typing
    /// <summary>"- " and "1. " at the start of a paragraph begin a list.</summary>
    public bool SmartLists { get; init; } = true;
    public bool SmartQuotes { get; init; } = true;
    /// <summary>Two hyphens between words become a dash.</summary>
    public bool SmartDashes { get; init; } = true;
    /// <summary>A web address followed by a space becomes a link.</summary>
    public bool SmartLinks { get; init; } = true;
    public bool CapitalizeSentences { get; init; }

    /// <summary>Photos larger than 300 dpi at the size they are shown are stored smaller when they are put in.</summary>
    public bool ShrinkPictures { get; init; }
}

/// <summary>A word the checker does not know: where it stands in the text it was given.</summary>
public readonly record struct SpellingError(int Start, int Length);

/// <summary>Spell checking supplied by the app (Windows has one built in). Called on a background thread, one call at a time.</summary>
public interface IWordSpelling
{
    /// <summary>Is there a dictionary for this language ("pl-PL")?</summary>
    bool Supports(string language);

    IReadOnlyList<SpellingError> Check(string text, string language);

    /// <summary>The language a sentence is really written in, when the one named in the document may be wrong: suggestions are asked in it.</summary>
    string LanguageOf(string sentence, string language) => language;

    IReadOnlyList<string> Suggest(string word, string language);

    void AddToDictionary(string word, string language);

    void Ignore(string word, string language);
}

/// <summary>What the view needs from the app around it. Everything has a harmless default, so the view also runs alone (samples, tests).</summary>
public sealed class WordViewServices
{
    public WordViewLabels Labels { get; init; } = new();

    /// <summary>Texts of the ribbon ("ribbon.word.bold") for the menus of the view; null = the built-in ones in the language of <see cref="Labels"/>.</summary>
    public Func<string, string?>? RibbonText { get; init; }

    /// <summary>Colors and fonts used last, shared with the ribbon.</summary>
    public Office.Wpf.Controls.RibbonMemory? Memory { get; init; }

    /// <summary>Drawings and equations; null = the library's own.</summary>
    public IDrawingFactory? Drawings { get; init; }
    public IMathFactory? Math { get; init; }

    public IWordSpelling? Spelling { get; init; }

    public Func<IDataObject?> GetClipboard { get; init; } = static () => null;
    public Action<IDataObject> SetClipboard { get; init; } = static _ => { };

    /// <summary>Opens a web or mail address the user clicked on (with Ctrl).</summary>
    public Action<string> OpenLink { get; init; } = static _ => { };

    /// <summary>A short message at the bottom of the window; true = a warning.</summary>
    public Action<string, bool> Notify { get; init; } = static (_, _) => { };

    /// <summary>A message with one button ("Undo"): text, button, what it does. Null = only the text is shown.</summary>
    public Action<string, string, Action>? Offer { get; init; }

    /// <summary>Lets the user choose picture files; empty = cancelled.</summary>
    public Func<IReadOnlyList<string>> PickPictures { get; init; } = static () => [];

    /// <summary>Opens the app's picture editor with a picture; the edited one as PNG or JPEG, null = nothing changed.</summary>
    public Func<byte[], Task<byte[]?>>? EditPicture { get; init; }

    /// <summary>Who writes comments, asked each time; "" = they stay unsigned.</summary>
    public Func<string> Author { get; init; } = static () => "";

    /// <summary>Called before a comment is begun or answered: the app may ask first how to sign it. False = the user gave up.</summary>
    public Func<Task<bool>> Sign { get; init; } = static () => Task.FromResult(true);

    public string Initials => string.Concat(Author().Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(static w => char.ToUpperInvariant(w[0])));

    /// <summary>The shortcut of an app command may have been changed: true = the view leaves this key to the app.</summary>
    public Func<System.Windows.Input.Key, System.Windows.Input.ModifierKeys, bool>? AppKey { get; init; }
}

/// <summary>What the status bar shows.</summary>
/// <param name="Page">1-based page of the caret, 0 = not known yet.</param>
/// <param name="Words">-1 = still counting.</param>
public sealed record WordViewStatus(int Page, int Pages, int Words, int SelectedWords, string? Language, double Zoom);

/// <summary>Which extra ribbon tabs belong to what is selected.</summary>
[Flags]
public enum WordContexts { None = 0, Table = 1, Picture = 2, Shape = 4, Chart = 8, Equation = 16, HeaderFooter = 32 }
