using System.Globalization;

namespace BetterNotepad.Office.Wpf.Viewing;

/// <summary>Texts of a document view and how its language counts and writes numbers. Each kind of view has its own table with its own prefix.</summary>
public abstract class ViewLabels(string prefix, Func<string, string?> text)
{
    /// <summary>Key ("wordview.find.placeholder") → text; null = not known. The app connects it to its PL / EN resources.</summary>
    public Func<string, string?> Text { get; init; } = text;

    /// <summary>For numbers, dates and measures.</summary>
    public CultureInfo Culture { get; init; } = CultureInfo.GetCultureInfo("en-US");

    /// <summary>Polish texts and typing habits: „ ” quotes, "Rysunek 1".</summary>
    public bool Polish { get; init; }

    /// <summary>Command id → shortcut for tooltips and menus, null = the usual one.</summary>
    public Func<string, string?>? Keys { get; init; }

    public string this[string id] => Text(prefix + id) ?? id;

    public string Format(string id, params object[] values) => string.Format(Culture, this[id], values);

    /// <summary>One of three forms by number: Polish has "1 wynik, 2 wyniki, 5 wyników", English uses the first and last.</summary>
    public string Count(string id, int n)
    {
        var form = n == 1 ? "1" : Polish && n % 10 is >= 2 and <= 4 && n % 100 is < 12 or > 14 ? "2" : "5";
        return string.Format(Culture, this[id + "." + form], n);
    }
}
