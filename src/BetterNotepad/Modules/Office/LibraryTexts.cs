using BetterNotepad.Core;
using BetterNotepad.Core.Localization;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Fonts;
using BetterNotepad.UI;

namespace BetterNotepad.Modules.Office;

/// <summary>
/// Connects the Office libraries to the app: their texts (each library brings its own PL / EN table) join the app's when the first
/// Office tab needs them, and their animations follow the app's switch.
/// </summary>
internal static class LibraryTexts
{
    private static readonly HashSet<object> Known = new(ReferenceEqualityComparer.Instance);
    private static readonly Lock Gate = new();

    /// <summary>Adds a library's table once. Any thread: the first caller is usually the one that reads the first file.</summary>
    public static void Add(IReadOnlyDictionary<string, (string Pl, string En)> table)
    {
        lock (Gate)
        {
            if (Known.Contains(table)) return;
            if (Known.Count == 0)
            {
                OfficeMotion.Enabled = static () => Motion.I.Enabled;
                if (!AppEnv.TestMode) FontCatalog.Extra = FontLibrary.DownloadedNames; // read when a font list opens; a test never looks into the user's folder
            }
            Loc.RegisterLate(table);
            Known.Add(table);
        }
    }

    /// <summary>The text in the interface language, null for a key nobody has (the library then uses its fallback).</summary>
    public static string? Of(string key) => Loc.AllEntries.TryGetValue(key, out var t) ? Loc.I.IsPolish ? t.Pl : t.En : null;
}
