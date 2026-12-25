using System.Runtime.InteropServices;
using BetterNotepad.Core;

namespace BetterNotepad.Modules.Office;

/// <summary>
/// The spell checker built into Windows (8 and later) behind Word and Excel tabs. The languages are those the user has in Windows; a word
/// added goes into the user's own Windows dictionary, "ignore" lasts until the app closes. The objects may be used from any
/// thread; the view calls one at a time.
/// </summary>
internal sealed class WindowsSpelling
{
    private static readonly Lazy<ISpellCheckerFactory?> Factory = new(static () =>
    {
        try
        {
            return Type.GetTypeFromCLSID(new Guid("7AB36653-1796-484B-BDFA-E74F1DB7C1DC")) is { } t ? (ISpellCheckerFactory?)Activator.CreateInstance(t) : null;
        }
        catch (Exception ex) when (ex is COMException or InvalidCastException or NotSupportedException)
        {
            Log.Warn("spelling: not available: " + ex.Message);
            return null;
        }
    });

    private readonly Dictionary<string, ISpellChecker?> _checkers = new(StringComparer.OrdinalIgnoreCase);
    private readonly Lock _lock = new();

    /// <summary>null = this Windows has no spell checker.</summary>
    public static WindowsSpelling? Create() => Factory.Value is null ? null : new WindowsSpelling();

    private ISpellChecker? For(string language)
    {
        lock (_lock)
        {
            if (_checkers.TryGetValue(language, out var c)) return c;
            try
            {
                if (Factory.Value is { } f && f.IsSupported(language, out var ok) == 0 && ok != 0 && f.CreateSpellChecker(language, out var made) == 0) c = made;
            }
            catch (COMException ex)
            {
                Log.Warn($"spelling: {language}: {ex.Message}");
            }
            return _checkers[language] = c;
        }
    }

    public bool Supports(string language) => For(language) is not null;

    public IReadOnlyList<(int Start, int Length)> Check(string text, string language)
    {
        if (text.Length == 0 || For(language) is not { } c || c.Check(text, out var errors) != 0) return [];
        var list = new List<(int Start, int Length)>();
        while (errors.Next(out var e) == 0 && e is not null)
        {
            e.GetStartIndex(out var start);
            e.GetLength(out var length);
            list.Add(((int)start, (int)length));
        }
        return list;
    }

    public IReadOnlyList<string> Suggest(string word, string language)
    {
        if (For(language) is not { } c || c.Suggest(word, out var words) != 0) return [];
        var list = new List<string>();
        var one = new string[1];
        while (list.Count < 8 && words.Next(1, one, IntPtr.Zero) == 0) list.Add(one[0]);
        return list;
    }

    /// <summary>A test instance never writes into the user's dictionary.</summary>
    public void AddToDictionary(string word, string language)
    {
        if (AppEnv.TestMode) Ignore(word, language);
        else For(language)?.Add(word);
    }

    public void Ignore(string word, string language) => For(language)?.Ignore(word);

    // ───────────── spellcheck.h ─────────────

    [ComImport, Guid("8E018A9D-2415-4677-BF08-794EA61F94BB"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface ISpellCheckerFactory
    {
        [PreserveSig] int GetSupportedLanguages(out System.Runtime.InteropServices.ComTypes.IEnumString languages);
        [PreserveSig] int IsSupported([MarshalAs(UnmanagedType.LPWStr)] string language, out int supported);
        [PreserveSig] int CreateSpellChecker([MarshalAs(UnmanagedType.LPWStr)] string language, out ISpellChecker checker);
    }

    [ComImport, Guid("B6FD0B71-E2BC-4653-8D05-F197E412770B"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface ISpellChecker
    {
        [PreserveSig] int GetLanguageTag([MarshalAs(UnmanagedType.LPWStr)] out string language);
        [PreserveSig] int Check([MarshalAs(UnmanagedType.LPWStr)] string text, out IEnumSpellingError errors);
        [PreserveSig] int Suggest([MarshalAs(UnmanagedType.LPWStr)] string word, out System.Runtime.InteropServices.ComTypes.IEnumString words);
        [PreserveSig] int Add([MarshalAs(UnmanagedType.LPWStr)] string word);
        [PreserveSig] int Ignore([MarshalAs(UnmanagedType.LPWStr)] string word);
    }

    [ComImport, Guid("803E3BD4-2828-4410-8290-418D1D73C762"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IEnumSpellingError
    {
        [PreserveSig] int Next(out ISpellingError? error);
    }

    [ComImport, Guid("B7C82D61-FBE8-4B47-9B27-6C0D2E0DE0A3"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface ISpellingError
    {
        [PreserveSig] int GetStartIndex(out uint value);
        [PreserveSig] int GetLength(out uint value);
    }
}
