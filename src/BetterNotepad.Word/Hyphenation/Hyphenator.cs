using System.Collections.Concurrent;

namespace BetterNotepad.Word.Hyphenation;

/// <summary>
/// Finds the places where words of one language may be divided at the end of a line. The patterns of a language are read when a
/// document that hyphenates first asks for them and go when the last one that does is closed; safe to use from several threads.
/// </summary>
public sealed class Hyphenator
{
    /// <summary>Longer words are left whole.</summary>
    public const int Longest = 63;

    private const int Remembered = 20000;

    private static readonly Dictionary<string, WeakReference<Hyphenator>> Loaded = [];

    private readonly LiangPatterns _patterns;
    private readonly int _left, _right;
    private readonly ConcurrentDictionary<string, ulong> _known = new(StringComparer.Ordinal);
    private int _count;

    /// <param name="left">Least number of letters before a hyphen.</param>
    /// <param name="right">Least number of letters after it.</param>
    public Hyphenator(LiangPatterns patterns, int left = 2, int right = 2) => (_patterns, _left, _right) = (patterns, Math.Max(left, patterns.Left), Math.Max(right, patterns.Right));

    /// <summary>The one for a language ("pl-PL", "en-GB"…), null when there are no patterns for it. All kinds of English are divided alike, as in Word.</summary>
    public static Hyphenator? For(string? language)
    {
        var name = Is("pl") ? "pl" : Is("en") ? "en-us" : null;
        if (name is null) return null;
        lock (Loaded)
        {
            if (Loaded.TryGetValue(name, out var known) && known.TryGetTarget(out var h)) return h;
            h = new Hyphenator(LiangPatterns.Parse(Text(name + ".pat")!, Text(name + ".hyp"), Text(name + ".changes")));
            Loaded[name] = new WeakReference<Hyphenator>(h);
            return h;
        }

        bool Is(string code) => language is not null && language.StartsWith(code, StringComparison.OrdinalIgnoreCase) && (language.Length == code.Length || language[code.Length] is '-' or '_');

        static string? Text(string name)
        {
            using var stream = typeof(Hyphenator).Assembly.GetManifestResourceStream("hyph-" + name + ".txt");
            return stream is null ? null : new StreamReader(stream).ReadToEnd();
        }
    }

    /// <summary>Bit i = the word may be divided before its letter i.</summary>
    /// <param name="word">Letters only, accents in one character with their letter.</param>
    public ulong Breaks(ReadOnlySpan<char> word)
    {
        if (word.Length < _left + _right || word.Length > Longest) return 0;
        Span<char> lower = stackalloc char[word.Length];
        word.ToLowerInvariant(lower);
        var known = _known.GetAlternateLookup<ReadOnlySpan<char>>();
        if (known.TryGetValue(lower, out var breaks)) return breaks;
        breaks = Find(lower);
        if (Interlocked.Increment(ref _count) > Remembered)
        {
            _known.Clear();
            _count = 0;
        }
        known[lower] = breaks;
        return breaks;
    }

    private ulong Find(ReadOnlySpan<char> word)
    {
        if (!_patterns.TryException(word, out var breaks))
        {
            Span<byte> levels = stackalloc byte[word.Length];
            levels.Clear();
            _patterns.Raise(word, levels);
            for (var i = 1; i < word.Length; i++)
                if ((levels[i] & 1) != 0) breaks |= 1UL << i;
        }
        // every part has to hold a syllable
        ulong good = 0;
        int from = 0, last = 0;
        for (var i = _left; i <= word.Length - _right; i++)
        {
            if ((breaks >> i & 1) == 0 || !HasVowel(word[from..i])) continue;
            good |= 1UL << i;
            from = last = i;
        }
        if (last > 0 && !HasVowel(word[last..])) good &= ~(1UL << last);
        return good;
    }

    private static bool HasVowel(ReadOnlySpan<char> part) => part.ContainsAny("aeiouyąęóàáâãäåæèéêëìíîïòôõöøùúûüýÿœ");
}
