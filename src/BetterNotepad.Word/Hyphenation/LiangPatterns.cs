namespace BetterNotepad.Word.Hyphenation;

/// <summary>
/// Hyphenation patterns in the form TeX and Hunspell use (".ab3s": between a and b no opinion, before s a break of strength 3), kept
/// in one compact tree. Where several patterns speak about the same place the highest number wins; odd = a break, even = none.
/// </summary>
public sealed class LiangPatterns
{
    // children of a node stand next to each other, sorted by letter
    private readonly char[] _letter;
    private readonly int[] _first;
    private readonly ushort[] _children;
    /// <summary>Where the numbers of the pattern ending at a node begin in <see cref="_values"/>: first their count; 0 = no pattern ends here.</summary>
    private readonly int[] _value;
    private readonly byte[] _values;
    private readonly Dictionary<string, ulong> _exceptions;

    private LiangPatterns(char[] letter, int[] first, ushort[] children, int[] value, byte[] values, Dictionary<string, ulong> exceptions, int left, int right) =>
        (_letter, _first, _children, _value, _values, _exceptions, Left, Right) = (letter, first, children, value, values, exceptions, left, right);

    /// <summary>The least number of letters the text asks to leave before a hyphen, 0 = it does not say.</summary>
    public int Left { get; }

    /// <summary>The same for the letters after it.</summary>
    public int Right { get; }

    public int Count { get; private init; }

    /// <summary>
    /// Reads patterns: one or several per line, "%" and "#" begin comments. Lines of a Hunspell file that are no patterns (the encoding,
    /// LEFTHYPHENMIN…) and the commands of a TeX file (\patterns{…}, \hyphenation{…}) are understood.
    /// </summary>
    /// <param name="exceptions">Words with all their hyphens ("ta-ble"), which win over every pattern.</param>
    /// <param name="changes">Patterns to add, and with "-" before them patterns and exceptions to leave out.</param>
    public static LiangPatterns Parse(string text, string? exceptions = null, string? changes = null)
    {
        var list = new Dictionary<string, byte[]>(5000, StringComparer.Ordinal);
        var words = new Dictionary<string, ulong>(StringComparer.Ordinal);
        int left = 0, right = 0;
        var inWords = false;
        foreach (var raw in text.AsSpan().EnumerateLines())
        {
            var line = raw;
            if (line.IndexOfAny('%', '#') is >= 0 and var comment) line = line[..comment];
            line = line.Trim();
            if (line.IsEmpty) continue;
            if (Setting(line, "LEFTHYPHENMIN") is { } l) left = l;
            else if (Setting(line, "RIGHTHYPHENMIN") is { } r) right = r;
            else if (line.StartsWith("COMPOUND") || line.StartsWith("NOHYPHEN") || line.StartsWith("UTF-8") || line.StartsWith("ISO8859") || line.StartsWith("ISO-8859") || line.StartsWith("KOI8") || line.StartsWith("microsoft-")) continue;
            else if (line.StartsWith("NEXTLEVEL")) throw new FormatException("Hyphenation patterns of two levels are not supported.");
            else
                foreach (var range in line.SplitAny(' ', '\t', '{', '}'))
                {
                    var token = line[range];
                    if (token.IsEmpty) continue;
                    if (token[0] == '\\')
                    {
                        inWords = token is "\\hyphenation";
                        continue;
                    }
                    if (inWords) AddWord(words, token);
                    else AddPattern(list, token);
                }
        }
        foreach (var word in Tokens(exceptions)) AddWord(words, word);
        foreach (var token in Tokens(changes))
        {
            if (token[0] != '-') AddPattern(list, token);
            else if (!list.Remove(string.Concat(token[1..].Where(c => c is < '0' or > '9')))) words.Remove(token[1..]);
        }
        return Build(list, words, left, right);

        static IEnumerable<string> Tokens(string? text) =>
            text is null ? [] : text.Split('\n').SelectMany(line => (line.IndexOfAny(['%', '#']) is >= 0 and var comment ? line[..comment] : line).Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));

        static int? Setting(ReadOnlySpan<char> line, string name) =>
            line.StartsWith(name) && line.Length > name.Length && line[name.Length] == ' ' && int.TryParse(line[name.Length..], out var n) && n is >= 0 and < 20 ? n : null;
    }

    private static void AddPattern(Dictionary<string, byte[]> list, ReadOnlySpan<char> token)
    {
        // Hunspell can also change letters at a break ("s1z/s=s,1,1"): such a pattern counts without the change
        if (token.IndexOf('/') is >= 0 and var slash) token = token[..slash];
        Span<char> letters = stackalloc char[token.Length];
        var values = new byte[token.Length + 1];
        var n = 0;
        foreach (var c in token)
            if (c is >= '0' and <= '9') values[n] = (byte)(c - '0');
            else letters[n++] = char.ToLowerInvariant(c);
        if (n > 0) list[new string(letters[..n])] = values[..(n + 1)];
    }

    private static void AddWord(Dictionary<string, ulong> words, ReadOnlySpan<char> token)
    {
        Span<char> letters = stackalloc char[token.Length];
        var n = 0;
        ulong breaks = 0;
        foreach (var c in token)
            if (c != '-') letters[n++] = char.ToLowerInvariant(c);
            else if (n is > 0 and < 64) breaks |= 1UL << n;
        if (n > 0) words[new string(letters[..n])] = breaks;
    }

    private static LiangPatterns Build(Dictionary<string, byte[]> list, Dictionary<string, ulong> words, int left, int right)
    {
        var keys = list.Keys.ToArray();
        Array.Sort(keys, StringComparer.Ordinal);
        var letter = new List<char> { '\0' };
        var first = new List<int> { 0 };
        var children = new List<ushort> { 0 };
        var value = new List<int> { 0 };
        var values = new List<byte> { 0 };
        // level by level: the patterns from..to share their first depth letters
        var queue = new Queue<(int Node, int From, int To, int Depth)>();
        queue.Enqueue((0, 0, keys.Length, 0));
        while (queue.TryDequeue(out var q))
        {
            var i = q.From;
            if (i < q.To && keys[i].Length == q.Depth && q.Depth > 0)
            {
                value[q.Node] = values.Count;
                values.Add((byte)list[keys[i]].Length);
                values.AddRange(list[keys[i]]);
                i++;
            }
            first[q.Node] = letter.Count;
            ushort count = 0;
            while (i < q.To)
            {
                var c = keys[i][q.Depth];
                var to = i + 1;
                while (to < q.To && keys[to][q.Depth] == c) to++;
                queue.Enqueue((letter.Count, i, to, q.Depth + 1));
                letter.Add(c);
                first.Add(0);
                children.Add(0);
                value.Add(0);
                count++;
                i = to;
            }
            children[q.Node] = count;
        }
        return new LiangPatterns([.. letter], [.. first], [.. children], [.. value], [.. values], words, left, right) { Count = keys.Length };
    }

    /// <summary>The breaks of a word that is listed as an exception.</summary>
    internal bool TryException(ReadOnlySpan<char> word, out ulong breaks)
    {
        breaks = 0;
        return _exceptions.Count > 0 && _exceptions.GetAlternateLookup<ReadOnlySpan<char>>().TryGetValue(word, out breaks);
    }

    /// <summary>Raises the levels to what the patterns say about a word in small letters; levels[i] is the place before letter i.</summary>
    internal void Raise(ReadOnlySpan<char> word, Span<byte> levels)
    {
        // the word stands between two dots
        for (var start = -1; start < word.Length; start++)
        {
            var node = 0;
            for (var i = start; i <= word.Length; i++)
            {
                node = Child(node, i < 0 || i == word.Length ? '.' : word[i]);
                if (node == 0) break;
                if (_value[node] is var at && at == 0) continue;
                for (int k = 0, n = _values[at]; k < n; k++)
                    if (start + k is >= 0 and var place && place < word.Length && _values[at + 1 + k] is var v && v > levels[place]) levels[place] = v;
            }
        }
    }

    private int Child(int node, char c)
    {
        int lo = _first[node], hi = lo + _children[node] - 1;
        while (lo <= hi)
        {
            var mid = (lo + hi) / 2;
            if (_letter[mid] == c) return mid;
            if (_letter[mid] < c) lo = mid + 1;
            else hi = mid - 1;
        }
        return 0;
    }
}
