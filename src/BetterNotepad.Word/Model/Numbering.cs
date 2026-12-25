using System.Globalization;
using System.Text;

namespace BetterNotepad.Word.Model;

/// <summary>One level of a list.</summary>
public sealed record NumberLevel
{
    public int Index { get; init; }
    public int Start { get; init; } = 1;
    /// <summary>"decimal", "bullet", "lowerRoman"… (w:numFmt).</summary>
    public string Format { get; init; } = "decimal";
    /// <summary>"%1.%2." — or the bullet character.</summary>
    public string Text { get; init; } = "";
    public ParaAlign Align { get; init; } = ParaAlign.Left;
    /// <summary>What follows the number: "tab", "space", "nothing".</summary>
    public string Suffix { get; init; } = "tab";
    /// <summary>All higher levels shown as decimals (1.1 even when level 1 is roman).</summary>
    public bool Legal { get; init; }
    /// <summary>Starts again after this level (1-based); 0 = never; null = after any higher level.</summary>
    public int? Restart { get; init; }
    public string? ParagraphStyle { get; init; }
    public ParaProps Para { get; init; } = ParaProps.Empty;
    public RunProps Run { get; init; } = RunProps.Empty;
    public int? PictureBullet { get; init; }
    public string? Raw { get; init; }
}

public sealed record AbstractList(int Id, NumberLevel[] Levels, string? MultiLevel, string? StyleLink, string? NumStyleLink, string? Raw);

/// <summary>A list in use: which definition, and what it overrides per level.</summary>
public sealed record ListInstance(int Id, int AbstractId, IReadOnlyDictionary<int, int> StartOverrides, IReadOnlyDictionary<int, NumberLevel> LevelOverrides, string? Raw);

/// <summary>List definitions of a document (numbering.xml). Immutable.</summary>
public sealed class Numbering
{
    public static readonly Numbering Empty = new([], []);

    private readonly Dictionary<int, AbstractList> _abstract = [];
    private readonly Dictionary<int, ListInstance> _lists = [];

    public Numbering(IEnumerable<AbstractList> definitions, IEnumerable<ListInstance> lists)
    {
        foreach (var a in definitions) _abstract.TryAdd(a.Id, a);
        foreach (var l in lists) _lists.TryAdd(l.Id, l);
    }

    /// <summary>Pictures used as bullets (w:numPicBullet) by their id; relationship ids in them belong to <see cref="Part"/>.</summary>
    public IReadOnlyDictionary<int, DrawingObject> Pictures { get; init; } = new Dictionary<int, DrawingObject>();

    public string Part { get; init; } = "word/numbering.xml";

    public IReadOnlyDictionary<int, AbstractList> Definitions => _abstract;
    public IReadOnlyDictionary<int, ListInstance> Lists => _lists;

    /// <summary>The definition behind a list, following a list style's link to the one with the levels.</summary>
    public AbstractList? DefinitionOf(int numId)
    {
        if (!_lists.TryGetValue(numId, out var l) || !_abstract.TryGetValue(l.AbstractId, out var a)) return null;
        if (a.NumStyleLink is { } link && a.Levels.Length == 0) return _abstract.Values.FirstOrDefault(x => x.StyleLink == link && x.Levels.Length > 0) ?? a;
        return a;
    }

    public NumberLevel? Level(int numId, int level)
    {
        if (!_lists.TryGetValue(numId, out var l)) return null;
        if (l.LevelOverrides.TryGetValue(level, out var o)) return o;
        return DefinitionOf(numId)?.Levels.FirstOrDefault(x => x.Index == level);
    }

    /// <summary>The level a paragraph style is tied to in a list.</summary>
    public int? LevelOfStyle(int numId, string styleId) => DefinitionOf(numId)?.Levels.FirstOrDefault(x => x.ParagraphStyle == styleId)?.Index;

    public Numbering With(IEnumerable<AbstractList> definitions, IEnumerable<ListInstance> lists)
    {
        var a = new Dictionary<int, AbstractList>(_abstract);
        var l = new Dictionary<int, ListInstance>(_lists);
        foreach (var x in definitions) a[x.Id] = x;
        foreach (var x in lists) l[x.Id] = x;
        return new Numbering(a.Values, l.Values) { Pictures = Pictures, Part = Part };
    }

    /// <summary>The same without some lists (and definitions).</summary>
    public Numbering Without(IReadOnlyCollection<int> lists, IReadOnlyCollection<int> definitions) =>
        new(_abstract.Values.Where(a => !definitions.Contains(a.Id)), _lists.Values.Where(l => !lists.Contains(l.Id)));

    /// <summary>A number in one of Word's formats (also page and note numbers).</summary>
    public static string FormatNumber(int n, string? format)
    {
        switch (format)
        {
            case "none": return "";
            case "decimalZero": return n is >= 0 and < 10 ? "0" + n.ToString(CultureInfo.InvariantCulture) : n.ToString(CultureInfo.InvariantCulture);
            case "upperRoman": return Roman(n);
            case "lowerRoman": return Roman(n).ToLowerInvariant();
            case "upperLetter": return Letters(n);
            case "lowerLetter": return Letters(n).ToLowerInvariant();
            case "ordinal": return n.ToString(CultureInfo.InvariantCulture) + ".";
            case "numberInDash": return "- " + n.ToString(CultureInfo.InvariantCulture) + " -";
            case "chicago":
            {
                if (n < 1) return "";
                const string marks = "*†‡§";
                return new string(marks[(n - 1) % 4], (n - 1) / 4 + 1);
            }
            default: return n.ToString(CultureInfo.InvariantCulture);
        }
    }

    private static string Roman(int n)
    {
        if (n is < 1 or > 32767) return n.ToString(CultureInfo.InvariantCulture);
        var sb = new StringBuilder();
        foreach (var (v, s) in new[] { (1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I") })
            while (n >= v)
            {
                sb.Append(s);
                n -= v;
            }
        return sb.ToString();
    }

    /// <summary>A…Z, AA, BB… (Word repeats the letter).</summary>
    private static string Letters(int n) => n < 1 ? "" : new string((char)('A' + (n - 1) % 26), Math.Min((n - 1) / 26 + 1, 32));
}

/// <summary>
/// Counts list numbers through a story in document order. Lists sharing a definition go on counting together; a list with a start
/// override begins again at its first paragraph.
/// </summary>
public sealed class ListCounter(Numbering numbering)
{
    private readonly Dictionary<int, int?[]> _counts = [];
    private readonly HashSet<int> _begun = [];

    /// <summary>The label ("2.1.", a bullet) of the next paragraph in this list, null when the list has no such level.</summary>
    public string? Next(int numId, int level)
    {
        if (numbering.Level(numId, level) is not { } def || numbering.DefinitionOf(numId) is not { } a) return null;
        if (!_counts.TryGetValue(a.Id, out var c)) _counts[a.Id] = c = new int?[10];
        level = Math.Clamp(level, 0, 8);
        if (_begun.Add(numId) && numbering.Lists[numId].StartOverrides is { Count: > 0 } starts)
            foreach (var (l, s) in starts)
                if (l is >= 0 and <= 8) c[l] = s - 1;
        c[level] = (c[level] ?? def.Start - 1) + 1;
        for (var d = level + 1; d <= 8; d++)
            if (numbering.Level(numId, d) is not { Restart: { } r } || (r > 0 && level < r)) c[d] = null;
        if (def.Format == "bullet") return def.Text;
        var sb = new StringBuilder();
        for (var i = 0; i < def.Text.Length; i++)
        {
            var ch = def.Text[i];
            if (ch != '%' || i + 1 >= def.Text.Length || def.Text[i + 1] is < '1' or > '9')
            {
                sb.Append(ch);
                continue;
            }
            var l = def.Text[++i] - '1';
            var ld = numbering.Level(numId, l);
            // a higher level nobody numbered yet counts as its start
            var n = c[l] ?? ld?.Start ?? 1;
            if (l < level && c[l] is null) c[l] = n;
            sb.Append(Numbering.FormatNumber(n, def.Legal && l < level ? "decimal" : ld?.Format));
        }
        return sb.ToString();
    }
}
