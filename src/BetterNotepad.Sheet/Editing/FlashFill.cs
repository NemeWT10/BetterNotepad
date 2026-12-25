using System.Globalization;

namespace BetterNotepad.Sheet;

/// <summary>
/// Finds out from examples how texts of a row are put together to a new one ("Jan Kowalski" → "J. Kowalski") and does it for other
/// rows. A way is a row of pieces: fixed characters, or a part of a source text named by the words, numbers and signs around it.
/// </summary>
internal static class FlashFill
{
    private const int MaxLength = 120, Kept = 24;

    private enum Token : byte { Word, Digits, Letters, Solid }

    private enum Case : byte { Same, Upper, Lower, Proper }

    /// <summary>
    /// A place in a text. Edge: its start (Index 0) or end (1). Begin / Finish: of the token number Index, negative = counted from the
    /// end. After / Before: a sign; Ahead: before the blanks that stand before a sign. Offset: characters from the start, negative = from the end. Length: characters behind the first place.
    /// </summary>
    private enum Kind : byte { Edge, Begin, Finish, After, Before, Ahead, Offset, Length }

    private readonly record struct Place(Kind Kind, int Index, Token Token = default, char Sign = default);

    private sealed record Piece(string? Fixed, int Source, Place From, Place To, Case Case);

    private sealed record Way(double Cost, Piece Piece, Way? Before);

    /// <summary>
    /// What the rows get, null where nothing fits; null as a whole when the examples show no way that also suits other rows.
    /// </summary>
    /// <param name="rows">The source texts of each row.</param>
    /// <param name="examples">What stands in some rows already.</param>
    public static string?[]? Run(IReadOnlyList<string[]> rows, IReadOnlyList<(int Row, string Text)> examples)
    {
        if (examples.Count == 0 || examples.Any(e => e.Text.Length is 0 or > MaxLength || rows[e.Row].Any(static t => t.Length > 400))) return null;
        // the example with the most to say comes first
        var first = examples.OrderByDescending(static e => e.Text.Length).First();
        List<Piece>? best = null;
        var bestCost = double.MaxValue;
        // some of the rows show well enough which way suits them
        var given = examples.Select(static e => e.Row).ToHashSet();
        var others = Enumerable.Range(0, rows.Count).Where(i => !given.Contains(i) && rows[i].Any(static t => t.Length > 0)).ToArray();
        if (others.Length == 0) return null;
        var tried = others.Length <= 200 ? others : [.. Enumerable.Range(0, 200).Select(i => others[(int)((long)i * others.Length / 200)])];
        var same = first.Text.Sum(static c => char.IsLetterOrDigit(c) ? 2.2 : 0.7) + 0.5 + 3 * Tokens(first.Text).Count(k => k.Item1 == Token.Word && rows[first.Row].Any(t => Tokens(t).Exists(w => w.Item1 == Token.Word && char.ToUpperInvariant(t[w.Item2]) == char.ToUpperInvariant(first.Text[k.Item2]))));
        foreach (var way in Ways(rows[first.Row], first.Text))
        {
            if (way.Cost > same && examples.Count == 1 || way.Cost >= bestCost) break; // that it is always the same text is as likely
            var pieces = new List<Piece>();
            for (var w = way; w is not null; w = w.Before) pieces.Insert(0, w.Piece);
            if (pieces.TrueForAll(static p => p.Fixed is not null)) continue; // nothing comes from the row
            if (!examples.All(e => Apply(pieces, rows[e.Row]) == e.Text)) continue;
            var filled = tried.Count(i => !string.IsNullOrEmpty(Apply(pieces, rows[i])));
            // a way that suits more rows is worth a few points
            var cost = way.Cost + 3.0 * (tried.Length - filled) / tried.Length;
            if (filled > 0 && cost < bestCost) (best, bestCost) = (pieces, cost);
        }
        if (best is null) return null;
        var results = new string?[rows.Count];
        foreach (var i in others) results[i] = Apply(best, rows[i]);
        return results;
    }

    // ───────────── from an example to its ways ─────────────

    /// <summary>The cheapest ways to make a text out of the sources, cheapest first.</summary>
    private static IEnumerable<Way> Ways(string[] sources, string target)
    {
        var at = new List<Way>[target.Length + 1];
        var tokens = sources.Select(Tokens).ToArray();
        for (var end = 1; end <= target.Length; end++)
        {
            var list = new List<Way>();
            for (var start = 0; start < end; start++)
            {
                if (start > 0 && at[start].Count == 0) continue;
                foreach (var (piece, cost) in Pieces(sources, tokens, target, start, end))
                {
                    if (start == 0) list.Add(new Way(cost, piece, null));
                    else
                        foreach (var before in at[start])
                        {
                            if (piece.Fixed is not null && before.Piece.Fixed is not null) continue; // one fixed piece says the same
                            // letters of the row in the middle of a word that is always the same are chance
                            var chance = piece.Fixed is null != before.Piece.Fixed is null && char.IsLetter(target[start - 1]) && char.IsLetter(target[start]);
                            list.Add(new Way(before.Cost + cost + (chance ? 3 : 0), piece, before));
                        }
                }
            }
            list.Sort(static (a, b) => a.Cost.CompareTo(b.Cost));
            if (list.Count > Kept * (end == target.Length ? 8 : 1)) list.RemoveRange(Kept * (end == target.Length ? 8 : 1), list.Count - Kept * (end == target.Length ? 8 : 1));
            at[end] = list;
        }
        return at[target.Length] ?? [];
    }

    private static IEnumerable<(Piece Piece, double Cost)> Pieces(string[] sources, List<(Token Kind, int From, int To)>[] tokens, string target, int start, int end)
    {
        var text = target[start..end];
        // fixed: signs cost little, letters and digits much, for they usually come from the row
        var known = 0.0;
        foreach (var c in text) known += char.IsLetterOrDigit(c) ? 2.2 : 0.7;
        // an initial is more likely that of a word there than one that is always the same
        if (text.AsSpan().IndexOfAnyExcept(" .,-/()") is >= 0 and var letter && char.IsLetter(text[letter]))
            for (var s = 0; s < sources.Length; s++)
                if (tokens[s].Exists(k => k.Kind == Token.Word && char.ToUpperInvariant(sources[s][k.From]) == char.ToUpperInvariant(text[letter]))) { known += 3; break; }
        // and a number that stands in the row is that number
        foreach (var (kind, a, b) in Tokens(text))
            if (kind == Token.Digits && (a > 0 || start == 0 || !char.IsDigit(target[start - 1])) && (b < text.Length || end == target.Length || !char.IsDigit(target[end])) && sources.Where((t, s) => tokens[s].Exists(k => k.Kind == Token.Digits && t.AsSpan(k.From, k.To - k.From).SequenceEqual(text.AsSpan(a, b - a)))).Any()) known += 3;
        yield return (new Piece(text, 0, default, default, Case.Same), known + 0.5);
        if (!text.Any(char.IsLetterOrDigit)) yield break;
        for (var s = 0; s < sources.Length; s++)
        {
            var source = sources[s];
            for (var from = 0; (from = source.IndexOf(text, from, StringComparison.CurrentCultureIgnoreCase)) >= 0; from++)
            {
                if (from + text.Length > source.Length) break;
                var part = source.Substring(from, text.Length);
                foreach (var (like, more) in Cases(part, text))
                    foreach (var ((a, x), (b, y)) in Places(source, tokens[s], from, from + text.Length))
                        yield return (new Piece(null, s, a, b, like), 1.5 + x + y + more + s * 0.05);
            }
        }
    }

    private static IEnumerable<(Case Like, double More)> Cases(string part, string text)
    {
        if (part == text) yield return (Case.Same, 0);
        foreach (var like in (Case[])[Case.Upper, Case.Lower, Case.Proper])
            if (In(like, part) == text) yield return (like, part == text ? 0.9 : 0.6);
    }

    private static string In(Case like, string t) => like switch
    {
        Case.Upper => t.ToUpper(CultureInfo.CurrentCulture), Case.Lower => t.ToLower(CultureInfo.CurrentCulture),
        Case.Proper => CultureInfo.CurrentCulture.TextInfo.ToTitleCase(t.ToLower(CultureInfo.CurrentCulture)), _ => t,
    };

    /// <summary>The names two places of a source can have together, with what they cost.</summary>
    private static List<((Place, double), (Place, double))> Places(string t, List<(Token Kind, int From, int To)> tokens, int from, int to)
    {
        List<(Place Place, double Cost)> starts = [], ends = [];
        if (from == 0) starts.Add((new Place(Kind.Edge, 0), 0.1));
        if (to == t.Length) ends.Add((new Place(Kind.Edge, 1), 0.1));
        foreach (var kind in Enum.GetValues<Token>())
        {
            var own = tokens.Where(k => k.Kind == kind).ToList();
            for (var i = 0; i < own.Count; i++)
            {
                // words and numbers say more than what merely has no blanks
                var weight = kind switch { Token.Word or Token.Digits => 0.3, Token.Letters => 0.5, _ => 0.7 };
                if (own[i].From == from)
                {
                    starts.Add((new Place(Kind.Begin, i, kind), weight + i * 0.15));
                    starts.Add((new Place(Kind.Begin, i - own.Count, kind), weight + 0.05 + (own.Count - 1 - i) * 0.15));
                }
                if (own[i].To == to)
                {
                    ends.Add((new Place(Kind.Finish, i, kind), weight + i * 0.15));
                    ends.Add((new Place(Kind.Finish, i - own.Count, kind), weight + 0.05 + (own.Count - 1 - i) * 0.15));
                }
            }
        }
        if (from > 0 && IsSign(t[from - 1])) Signs(starts, Kind.After, t[from - 1], from - 1);
        if (to < t.Length && IsSign(t[to])) Signs(ends, Kind.Before, t[to], to);
        if (to + 1 < t.Length && t[to] == ' ' && IsSign(t[to + 1]) && t[to + 1] != ' ') Signs(ends, Kind.Ahead, t[to + 1], to + 1, -0.3); // "screw (S12)"
        starts.Add((new Place(Kind.Offset, from), 1.2));
        if (from > 0) starts.Add((new Place(Kind.Offset, from - t.Length), 1.3));
        ends.Add((new Place(Kind.Length, to - from), to - from == 1 && !tokens.Exists(k => k.From == from && k.To == to) ? 0.4 : 1.2));
        if (to < t.Length) ends.Add((new Place(Kind.Offset, to - t.Length), 1.4));
        starts.Sort(static (a, b) => a.Cost.CompareTo(b.Cost));
        ends.Sort(static (a, b) => a.Cost.CompareTo(b.Cost));
        var list = new List<((Place, double), (Place, double))>();
        foreach (var a in starts.Take(6))
            foreach (var b in ends.Take(6)) list.Add((a, b));
        return list;

        void Signs(List<(Place, double)> into, Kind kind, char sign, int at, double more = 0)
        {
            int before = t.AsSpan(0, at).Count(sign), after = t.AsSpan(at + 1).Count(sign);
            into.Add((new Place(kind, before, Sign: sign), 0.45 + before * 0.15 + more));
            into.Add((new Place(kind, -1 - after, Sign: sign), 0.5 + after * 0.15 + more));
        }
    }

    private static bool IsSign(char c) => !char.IsLetterOrDigit(c);

    /// <summary>Words of letters (with hyphens inside), runs of digits, runs of letters and digits, and what stands between blanks.</summary>
    private static List<(Token, int, int)> Tokens(string t)
    {
        var list = new List<(Token, int, int)>();
        Add(Token.Word, static c => char.IsLetter(c) || c is '-' or '\'');
        Add(Token.Digits, char.IsDigit);
        Add(Token.Letters, char.IsLetterOrDigit);
        Add(Token.Solid, static c => !char.IsWhiteSpace(c));
        return list;

        void Add(Token kind, Func<char, bool> belongs)
        {
            for (var i = 0; i < t.Length;)
            {
                if (!belongs(t[i]))
                {
                    i++;
                    continue;
                }
                var from = i;
                while (i < t.Length && belongs(t[i])) i++;
                int a = from, b = i;
                if (kind == Token.Word)
                {
                    while (a < b && !char.IsLetter(t[a])) a++;
                    while (b > a && !char.IsLetter(t[b - 1])) b--;
                }
                if (b > a) list.Add((kind, a, b));
            }
        }
    }

    // ───────────── doing it ─────────────

    private static string? Apply(List<Piece> pieces, string[] sources)
    {
        var sb = new System.Text.StringBuilder();
        foreach (var p in pieces)
        {
            if (p.Fixed is { } same)
            {
                sb.Append(same);
                continue;
            }
            var t = sources[p.Source];
            var tokens = Tokens(t);
            var from = Find(t, tokens, p.From, 0);
            var to = from < 0 ? -1 : Find(t, tokens, p.To, from);
            if (from < 0 || to <= from || to > t.Length) return null;
            sb.Append(In(p.Case, t[from..to]));
        }
        return sb.ToString();
    }

    private static int Find(string t, List<(Token Kind, int From, int To)> tokens, Place p, int from)
    {
        switch (p.Kind)
        {
            case Kind.Edge: return p.Index == 0 ? 0 : t.Length;
            case Kind.Offset: return p.Index >= 0 ? p.Index <= t.Length ? p.Index : -1 : t.Length + p.Index;
            case Kind.Length: return from + p.Index <= t.Length ? from + p.Index : -1;
            case Kind.Begin or Kind.Finish:
            {
                var n = tokens.Count(k => k.Kind == p.Token);
                var i = p.Index >= 0 ? p.Index : n + p.Index;
                if (i < 0 || i >= n) return -1;
                var token = tokens.Where(k => k.Kind == p.Token).ElementAt(i);
                return p.Kind == Kind.Begin ? token.From : token.To;
            }
            default:
            {
                var n = t.AsSpan().Count(p.Sign);
                var i = p.Index >= 0 ? p.Index : n + p.Index;
                if (i < 0 || i >= n) return -1;
                var at = -1;
                for (; i >= 0; i--) at = t.IndexOf(p.Sign, at + 1);
                if (p.Kind == Kind.Ahead)
                    while (at > 0 && t[at - 1] == ' ') at--;
                return p.Kind == Kind.After ? at + 1 : at;
            }
        }
    }
}
