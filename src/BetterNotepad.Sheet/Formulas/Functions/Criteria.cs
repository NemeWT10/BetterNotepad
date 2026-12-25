namespace BetterNotepad.Sheet.Formulas;

/// <summary>A condition of COUNTIF and its kin: ">=10", "Ann*", "&lt;>" or a plain value.</summary>
internal sealed class Criterion
{
    private readonly string _op = "=";
    private readonly CellValue _value;
    private readonly bool _wildcard;
    /// <summary>"=" and "&lt;&gt;" with nothing behind ask for cells without anything; an empty text is something.</summary>
    private readonly bool _blank;
    private readonly Evaluator _ev;

    public Criterion(in CellValue c, Evaluator ev)
    {
        _ev = ev;
        _value = c;
        if (c.Kind == ValueKind.Empty) { _value = CellValue.Of(0.0); return; }
        if (c.Kind != ValueKind.Text) return;
        var s = c.Text;
        foreach (var op in (ReadOnlySpan<string>)["<=", ">=", "<>", "<", ">", "="])
            if (s.StartsWith(op, StringComparison.Ordinal))
            {
                _op = op;
                s = s[op.Length..];
                break;
            }
        _blank = s.Length == 0 && c.Text.Length > 0 && _op is "=" or "<>";
        if (ev.TryNumber(s, out var d)) _value = CellValue.Of(d);
        else if (ev.TryBoolean(s, out var b)) _value = CellValue.Of(b);
        else if (CellValue.ParseError(s.ToUpperInvariant()) is { } e && ev.ErrorText(e).Equals(s, StringComparison.OrdinalIgnoreCase)) _value = CellValue.Of(e);
        else
        {
            _value = CellValue.Of(s);
            _wildcard = _op is "=" or "<>" && Wildcard.Has(s);
        }
    }

    /// <summary>What an index finds the matching cells by; null when each cell has to be looked at.</summary>
    public (ValueKind, double, string?)? Key => _op != "=" || _wildcard || _value.Kind == ValueKind.Text && _value.Text.Length == 0 ? null : MatchIndex.KeyOf(_value);

    /// <summary>True when an empty cell passes, so cells beyond the used area have to be counted too.</summary>
    public bool MatchesEmpty => Matches(CellValue.Empty);

    public bool Matches(in CellValue v)
    {
        if (_op is "=" or "<>")
        {
            bool equal;
            if (_blank) equal = v.Kind == ValueKind.Empty;
            else if (_value.Kind == ValueKind.Text && _value.Text.Length == 0) equal = v.Kind == ValueKind.Empty || v.Kind == ValueKind.Text && v.Text.Length == 0;
            else if (_value.Kind == ValueKind.Text) equal = v.Kind == ValueKind.Text && (_wildcard ? Wildcard.Matches(_value.Text, v.Text) : v.Text.Equals(_value.Text, StringComparison.OrdinalIgnoreCase));
            else if (_value.Kind == ValueKind.Number)
                equal = v.Kind == ValueKind.Number ? Values.Compare(v.Number, _value.Number) == 0
                    // Text that reads as the number counts, but only when it is asked for.
                    : _op == "=" && v.Kind == ValueKind.Text && _ev.TryNumber(v.Text, out var d) && Values.Compare(d, _value.Number) == 0;
            else equal = v.Kind == _value.Kind && v == _value;
            return _op == "=" ? equal : !equal;
        }
        if (v.Kind != _value.Kind) return false;
        var c = v.Kind switch
        {
            ValueKind.Number => Values.Compare(v.Number, _value.Number),
            ValueKind.Text => Values.CompareText(v.Text, _value.Text),
            ValueKind.Bool => v.Number.CompareTo(_value.Number),
            _ => 0,
        };
        return _op switch { "<" => c < 0, ">" => c > 0, "<=" => c <= 0, _ => c >= 0 };
    }
}

/// <summary>
/// Where each value of a block of cells stands. Made when the same cells are searched again and again (a COUNTIF filled down a
/// column) and kept as long as the array it describes.
/// </summary>
internal sealed class MatchIndex
{
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<CellValue[,], MatchIndex> All = new();
    private const int Smallest = 256;

    private Dictionary<(ValueKind, double, string?), List<int>>? _places;
    private int _asked;

    public static (ValueKind, double, string?) KeyOf(in CellValue v) => v.Kind == ValueKind.Text ? (v.Kind, 0, v.Text.ToUpperInvariant()) : (v.Kind, v.Kind == ValueKind.Number ? Values.Round15(v.Number) : v.Number, null);

    /// <summary>Positions (row × columns + column) of cells with the value; null while looking through all of them is not dearer.</summary>
    public static List<int>? Find(CellValue[,] cells, in (ValueKind, double, string?) key, Evaluator ev)
    {
        if (cells.Length < Smallest) return null;
        var index = All.GetOrCreateValue(cells);
        if (index._places is null)
        {
            if (++index._asked < 3) return null;
            var places = new Dictionary<(ValueKind, double, string?), List<int>>();
            var i = 0;
            foreach (var v in cells)
            {
                if (!v.IsEmpty)
                {
                    Add(KeyOf(v), i);
                    // Text that reads as a number is found by the number as well.
                    if (v.Kind == ValueKind.Text && ev.TryNumber(v.Text, out var d)) Add((ValueKind.Number, Values.Round15(d), null), i);
                }
                i++;
            }
            index._places = places;

            void Add((ValueKind, double, string?) k, int at)
            {
                if (!places.TryGetValue(k, out var list)) places[k] = list = new List<int>(1);
                list.Add(at);
            }
        }
        return index._places.TryGetValue(key, out var found) ? found : None;
    }

    private static readonly List<int> None = [];
}

/// <summary>Excel's wildcards: * any run, ? one character, ~ takes the next one literally.</summary>
internal static class Wildcard
{
    public static bool Has(string pattern) => pattern.AsSpan().IndexOfAny('*', '?', '~') >= 0;

    public static bool Matches(string pattern, string text) => Find(pattern, text, 0, true) >= 0;

    /// <summary>Position of the first match from a start, -1 when there is none. Whole = the pattern has to cover all of the text.</summary>
    public static int Find(string pattern, string text, int start, bool whole)
    {
        var parts = new List<(char C, int Kind)>(pattern.Length);
        for (var i = 0; i < pattern.Length; i++)
        {
            var c = pattern[i];
            if (c == '~' && i + 1 < pattern.Length) parts.Add((char.ToUpperInvariant(pattern[++i]), 0));
            else if (c == '*') parts.Add((c, 2));
            else if (c == '?') parts.Add((c, 1));
            else parts.Add((char.ToUpperInvariant(c), 0));
        }
        var last = whole ? start : text.Length;
        for (var from = start; from <= last; from++)
            if (At(parts, text, from, whole)) return from;
        return -1;
    }

    private static bool At(List<(char C, int Kind)> p, string text, int t, bool whole)
    {
        int i = 0, star = -1, mark = 0;
        while (true)
        {
            if (i == p.Count && (!whole || t == text.Length)) return true;
            if (i < p.Count && p[i].Kind == 2) { star = i++; mark = t; continue; }
            if (i < p.Count && t < text.Length && (p[i].Kind == 1 || p[i].C == char.ToUpperInvariant(text[t]))) { i++; t++; continue; }
            if (star < 0 || mark >= text.Length) return false;
            i = star + 1;
            t = ++mark;
        }
    }
}
