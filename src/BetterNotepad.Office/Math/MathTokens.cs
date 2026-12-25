using System.Collections.Immutable;
using System.Text;

namespace BetterNotepad.Office.Equations;

/// <summary>One character of a row, or something already built (a structure, normal text) that takes part as a whole.</summary>
internal readonly record struct MathToken(int CodePoint, MathRunStyle Style, MathNode? Node)
{
    public bool Is(int c) => Node is null && !Style.Literal && CodePoint == c;
}

/// <summary>A row as a sequence of tokens with a reading position: what both formats that can be typed are parsed from.</summary>
internal sealed class MathTokens
{
    private readonly List<MathToken> _list = [];
    private readonly List<int> _offsets = [];

    public MathTokens(MathRow row, MathTextProps props)
    {
        Props = props;
        var at = 0;
        foreach (var n in row.Items)
        {
            if (n is MathRun { Style.Normal: false } r)
            {
                for (var i = 0; i < r.Text.Length;)
                {
                    var c = char.IsHighSurrogate(r.Text[i]) && i + 1 < r.Text.Length ? char.ConvertToUtf32(r.Text[i], r.Text[i + 1]) : r.Text[i];
                    _offsets.Add(at + i);
                    i += c > 0xFFFF ? 2 : 1;
                    _list.Add(new MathToken(c, r.Style, null));
                }
            }
            else
            {
                _list.Add(new MathToken(0, MathRunStyle.Default, n));
                _offsets.Add(at);
            }
            at += n.Length;
        }
        _offsets.Add(at);
    }

    /// <summary>The text properties new runs and structures get.</summary>
    public MathTextProps Props { get; }

    public int Position;

    /// <summary>Places where a bracket or command turned out not to be closed: tried once, not again on every level around it.</summary>
    public HashSet<int> Open { get; } = [];

    public int Count => _list.Count;

    public bool AtEnd => Position >= _list.Count;

    public MathToken this[int i] => i >= 0 && i < _list.Count ? _list[i] : Nothing;

    private static readonly MathToken Nothing = new(0, MathRunStyle.Default, null);

    public MathToken Current => this[Position];

    public bool At(int c) => !AtEnd && _list[Position].Is(c);

    public bool Take(int c)
    {
        if (!At(c)) return false;
        Position++;
        return true;
    }

    /// <summary>Tokens from a place on replaced by the characters of a symbol.</summary>
    public void Substitute(int from, int count, string symbol)
    {
        Open.Clear();
        var offset = _offsets[from];
        _list.RemoveRange(from, count);
        _offsets.RemoveRange(from, count);
        foreach (var rune in symbol.EnumerateRunes())
        {
            _list.Insert(from, new MathToken(rune.Value, MathRunStyle.Default, null));
            _offsets.Insert(from++, offset);
        }
    }

    /// <summary>The place in the row where a token begins.</summary>
    public int OffsetOf(int index) => _offsets[Math.Clamp(index, 0, _offsets.Count - 1)];

    /// <summary>The ASCII letters from a token on.</summary>
    public string LettersAt(int index)
    {
        var sb = new StringBuilder();
        for (; index < _list.Count && _list[index] is { Node: null, CodePoint: < 128 } t && char.IsAsciiLetter((char)t.CodePoint); index++) sb.Append((char)t.CodePoint);
        return sb.ToString();
    }

    public MathRun Text(string s, MathRunStyle style) => new(s, style, Props);

    public MathRun Text(MathToken t) => new(char.ConvertFromUtf32(t.CodePoint), t.Style, Props);

    private string? _ctrl;

    /// <summary>A new structure with the control properties that go with the text around it.</summary>
    public T New<T>(T s) where T : MathStructure => s with { Ctrl = _ctrl ??= OmmlWriter.CtrlFor(Props) };
}

/// <summary>Collects nodes and joins runs of one format.</summary>
internal sealed class NodeList
{
    private readonly List<MathNode> _items = [];

    public int Count => _items.Count;

    public MathNode this[int i] => _items[i];

    public MathNode? Last => _items.Count > 0 ? _items[^1] : null;

    public void Add(MathNode n) => _items.Add(n);

    public void Add(IEnumerable<MathNode> nodes) => _items.AddRange(nodes);

    public void RemoveFrom(int index) => _items.RemoveRange(index, _items.Count - index);

    public List<MathNode> TakeFrom(int index)
    {
        var part = _items.GetRange(index, _items.Count - index);
        RemoveFrom(index);
        return part;
    }

    public MathRow ToRow() => Row(_items);

    public static MathRow Row(IReadOnlyList<MathNode> nodes)
    {
        if (nodes.Count == 0) return MathRow.Empty;
        var b = ImmutableArray.CreateBuilder<MathNode>(nodes.Count);
        foreach (var n in nodes)
        {
            if (n is MathRun r && b.Count > 0 && b[^1] is MathRun last && last.SameFormat(r)) b[^1] = last with { Text = last.Text + r.Text };
            else b.Add(n);
        }
        return new MathRow(b.ToImmutable());
    }
}
