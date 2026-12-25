using System.Buffers.Text;
using System.Globalization;
using System.Text;

namespace BetterNotepad.Office.Xml;

/// <summary>XML on its way into a part, already as the bytes it will have: a sheet has millions of small pieces.</summary>
public sealed class Utf8Xml
{
    public const string Head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";

    private static readonly System.Buffers.SearchValues<char> Special = System.Buffers.SearchValues.Create(
        "<>&_\"" + new string([.. Enumerable.Range(0, 32).Select(i => (char)i)]) + "\uFFFE\uFFFF");

    private const int Piece = 4 << 20;

    private byte[] _bytes = new byte[1 << 12];
    private int _length;

    /// <summary>What was written before the buffer in use; null when all of it is to stay in one piece.</summary>
    private readonly List<ReadOnlyMemory<byte>>? _full;

    /// <param name="inPieces">
    /// The text is only wanted by <see cref="TakePieces"/>: full buffers are put aside instead of copied into one twice as large, which for the
    /// XML of a large sheet (hundreds of megabytes) takes three times as much memory.
    /// </param>
    public Utf8Xml(bool inPieces = false) => _full = inPieces ? [] : null;

    public ReadOnlyMemory<byte> Written => _full is null or { Count: 0 } ? _bytes.AsMemory(0, _length) : throw new InvalidOperationException("Written in pieces.");

    public int Length => Written.Length;

    public byte[] ToArray() => Written.ToArray();

    /// <summary>All of it, one after another; it is given away, and nothing is left here.</summary>
    public IReadOnlyList<ReadOnlyMemory<byte>> TakePieces()
    {
        IReadOnlyList<ReadOnlyMemory<byte>> all = [.. _full ?? [], _bytes.AsMemory(0, _length)];
        _full?.Clear();
        (_bytes, _length) = ([], 0);
        return all;
    }

    private void Room(int count)
    {
        if (_bytes.Length - _length >= count) return;
        if (_full is not null && _length >= Piece / 2)
        {
            _full.Add(_bytes.AsMemory(0, _length));
            _bytes = new byte[Math.Max(Piece, count)];
            _length = 0;
            return;
        }
        Array.Resize(ref _bytes, checked((int)Math.Min(Array.MaxLength, Math.Max(Math.Max(_length + (long)count, 256), _bytes.Length * 2L))));
    }

    public Utf8Xml Raw(ReadOnlySpan<byte> utf8)
    {
        Room(utf8.Length);
        utf8.CopyTo(_bytes.AsSpan(_length));
        _length += utf8.Length;
        return this;
    }

    public Utf8Xml Raw(ReadOnlySpan<char> text)
    {
        Room(text.Length * 3);
        _length += Encoding.UTF8.GetBytes(text, _bytes.AsSpan(_length));
        return this;
    }

    public Utf8Xml Int(int number)
    {
        Room(11);
        Utf8Formatter.TryFormat(number, _bytes.AsSpan(_length), out var n);
        _length += n;
        return this;
    }

    public Utf8Xml Number(double number)
    {
        if (!double.IsFinite(number)) return Int(0);
        if (number == (int)number && (number != 0 || !double.IsNegative(number))) return Int((int)number);
        Room(32);
        number.TryFormat(_bytes.AsSpan(_length), out var n, "R", CultureInfo.InvariantCulture);
        _length += n;
        return this;
    }

    /// <summary>The content of an element, control characters in the way of Excel (_x000D_).</summary>
    public Utf8Xml Text(ReadOnlySpan<char> text) => text.ContainsAny(Special) ? Raw(CellText(new string(text))) : Raw(text);

    /// <summary>A cell text as content: control characters are written the way Excel does (_x000D_).</summary>
    public static string CellText(string s)
    {
        var plain = true;
        for (var i = 0; i < s.Length && plain; i++) plain = (s[i] >= ' ' || s[i] is '\n' or '\t') && s[i] != '_';
        if (!plain)
        {
            var sb = new StringBuilder(s.Length + 16);
            for (var i = 0; i < s.Length; i++)
            {
                if (s[i] < ' ' && s[i] is not ('\n' or '\t')) sb.Append("_x").Append(((int)s[i]).ToString("X4", CultureInfo.InvariantCulture)).Append('_');
                else if (s[i] == '_' && i + 6 < s.Length && s[i + 1] == 'x' && s[i + 6] == '_' && s.AsSpan(i + 2, 4).IndexOfAnyExcept("0123456789abcdefABCDEF") < 0) sb.Append("_x005F_");
                else sb.Append(s[i]);
            }
            s = sb.ToString();
        }
        return XmlText.Content(s);
    }

    /// <summary>A cell address.</summary>
    public Utf8Xml Cell(int row, int column)
    {
        Room(16);
        if (column >= 702) _bytes[_length++] = (byte)('A' + (column - 702) / 676);
        if (column >= 26) _bytes[_length++] = (byte)('A' + (column - 26) / 26 % 26);
        _bytes[_length++] = (byte)('A' + column % 26);
        return Int(row + 1);
    }

    /// <summary>An element with a text in it: &lt;t&gt;, and the attribute that keeps outer spaces where there are some.</summary>
    public Utf8Xml Letters(ReadOnlySpan<char> text)
    {
        var keep = text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[^1]) || text.Contains('\n'));
        Raw(keep ? "<t xml:space=\"preserve\">"u8 : "<t>"u8);
        return Text(text).Raw("</t>"u8);
    }
}
