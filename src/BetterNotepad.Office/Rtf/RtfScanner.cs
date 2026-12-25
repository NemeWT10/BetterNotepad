namespace BetterNotepad.Office.Rtf;

/// <summary>What <see cref="RtfScanner.Next"/> found.</summary>
public enum RtfToken
{
    End,
    /// <summary>{</summary>
    Open,
    /// <summary>}</summary>
    Close,
    /// <summary>A control word with its number: \b, \fs24, \par.</summary>
    Word,
    /// <summary>A control symbol: \~, \*, \{ and also a line break behind a backslash (as '\n'). The character is in <see cref="RtfScanner.Byte"/>.</summary>
    Symbol,
    /// <summary>One byte written as \'xx, in <see cref="RtfScanner.Byte"/>.</summary>
    Hex,
    /// <summary>Plain bytes up to the next thing of another kind, in <see cref="RtfScanner.Bytes"/>. Line breaks are not part of it.</summary>
    Text,
    /// <summary>Bytes counted by \binN, in <see cref="RtfScanner.Bytes"/>.</summary>
    Binary,
}

/// <summary>
/// Cuts Rich Text Format into its tokens, for files (the converter) and the clipboard alike. Knows nothing about what they mean, never
/// fails and never goes back: damaged input gives odd tokens and an end.
/// </summary>
public sealed class RtfScanner(ReadOnlyMemory<byte> data)
{
    private const int MaxWord = 32;

    private readonly HashSet<string> _words = new(StringComparer.Ordinal);
    private int _at;

    /// <summary>Name of the control word, without the backslash. The same word gives the same string.</summary>
    public string Word { get; private set; } = "";

    /// <summary>The number behind the word; 0 without one.</summary>
    public int Number { get; private set; }

    public bool HasNumber { get; private set; }

    /// <summary>\b and \b1 are on, \b0 is off.</summary>
    public bool On => !HasNumber || Number != 0;

    public byte Byte { get; private set; }

    public ReadOnlyMemory<byte> Bytes { get; private set; }

    /// <summary>Where the next token starts.</summary>
    public int Position => _at;

    /// <summary>What comes next, without moving on.</summary>
    public bool StartsWith(ReadOnlySpan<byte> text) => data.Span[_at..].TrimStart(" \r\n"u8).StartsWith(text);

    public RtfToken Next()
    {
        var d = data.Span;
        while (_at < d.Length && d[_at] is (byte)'\r' or (byte)'\n' or 0) _at++;
        if (_at >= d.Length) return RtfToken.End;
        switch (d[_at])
        {
            case (byte)'{':
                _at++;
                return RtfToken.Open;
            case (byte)'}':
                _at++;
                return RtfToken.Close;
            case (byte)'\\':
                _at++;
                return Control(d);
        }
        var length = d[_at..].IndexOfAny("{}\\\r\n\0"u8);
        if (length < 0) length = d.Length - _at;
        Bytes = data.Slice(_at, length);
        _at += length;
        return RtfToken.Text;
    }

    private RtfToken Control(ReadOnlySpan<byte> d)
    {
        if (_at >= d.Length) return RtfToken.End;
        var c = d[_at];
        if (!char.IsAsciiLetter((char)c))
        {
            _at++;
            if (c == '\'')
            {
                Byte = 0;
                var digits = 0;
                for (; digits < 2 && _at < d.Length && char.IsAsciiHexDigit((char)d[_at]); digits++) Byte = (byte)(Byte << 4 | System.Convert.ToInt32(((char)d[_at++]).ToString(), 16));
                return digits == 2 ? RtfToken.Hex : Next();
            }
            if (c == '\r')
            {
                if (_at < d.Length && d[_at] == '\n') _at++;
                c = (byte)'\n';
            }
            Byte = c;
            return RtfToken.Symbol;
        }
        var start = _at;
        while (_at < d.Length && _at - start < MaxWord && char.IsAsciiLetter((char)d[_at])) _at++;
        Word = Intern(d[start.._at]);
        var minus = _at + 1 < d.Length && d[_at] == '-' && char.IsAsciiDigit((char)d[_at + 1]);
        if (minus) _at++;
        long number = 0;
        HasNumber = false;
        for (; _at < d.Length && char.IsAsciiDigit((char)d[_at]); _at++)
        {
            number = Math.Min(number * 10 + (d[_at] - '0'), int.MaxValue);
            HasNumber = true;
        }
        Number = (int)(minus ? -number : number);
        // one space belongs to the word
        if (_at < d.Length && d[_at] == ' ') _at++;
        if (Word != "bin") return RtfToken.Word;
        var length = Math.Clamp(Number, 0, d.Length - _at);
        Bytes = data.Slice(_at, length);
        _at += length;
        return RtfToken.Binary;
    }

    private string Intern(ReadOnlySpan<byte> word)
    {
        Span<char> letters = stackalloc char[MaxWord];
        for (var i = 0; i < word.Length; i++) letters[i] = (char)word[i];
        var name = letters[..word.Length];
        var known = _words.GetAlternateLookup<ReadOnlySpan<char>>();
        if (known.TryGetValue(name, out var same)) return same;
        var made = name.ToString();
        _words.Add(made);
        return made;
    }
}
