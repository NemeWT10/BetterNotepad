using System.Globalization;
using System.Text;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Office.Rtf;

/// <summary>
/// What every RTF needs that is written here, a whole document or a piece for the clipboard: text in plain ASCII, and the tables of fonts
/// and colors that fill up while the text is written and go in front of it in the end.
/// </summary>
public sealed class RtfText
{
    private readonly List<(string Name, string Other)> _fonts = [];
    private readonly Dictionary<string, int> _fontNumbers = new(StringComparer.OrdinalIgnoreCase);
    private readonly List<string> _colors = [];
    private readonly Dictionary<string, int> _colorNumbers = new(StringComparer.Ordinal);

    /// <param name="defaultFont">Font 0, the one of \plain.</param>
    public RtfText(string defaultFont) => Font(defaultFont);

    /// <summary>Number of a font (\fN).</summary>
    public int Font(string name)
    {
        if (_fontNumbers.TryGetValue(name, out var n)) return n;
        _fonts.Add((name, ""));
        return _fontNumbers[name] = _fonts.Count - 1;
    }

    /// <summary>Number of a color (\cfN); 0 is the automatic one.</summary>
    /// <param name="theme">Words that tie it to a color of the theme ("\caccentone\ctint255\cshade191").</param>
    public int Color(Rgba? color, string theme = "")
    {
        if (color is not { } c) return 0;
        var words = string.Create(CultureInfo.InvariantCulture, $"{theme}\\red{c.R}\\green{c.G}\\blue{c.B};");
        if (_colorNumbers.TryGetValue(words, out var n)) return n;
        _colors.Add(words);
        return _colorNumbers[words] = _colors.Count;
    }

    /// <summary>Fonts whose characters are places, not letters.</summary>
    public static bool IsSymbol(string font) => font.StartsWith("Wingdings", StringComparison.OrdinalIgnoreCase) || font.Equals("Symbol", StringComparison.OrdinalIgnoreCase) || font.Equals("Webdings", StringComparison.OrdinalIgnoreCase)
        || font.Equals("MT Extra", StringComparison.OrdinalIgnoreCase);

    /// <summary>{\fonttbl…}{\colortbl…}</summary>
    public string Tables()
    {
        var sb = new StringBuilder("{\\fonttbl");
        for (var i = 0; i < _fonts.Count; i++)
        {
            sb.Append(CultureInfo.InvariantCulture, $"{{\\f{i}\\fnil\\fcharset{(IsSymbol(_fonts[i].Name) ? RtfEncodings.SymbolCharset : 0)} ");
            Append(sb, _fonts[i].Name.Replace(";", "", StringComparison.Ordinal));
            sb.Append(";}");
        }
        sb.Append("}\r\n{\\colortbl;");
        foreach (var c in _colors) sb.Append(c);
        return sb.Append("}\r\n").ToString();
    }

    /// <summary>Letters; what is not ASCII as \uN with a question mark for programs that do not know that (after \uc1).</summary>
    public static void Append(StringBuilder sb, ReadOnlySpan<char> text)
    {
        foreach (var c in text)
            switch (c)
            {
                case '\\' or '{' or '}': sb.Append('\\').Append(c); break;
                case '\n': sb.Append("\\line "); break;
                case '\t': sb.Append("\\tab "); break;
                case '\u00A0': sb.Append("\\~"); break;
                case '\u00AD': sb.Append("\\-"); break;
                case '\u2011': sb.Append("\\_"); break;
                case >= ' ' and < '\u007F': sb.Append(c); break;
                case >= '\u007F': sb.Append("\\u").Append((short)c).Append('?'); break;
            }
    }

    private const string Digits = "0123456789abcdef";

    /// <summary>Bytes as hexadecimal digits, in lines.</summary>
    public static void Hex(StringBuilder sb, ReadOnlySpan<byte> bytes)
    {
        const int line = 64;
        sb.EnsureCapacity(sb.Length + bytes.Length * 2 + bytes.Length / line * 2 + 2);
        for (var i = 0; i < bytes.Length; i++)
        {
            if (i % line == 0) sb.Append("\r\n");
            sb.Append(Digits[bytes[i] >> 4]).Append(Digits[bytes[i] & 15]);
        }
    }
}
