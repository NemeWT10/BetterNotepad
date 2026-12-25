using System.Text;

namespace BetterNotepad.Office.Rtf;

/// <summary>Code pages of RTF: of the document (\ansicpg) and of its fonts (\fcharset, \cpg).</summary>
public static class RtfEncodings
{
    /// <summary>Code page a font's charset stands for; 0 = as the document says (default charset, or one nobody knows).</summary>
    public static int PageOf(int charset) => charset switch
    {
        0 => 1252, 77 => 10000, 128 => 932, 129 => 949, 130 => 1361, 134 => 936, 136 => 950, 161 => 1253, 162 => 1254, 163 => 1258, 177 => 1255, 178 => 1256, 186 => 1257, 204 => 1251, 222 => 874, 238 => 1250, 254 => 437, 255 => 850,
        _ => 0,
    };

    /// <summary>Bytes of a font of symbols (charset 2) are places in the font, not letters.</summary>
    public const int SymbolCharset = 2;

    /// <summary>The encoding of a code page; Western European when Windows does not know it.</summary>
    public static Encoding Get(int page)
    {
        try
        {
            return page is 65001 ? Encoding.UTF8 : CodePagesEncodingProvider.Instance.GetEncoding(page) ?? (page == 1252 ? Encoding.Latin1 : Get(1252));
        }
        catch (Exception e) when (e is ArgumentException or NotSupportedException)
        {
            return Encoding.Latin1;
        }
    }

    /// <summary>
    /// A font name as programs know it. Word lists the same font once per script ("Times New Roman CE", "Arial Cyr"); the end only says
    /// what the charset says too.
    /// </summary>
    public static string CleanName(string name, int charset)
    {
        name = name.Trim().TrimEnd(';').Trim();
        if (charset is 0 or 1 or SymbolCharset) return name;
        foreach (var end in (ReadOnlySpan<string>)[" CE", " Cyr", " Greek", " Tur", " Baltic", " (Hebrew)", " (Arabic)", " (Vietnamese)", " (Thai)", " Western"])
            if (name.Length > end.Length && name.EndsWith(end, StringComparison.Ordinal)) return name[..^end.Length];
        return name;
    }
}
