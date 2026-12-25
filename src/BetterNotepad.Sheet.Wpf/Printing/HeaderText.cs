using System.Globalization;
using System.Text;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Sheet.Wpf.Printing;

/// <summary>What the codes of a header stand for on one page.</summary>
internal readonly record struct HeaderFacts(int Page, int Pages, string Sheet, string File, string Folder, string Date, string Time);

/// <summary>One of the three parts of a header: its text by looks, and whether a picture belongs to it.</summary>
internal sealed record HeaderPart(List<(string Text, CellFont Font)> Runs, bool Picture);

/// <summary>Reads Excel's header codes: &amp;L &amp;C &amp;R, &amp;P, &amp;N, &amp;D, &amp;T, &amp;F, &amp;Z, &amp;A, &amp;G, fonts, sizes and colors.</summary>
internal static class HeaderText
{
    /// <returns>Left, center, right.</returns>
    public static HeaderPart[] Read(string? text, HeaderFacts facts, CellFont normal)
    {
        HeaderPart[] parts = [new([], false), new([], false), new([], false)];
        if (string.IsNullOrEmpty(text)) return parts;
        int at = 1; // text without a code before it stands in the middle
        var font = normal;
        var sb = new StringBuilder();
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (c != '&' || i + 1 >= text.Length)
            {
                if (c != '\r') sb.Append(c);
                continue;
            }
            c = text[++i];
            if (char.IsAsciiDigit(c))
            {
                var from = i;
                while (i + 1 < text.Length && i - from < 2 && char.IsAsciiDigit(text[i + 1])) i++;
                Look(font with { Size = Math.Clamp(int.Parse(text.AsSpan(from, i - from + 1), CultureInfo.InvariantCulture), 1, 409) });
                continue;
            }
            switch (char.ToUpperInvariant(c))
            {
                case '&': sb.Append('&'); break;
                case 'L': Part(0); break;
                case 'C': Part(1); break;
                case 'R': Part(2); break;
                case 'P':
                    // "&P+2": counted on
                    var end = i + 1;
                    if (end < text.Length && text[end] is '+' or '-')
                        while (end + 1 < text.Length && char.IsAsciiDigit(text[end + 1])) end++;
                    var more = end > i + 1 && int.TryParse(text.AsSpan(i + 1, end - i), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var n) ? n : 0;
                    sb.Append((facts.Page + more).ToString(CultureInfo.InvariantCulture));
                    if (more != 0 || end > i + 1) i = end;
                    break;
                case 'N': sb.Append(facts.Pages.ToString(CultureInfo.InvariantCulture)); break;
                case 'D': sb.Append(facts.Date); break;
                case 'T': sb.Append(facts.Time); break;
                case 'F': sb.Append(facts.File); break;
                case 'Z': sb.Append(facts.Folder); break;
                case 'A': sb.Append(facts.Sheet); break;
                case 'G':
                    parts[at] = parts[at] with { Picture = true };
                    break;
                case 'B': Look(font with { Bold = !font.Bold }); break;
                case 'I': Look(font with { Italic = !font.Italic }); break;
                case 'U': Look(font with { Underline = font.Underline == UnderlineKind.None ? UnderlineKind.Single : UnderlineKind.None }); break;
                case 'E': Look(font with { Underline = font.Underline == UnderlineKind.None ? UnderlineKind.Double : UnderlineKind.None }); break;
                case 'S': Look(font with { Strike = !font.Strike }); break;
                case 'X': Look(font with { Script = font.Script == ScriptPosition.Superscript ? ScriptPosition.Baseline : ScriptPosition.Superscript }); break;
                case 'Y': Look(font with { Script = font.Script == ScriptPosition.Subscript ? ScriptPosition.Baseline : ScriptPosition.Subscript }); break;
                case 'K' when i + 6 < text.Length:
                    Look(font with { Color = Color(text.Substring(i + 1, 6)) });
                    i += 6;
                    break;
                case '"' when text.IndexOf('"', i + 1) is > 0 and var close:
                    Look(Named(font, text[(i + 1)..close]));
                    i = close;
                    break;
                default: break; // outline, shadow and codes nobody knows
            }
        }
        Flush();
        return parts;

        void Flush()
        {
            if (sb.Length > 0) parts[at].Runs.Add((sb.ToString(), font));
            sb.Clear();
        }

        void Look(CellFont f)
        {
            Flush();
            font = f;
        }

        void Part(int to)
        {
            Flush();
            at = to;
            font = normal;
        }
    }

    /// <summary>"Calibri,Bold Italic"; "-" keeps the font. Excel writes the style in the language it runs in.</summary>
    private static CellFont Named(CellFont font, string name)
    {
        var comma = name.LastIndexOf(',');
        string family = (comma < 0 ? name : name[..comma]).Trim(), style = comma < 0 ? "" : name[(comma + 1)..];
        bool Has(params string[] words) => words.Any(w => style.Contains(w, StringComparison.OrdinalIgnoreCase));
        return font with { Name = family is "" or "-" ? font.Name : family, Bold = Has("bold", "pogrub", "fett", "gras", "negrita"), Italic = Has("italic", "oblique", "kursyw", "pochyl", "kursiv", "italique", "cursiva") };
    }

    /// <summary>"FF0000", or a theme color with its tint in percent: "04+039".</summary>
    private static SheetColor Color(string code)
    {
        if (code[2] is '+' or '-' && int.TryParse(code.AsSpan(0, 2), out var theme) && int.TryParse(code.AsSpan(2), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var tint)) return SheetColor.Theme(theme, tint / 100.0);
        return uint.TryParse(code, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var rgb) ? SheetColor.Rgb(new Rgba(0xFF000000 | rgb)) : SheetColor.None;
    }
}
