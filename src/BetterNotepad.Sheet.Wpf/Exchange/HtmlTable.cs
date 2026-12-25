using System.Globalization;
using System.Net;
using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Sheet.Wpf.Exchange;

/// <summary>A table taken from the clipboard: texts to type into cells and the looks that came with them.</summary>
internal sealed class PastedTable(int rows, int columns)
{
    public string?[,] Texts { get; } = new string?[rows, columns];
    public PastedLook?[,] Looks { get; } = new PastedLook?[rows, columns];
    public List<CellRange> Merges { get; } = [];
    /// <summary>There is more than the table: text around it, or another one.</summary>
    public bool HasTextBeside { get; init; }
    public int Rows => rows;
    public int Columns => columns;
}

/// <summary>The part of a look other programs agree on.</summary>
internal sealed record PastedLook
{
    public bool Bold { get; init; }
    public bool Italic { get; init; }
    public bool Underline { get; init; }
    public bool Strike { get; init; }
    public Rgba? Color { get; init; }
    public Rgba? Fill { get; init; }
    public HorizontalAlign? Align { get; init; }
    public string? NumberFormat { get; init; }

    public CellStyle Over(CellStyle s)
    {
        var f = s.Font with { Bold = Bold, Italic = Italic, Strike = Strike, Underline = Underline ? UnderlineKind.Single : UnderlineKind.None };
        if (Color is { } c) f = f with { Color = SheetColor.Rgb(c) };
        s = s with { Font = f };
        if (Fill is { } b) s = s with { Fill = CellFill.Solid(SheetColor.Rgb(b)) };
        if (Align is { } a) s = s with { Alignment = s.Alignment with { Horizontal = a } };
        return NumberFormat is { } n ? s.WithFormat(n) : s;
    }
}

/// <summary>Cells as an HTML table other programs paste well (Word, Google Docs, Excel), and tables of other programs as cells.</summary>
internal static class HtmlTable
{
    // ───────────── writing ─────────────

    /// <summary>The clipboard form ("CF_HTML") of a block of cells, hidden rows and columns left out.</summary>
    public static string Write(SheetContent content, IReadOnlyList<int> rows, IReadOnlyList<int> columns)
    {
        var body = new StringBuilder(rows.Count * columns.Count * 60);
        var palette = content.Palette;
        body.Append("<table border=0 cellpadding=0 cellspacing=0 style='border-collapse:collapse'>");
        foreach (var c in columns) body.Append("<col width=").Append((int)content.Columns.BaseSize(c)).Append('>');
        int[] cs = [.. columns];
        var looks = new CellPaint?[cs.Length];
        foreach (var row in rows)
        {
            body.Append("<tr height=").Append((int)content.Rows.BaseSize(row)).Append('>');
            Array.Clear(looks);
            content.Row(row, cs, looks);
            for (var i = 0; i < cs.Length; i++)
            {
                var merge = content.MergeAt(row, cs[i]);
                if (merge is { } m && (m.Top != row && rows[0] <= m.Top || m.Left != cs[i] && cs[0] <= m.Left)) continue;
                body.Append("<td");
                if (merge is { } span)
                {
                    int down = rows.Count(r => r >= span.Top && r <= span.Bottom), across = cs.Count(c => c >= span.Left && c <= span.Right);
                    if (down > 1) body.Append(" rowspan=").Append(down);
                    if (across > 1) body.Append(" colspan=").Append(across);
                }
                var look = looks[i];
                var value = content.Sheet.Value(row, cs[i]);
                if (value.Kind == ValueKind.Number) body.Append(" x:num=\"").Append(value.Number.ToString("R", CultureInfo.InvariantCulture)).Append('"');
                body.Append(" style=\"");
                Style(body, look?.Style ?? content.Sheet.Style(row, cs[i]), look, palette);
                body.Append("\">");
                if (look is { Rich: { } rich })
                    foreach (var run in rich.Runs)
                    {
                        body.Append("<span style=\"");
                        if (run.Font is { } f) Font(body, f, palette);
                        body.Append("\">").Append(Text(run.Text)).Append("</span>");
                    }
                else if (look is { Text.Length: > 0 }) body.Append(Text(look.Text));
                body.Append("</td>");
            }
            body.Append("</tr>");
        }
        body.Append("</table>");
        return Wrap(body.ToString());
    }

    private static string Text(string s) => WebUtility.HtmlEncode(s).Replace("\n", "<br>");

    private static void Style(StringBuilder b, CellStyle s, CellPaint? look, Palette palette)
    {
        Font(b, s.Font, palette);
        if (look?.Color is { } c) b.Append("color:#").Append(c.Hex).Append(';');
        var fill = look?.ScaleColor ?? (s.Fill is { Gradient: null, Pattern: not FillPattern.None } f ? palette.Resolve(f.Foreground) : null);
        if (fill is { } g) b.Append("background:#").Append(g.Hex).Append(';');
        var align = s.Alignment.Horizontal switch
        {
            HorizontalAlign.Left => "left", HorizontalAlign.Center or HorizontalAlign.CenterContinuous => "center", HorizontalAlign.Right => "right",
                HorizontalAlign.Justify or HorizontalAlign.Distributed => "justify",
            _ => look?.Kind switch { LookKind.Number => "right", LookKind.Logical => "center", _ => null },
        };
        if (align is not null) b.Append("text-align:").Append(align).Append(';');
        b.Append("vertical-align:").Append(s.Alignment.Vertical switch { VerticalAlign.Top => "top", VerticalAlign.Center => "middle", _ => "bottom" }).Append(';');
        if (!s.Alignment.Wrap) b.Append("white-space:nowrap;");
        if (s.Alignment.Indent > 0) b.Append("padding-left:").Append(s.Alignment.Indent * 9).Append("px;");
        Line(b, "top", s.Border.Top, palette);
        Line(b, "right", s.Border.Right, palette);
        Line(b, "bottom", s.Border.Bottom, palette);
        Line(b, "left", s.Border.Left, palette);
        if (s.NumberFormat != "General") b.Append("mso-number-format:'").Append(Escape(s.NumberFormat)).Append("';");
    }

    private static void Font(StringBuilder b, CellFont f, Palette palette)
    {
        b.Append("font-family:'").Append(WebUtility.HtmlEncode(f.Name.Replace("'", ""))).Append("';font-size:").Append(f.Size.ToString("0.##", CultureInfo.InvariantCulture)).Append("pt;");
        if (f.Bold) b.Append("font-weight:bold;");
        if (f.Italic) b.Append("font-style:italic;");
        if (f.Underline != UnderlineKind.None || f.Strike) b.Append("text-decoration:").Append(f.Underline != UnderlineKind.None ? "underline" : "").Append(f.Strike ? " line-through"
            : "").Append(';');
        if (f.Script != ScriptPosition.Baseline) b.Append("vertical-align:").Append(f.Script == ScriptPosition.Superscript ? "super" : "sub").Append(';');
        if (palette.Resolve(f.Color) is { } c) b.Append("color:#").Append(c.Hex).Append(';');
    }

    private static void Line(StringBuilder b, string side, BorderLine l, Palette palette)
    {
        if (!l.IsSet) return;
        var (width, style) = l.Kind switch
        {
            LineKind.Hair => (".5pt", "dotted"), LineKind.Dotted => (".5pt", "dotted"), LineKind.Dashed or LineKind.DashDot or LineKind.DashDotDot => (".5pt", "dashed"),
                LineKind.Medium => ("1pt", "solid"),
            LineKind.MediumDashed or LineKind.MediumDashDot or LineKind.MediumDashDotDot or LineKind.SlantDashDot => ("1pt", "dashed"), LineKind.Thick => ("1.5pt", "solid"),
                LineKind.Double => ("2pt", "double"), _ => (".5pt", "solid"),
        };
        b.Append("border-").Append(side).Append(':').Append(width).Append(' ').Append(style).Append(" #").Append((palette.Resolve(l.Color) ?? Rgba.Black).Hex).Append(';');
    }

    /// <summary>Excel's way to put a format code into a style.</summary>
    private static string Escape(string code)
    {
        var b = new StringBuilder(code.Length + 8);
        foreach (var c in code)
            if (char.IsAsciiLetterOrDigit(c)) b.Append(c);
            else if (c == '"') b.Append("\\0022");
            else if (c == '\'') b.Append("\\0027");
            else if (c < 0x80) b.Append('\\').Append(c);
            else b.Append('\\').Append(((int)c).ToString("X4", CultureInfo.InvariantCulture));
        return WebUtility.HtmlEncode(b.ToString());
    }

    private static string Unescape(string s)
    {
        s = s.Trim().Trim('\'', '"');
        var b = new StringBuilder(s.Length);
        for (var i = 0; i < s.Length; i++)
        {
            if (s[i] != '\\' || i + 1 >= s.Length)
            {
                b.Append(s[i]);
                continue;
            }
            if (i + 4 < s.Length && int.TryParse(s.AsSpan(i + 1, 4), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var code))
            {
                b.Append((char)code);
                i += 4;
            }
            else b.Append(s[++i]);
        }
        return b.ToString();
    }

    /// <summary>The header with byte offsets the clipboard format wants.</summary>
    private static string Wrap(string table)
    {
        const string head = "Version:1.0\r\nStartHTML:{0:0000000000}\r\nEndHTML:{1:0000000000}\r\nStartFragment:{2:0000000000}\r\nEndFragment:{3:0000000000}\r\n";
        const string open = "<html xmlns:x=\"urn:schemas-microsoft-com:office:excel\"><head><meta charset=utf-8></head><body>\r\n<!--StartFragment-->", close = "<!--EndFragment-->\r\n</body></html>";
        var start = string.Format(CultureInfo.InvariantCulture, head, 0, 0, 0, 0).Length;
        int from = start + Encoding.UTF8.GetByteCount(open), to = from + Encoding.UTF8.GetByteCount(table);
        return string.Format(CultureInfo.InvariantCulture, head, start, to + Encoding.UTF8.GetByteCount(close), from, to) + open + table + close;
    }

    // ───────────── reading ─────────────

    private readonly record struct Tag(string Name, bool Closes, string Attributes);

    /// <summary>The first table of an HTML text; null when it has none. Forgiving: whatever is not understood is text or nothing.</summary>
    public static PastedTable? Read(string html)
    {
        if (html.StartsWith("Version:", StringComparison.OrdinalIgnoreCase))
        {
            var at = html.IndexOf('<');
            if (at < 0) return null;
            html = html[at..];
        }
        var classes = Classes(html);
        var from = html.IndexOf("<table", StringComparison.OrdinalIgnoreCase);
        if (from < 0) return null;
        var cells = new Dictionary<(int, int), (string Text, PastedLook? Look)>();
        var taken = new HashSet<(int, int)>();
        List<CellRange> merges = [];
        int row = -1, column = 0, rows = 0, columns = 0, depth = 0;
        StringBuilder? text = null;
        (int Row, int Column) current = default;
        PastedLook? look = null;
        string? number = null;
        int skip = 0, behind = html.Length;

        void Finish()
        {
            if (text is null) return;
            var t = number ?? text.ToString().Trim(' ', '\r', '\n', '\t', '\u00A0');
            cells[current] = (t, look == new PastedLook() ? null : look);
            text = null;
            number = null;
        }

        for (var i = from; i < html.Length;)
        {
            if (html[i] != '<')
            {
                var next = html.IndexOf('<', i);
                if (next < 0) next = html.Length;
                if (text is not null && skip == 0) Append(text, WebUtility.HtmlDecode(html[i..next]));
                i = next;
                continue;
            }
            if (string.CompareOrdinal(html, i, "<!--", 0, 4) == 0)
            {
                var end = html.IndexOf("-->", i, StringComparison.Ordinal);
                i = end < 0 ? html.Length : end + 3;
                continue;
            }
            var close = Closing(html, i);
            var tag = Parse(html.AsSpan(i + 1, close - i - 1));
            i = close + 1;
            switch (tag.Name)
            {
                case "style" or "script" or "head": skip += tag.Closes ? -1 : 1; break;
                case "table":
                    depth += tag.Closes ? -1 : 1;
                    if (depth <= 0)
                    {
                        Finish();
                        behind = i;
                        i = html.Length;
                    }
                    break;
                case "tr" when depth == 1:
                    Finish();
                    if (tag.Closes) break;
                    row++;
                    column = 0;
                    break;
                case "td" or "th" when depth == 1:
                    Finish();
                    if (tag.Closes) break;
                    if (row < 0) row = 0;
                    while (taken.Contains((row, column))) column++;
                    int down = Math.Clamp(Number(tag.Attributes, "rowspan"), 1, 5000), across = Math.Clamp(Number(tag.Attributes, "colspan"), 1, 2000);
                    if (row >= CellRef.MaxRows || column >= CellRef.MaxColumns) break;
                    for (var r = 0; r < down; r++)
                        for (var c = 0; c < across; c++) taken.Add((row + r, column + c));
                    if (down > 1 || across > 1) merges.Add(new CellRange(row, column, row + down - 1, column + across - 1));
                    current = (row, column);
                    rows = Math.Max(rows, row + down);
                    columns = Math.Max(columns, column + across);
                    column += across;
                    text = new StringBuilder();
                    look = LookOf(tag, classes, new PastedLook { Bold = tag.Name == "th" });
                    // the exact number behind the shown text
                    if (Attribute(tag.Attributes, "x:num") is { Length: > 0 } exact && double.TryParse(exact, NumberStyles.Float, CultureInfo.InvariantCulture, out var v)) number = v.ToString("R",
                        CultureInfo.CurrentCulture);
                    break;
                case "br" when text is not null: text.Append('\n'); break;
                case "p" or "div" or "li" when text is { Length: > 0 } && !tag.Closes && text[^1] != '\n': text.Append('\n'); break;
                case "b" or "strong" when look is not null && text is { Length: 0 } && !tag.Closes: look = look with { Bold = true }; break;
                case "i" or "em" when look is not null && text is { Length: 0 } && !tag.Closes: look = look with { Italic = true }; break;
                case "u" when look is not null && text is { Length: 0 } && !tag.Closes: look = look with { Underline = true }; break;
                case "s" or "strike" or "del" when look is not null && text is { Length: 0 } && !tag.Closes: look = look with { Strike = true }; break;
                case "span" or "font" or "a" when look is not null && text is { Length: 0 } && !tag.Closes: look = LookOf(tag, classes, look); break;
            }
        }
        Finish();
        if (rows == 0 || columns == 0) return null;
        var table = new PastedTable(rows, columns) { HasTextBeside = HasText(html, 0, from) || HasText(html, behind, html.Length) };
        foreach (var ((r, c), (t, l)) in cells)
        {
            table.Texts[r, c] = t;
            table.Looks[r, c] = l;
        }
        table.Merges.AddRange(merges);
        return table;

        // line ends and runs of blanks in the source are one blank
        static void Append(StringBuilder to, string s)
        {
            foreach (var c in s)
                if (c is ' ' or '\t' or '\r' or '\n')
                {
                    if (to.Length > 0 && to[^1] is not (' ' or '\n')) to.Append(' ');
                }
                else to.Append(c);
        }
    }

    /// <summary>Something one can read stands in this part of the page, inside of what was copied.</summary>
    private static bool HasText(string html, int from, int to)
    {
        const string start = "<!--StartFragment-->", end = "<!--EndFragment-->";
        if (html.IndexOf("<body", StringComparison.OrdinalIgnoreCase) is > 0 and var body) from = Math.Max(from, body);
        if (html.IndexOf(start, StringComparison.Ordinal) is > 0 and var first) from = Math.Max(from, first + start.Length);
        if (html.IndexOf(end, StringComparison.Ordinal) is > 0 and var last) to = Math.Min(to, last);
        var skip = 0;
        for (var i = from; i < to;)
        {
            if (html[i] != '<')
            {
                var next = html.IndexOf('<', i, to - i);
                if (next < 0) next = to;
                if (skip == 0 && !string.IsNullOrWhiteSpace(WebUtility.HtmlDecode(html[i..next]))) return true;
                i = next;
            }
            else if (string.CompareOrdinal(html, i, "<!--", 0, 4) == 0) i = html.IndexOf("-->", i, StringComparison.Ordinal) is > 0 and var over ? over + 3 : to;
            else
            {
                var close = Closing(html, i);
                if (Parse(html.AsSpan(i + 1, close - i - 1)) is { Name: "style" or "script" or "head" or "title" } tag) skip = Math.Max(0, skip + (tag.Closes ? -1 : 1));
                i = close + 1;
            }
        }
        return false;
    }

    /// <summary>The ">" that ends a tag: not one inside quotes.</summary>
    private static int Closing(string html, int from)
    {
        var quote = '\0';
        for (var i = from + 1; i < html.Length; i++)
        {
            var c = html[i];
            if (quote != '\0')
            {
                if (c == quote) quote = '\0';
            }
            else if (c is '"' or '\'') quote = c;
            else if (c == '>') return i;
        }
        return html.Length - 1;
    }

    private static Tag Parse(ReadOnlySpan<char> s)
    {
        var closes = s.Length > 0 && s[0] == '/';
        if (closes) s = s[1..];
        var end = 0;
        while (end < s.Length && !char.IsWhiteSpace(s[end]) && s[end] != '/') end++;
        return new Tag(s[..end].ToString().ToLowerInvariant(), closes, s[end..].ToString());
    }

    private static string? Attribute(string attributes, string name)
    {
        for (var i = 0; (i = attributes.IndexOf(name, i, StringComparison.OrdinalIgnoreCase)) >= 0; i += name.Length)
        {
            if (i > 0 && !char.IsWhiteSpace(attributes[i - 1])) continue;
            var at = i + name.Length;
            while (at < attributes.Length && char.IsWhiteSpace(attributes[at])) at++;
            if (at >= attributes.Length || attributes[at] != '=') continue;
            at++;
            while (at < attributes.Length && char.IsWhiteSpace(attributes[at])) at++;
            if (at >= attributes.Length) return "";
            if (attributes[at] is '"' or '\'' && attributes.IndexOf(attributes[at], at + 1) is > 0 and var q) return WebUtility.HtmlDecode(attributes[(at + 1)..q]);
            var end = at;
            while (end < attributes.Length && !char.IsWhiteSpace(attributes[end])) end++;
            return attributes[at..end];
        }
        return null;
    }

    private static int Number(string attributes, string name) => int.TryParse(Attribute(attributes, name), NumberStyles.Integer, CultureInfo.InvariantCulture, out var n) ? n : 1;

    private static PastedLook LookOf(Tag tag, Dictionary<string, string> classes, PastedLook start)
    {
        var look = start;
        if (Attribute(tag.Attributes, "bgcolor") is { } bg && ColorOf(bg) is { } fill) look = look with { Fill = fill };
        if (Attribute(tag.Attributes, "color") is { } fg && ColorOf(fg) is { } ink) look = look with { Color = ink };
        if (Attribute(tag.Attributes, "align") is { } align) look = look with { Align = AlignOf(align) };
        foreach (var name in (Attribute(tag.Attributes, "class") ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries))
            if (classes.TryGetValue(name, out var css)) look = Css(look, css);
        return Attribute(tag.Attributes, "style") is { } own ? Css(look, own) : look;
    }

    private static HorizontalAlign? AlignOf(string s) => s.Trim().ToLowerInvariant() switch { "left" => HorizontalAlign.Left, "center" => HorizontalAlign.Center, "right" => HorizontalAlign.Right,
        "justify" => HorizontalAlign.Justify, _ => null };

    private static PastedLook Css(PastedLook look, string css)
    {
        foreach (var part in SplitCss(css))
        {
            var colon = part.IndexOf(':');
            if (colon < 0) continue;
            string name = part[..colon].Trim().ToLowerInvariant(), value = part[(colon + 1)..].Trim();
            switch (name)
            {
                case "font-weight": look = look with { Bold = value.StartsWith("bold", StringComparison.OrdinalIgnoreCase) || int.TryParse(value, out var w) && w >= 600 }; break;
                case "font-style": look = look with { Italic = value.Contains("italic", StringComparison.OrdinalIgnoreCase) }; break;
                case "text-decoration" or "text-decoration-line": look = look with { Underline = value.Contains("underline", StringComparison.OrdinalIgnoreCase),
                    Strike = value.Contains("line-through", StringComparison.OrdinalIgnoreCase) }; break;
                case "color" when ColorOf(value) is { } c: look = look with { Color = c }; break;
                case "background" or "background-color" when ColorOf(value) is { } b: look = look with { Fill = b }; break;
                case "text-align": look = look with { Align = AlignOf(value) ?? look.Align }; break;
                case "mso-number-format":
                    var code = Unescape(value);
                    if (code.Length > 0 && !code.Equals("General", StringComparison.OrdinalIgnoreCase)) look = look with { NumberFormat = Named(code) };
                    break;
            }
        }
        return look;
    }

    /// <summary>Excel's names for its own formats in HTML.</summary>
    private static string? Named(string code) => code switch
    {
        "Fixed" => "0.00", "Standard" => "#,##0.00", "Percent" => "0.00%", "Scientific" => "0.00E+00", "Short Date" => "m/d/yyyy", "Short Time" => "h:mm", "Medium Date" => "d-mmm-yy",
            "Long Time" => "h:mm:ss AM/PM", "@" => "@",
        _ => code.All(char.IsLetter) && code.Length > 4 ? null : code,
    };

    private static IEnumerable<string> SplitCss(string css)
    {
        var from = 0;
        var quote = '\0';
        for (var i = 0; i < css.Length; i++)
        {
            var c = css[i];
            if (quote != '\0')
            {
                if (c == quote) quote = '\0';
            }
            else if (c is '"' or '\'') quote = c;
            else if (c == ';' && (i == 0 || css[i - 1] != '\\'))
            {
                yield return css[from..i];
                from = i + 1;
            }
        }
        if (from < css.Length) yield return css[from..];
    }

    /// <summary>".xl65 { … }" of a style sheet: where Excel puts all looks.</summary>
    private static Dictionary<string, string> Classes(string html)
    {
        var found = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        // Excel writes several: the first one is about drawings when the sheet has any
        for (var from = 0; (from = html.IndexOf("<style", from, StringComparison.OrdinalIgnoreCase)) >= 0;)
        {
            var end = html.IndexOf("</style", from, StringComparison.OrdinalIgnoreCase);
            if (end < 0) end = html.Length;
            for (var i = html.IndexOf('.', from); i >= 0 && i < end; i = html.IndexOf('.', i + 1))
            {
                var name = i + 1;
                while (name < end && (char.IsLetterOrDigit(html[name]) || html[name] is '_' or '-')) name++;
                var open = name;
                while (open < end && char.IsWhiteSpace(html[open])) open++;
                if (open >= end || html[open] != '{' || name == i + 1) continue;
                var close = html.IndexOf('}', open);
                if (close < 0) break;
                found[html[(i + 1)..name]] = html[(open + 1)..close].Replace("\r", "").Replace("\n", " ").Replace("\t", " ");
                i = close;
            }
            from = end;
        }
        return found;
    }

    private static Rgba? ColorOf(string s)
    {
        s = s.Trim();
        var space = s.StartsWith("rgb", StringComparison.OrdinalIgnoreCase) ? -1 : s.IndexOf(' ');
        if (space > 0) s = s[..space];
        if (s.StartsWith('#'))
        {
            if (s.Length == 4) s = $"#{s[1]}{s[1]}{s[2]}{s[2]}{s[3]}{s[3]}";
            return Rgba.Parse(s);
        }
        if (s.StartsWith("rgb", StringComparison.OrdinalIgnoreCase))
        {
            var numbers = s[(s.IndexOf('(') + 1)..].TrimEnd(')').Split([',', ' ', '/'], StringSplitOptions.RemoveEmptyEntries);
            if (numbers.Length < 3 || !byte.TryParse(numbers[0], out var r) || !byte.TryParse(numbers[1], out var g) || !byte.TryParse(numbers[2], out var b)) return null;
            return numbers.Length > 3 && numbers[3] is "0" or "0.0" ? null : Rgba.From(255, r, g, b);
        }
        return s.ToLowerInvariant() switch
        {
            "black" or "windowtext" => Rgba.Black, "white" => Rgba.White, "red" => new(0xFFFF0000), "green" => new(0xFF008000), "blue" => new(0xFF0000FF), "yellow" => new(0xFFFFFF00),
                "gray" or "grey" => new(0xFF808080),
            "silver" => new(0xFFC0C0C0), "navy" => new(0xFF000080), "maroon" => new(0xFF800000), "orange" => new(0xFFFFA500), "purple" => new(0xFF800080), "teal" => new(0xFF008080), _ => (Rgba?)null,
        };
    }
}

/// <summary>Cells as text with tabs, the form every program understands, and back.</summary>
internal static class TabbedText
{
    public static string Write(SheetContent content, IReadOnlyList<int> rows, IReadOnlyList<int> columns)
    {
        var b = new StringBuilder(rows.Count * columns.Count * 8);
        foreach (var row in rows)
        {
            for (var i = 0; i < columns.Count; i++)
            {
                if (i > 0) b.Append('\t');
                b.Append(Quoted(content.Sheet.Text(row, columns[i]).Text));
            }
            b.Append("\r\n");
        }
        return b.ToString();
    }

    /// <summary>Only what would break the rows stands in quotes.</summary>
    private static string Quoted(string s) => s.AsSpan().IndexOfAny('\t', '\n', '\r') < 0 && !s.StartsWith('"') ? s : "\"" + s.Replace("\"", "\"\"") + "\"";

    public static string?[,] Read(string text)
    {
        List<List<string>> rows = [];
        var row = new List<string>();
        var cell = new StringBuilder();
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (c == '"' && cell.Length == 0 && Closes(text, i, out var end))
            {
                cell.Append(text[(i + 1)..end].Replace("\"\"", "\""));
                i = end;
            }
            else if (c == '\t') Next();
            else if (c is '\r' or '\n')
            {
                if (c == '\r' && i + 1 < text.Length && text[i + 1] == '\n') i++;
                Next();
                rows.Add(row);
                row = [];
            }
            else cell.Append(c);
        }
        if (cell.Length > 0 || row.Count > 0)
        {
            Next();
            rows.Add(row);
        }
        var columns = rows.Count == 0 ? 0 : Math.Min(CellRef.MaxColumns, rows.Max(r => r.Count));
        var table = new string?[Math.Min(rows.Count, CellRef.MaxRows), columns];
        for (var r = 0; r < table.GetLength(0); r++)
            for (var c = 0; c < Math.Min(columns, rows[r].Count); c++) table[r, c] = rows[r][c];
        return table;

        void Next()
        {
            row.Add(cell.ToString());
            cell.Clear();
        }
    }

    /// <summary>A quote only counts when its partner stands before a tab, a line end or the end.</summary>
    private static bool Closes(string s, int from, out int end)
    {
        for (end = from + 1; end < s.Length; end++)
        {
            if (s[end] != '"') continue;
            if (end + 1 < s.Length && s[end + 1] == '"')
            {
                end++;
                continue;
            }
            return end + 1 >= s.Length || s[end + 1] is '\t' or '\r' or '\n';
        }
        return false;
    }
}
