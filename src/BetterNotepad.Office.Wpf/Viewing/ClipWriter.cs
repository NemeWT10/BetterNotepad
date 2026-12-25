using System.Globalization;
using System.Net;
using System.Text;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Office.Wpf.Viewing;

/// <summary>Formatted text for the clipboard as other programs read it: HTML and RTF. The way back of <see cref="HtmlClip"/> and <see cref="RtfClip"/>; paragraphs only.</summary>
internal static class ClipWriter
{
    private static string N(double v) => v.ToString("0.##", CultureInfo.InvariantCulture);

    // ───────────── HTML ─────────────

    /// <summary>The page with the header the clipboard format wants: places counted in bytes.</summary>
    public static string ForClipboard(string fragment)
    {
        const string head = "Version:0.9\r\nStartHTML:{0:D10}\r\nEndHTML:{1:D10}\r\nStartFragment:{2:D10}\r\nEndFragment:{3:D10}\r\n", before = "<html><head><meta charset=\"utf-8\"></head><body><!--StartFragment-->", after = "<!--EndFragment--></body></html>";
        var start = string.Format(CultureInfo.InvariantCulture, head, 0, 0, 0, 0).Length;
        int from = start + before.Length, to = from + Encoding.UTF8.GetByteCount(fragment);
        return string.Format(CultureInfo.InvariantCulture, head, start, to + after.Length, from, to) + before + fragment + after;
    }

    public static string Html(ClipContent content)
    {
        var sb = new StringBuilder();
        var open = new Stack<string>();
        foreach (var p in content.Blocks.OfType<ClipParagraph>())
        {
            if (content.Inline)
            {
                Html(sb, p);
                continue;
            }
            var list = p.List switch { ClipList.Number => "ol", ClipList.Bullet => "ul", _ => null };
            var depth = list is null ? 0 : p.Level + 1;
            while (open.Count > depth || open.Count == depth && depth > 0 && open.Peek() != list) sb.Append("</").Append(open.Pop()).Append('>');
            while (open.Count < depth)
            {
                open.Push(list!);
                sb.Append('<').Append(list).Append('>');
            }
            sb.Append(list is null ? "<p" : "<li").Append(" style=\"margin:0;text-align:").Append(p.Align switch { ClipAlign.Center => "center", ClipAlign.Right => "right", ClipAlign.Justify => "justify", _ => "left" }).Append("\">");
            if (p.Runs.Count == 0) sb.Append("&nbsp;");
            Html(sb, p);
            sb.Append(list is null ? "</p>" : "</li>");
        }
        while (open.Count > 0) sb.Append("</").Append(open.Pop()).Append('>');
        return sb.ToString();
    }

    private static void Html(StringBuilder sb, ClipParagraph p)
    {
        foreach (var r in p.Runs)
        {
            var l = r.Look;
            sb.Append("<span style=\"");
            if (l.Font is { } font) sb.Append("font-family:'").Append(WebUtility.HtmlEncode(font)).Append("';");
            if (l.Size is { } size) sb.Append("font-size:").Append(N(size)).Append("pt;");
            if (l.Color is { } color) sb.Append("color:#").Append(color.Hex).Append(';');
            if (l.Bold) sb.Append("font-weight:bold;");
            if (l.Italic) sb.Append("font-style:italic;");
            if (l.Underline || l.Strike) sb.Append("text-decoration:").Append(l.Underline ? "underline" : "").Append(l.Underline && l.Strike ? " " : "").Append(l.Strike ? "line-through" : "").Append(';');
            if (l.Superscript || l.Subscript) sb.Append("vertical-align:").Append(l.Superscript ? "super;" : "sub;");
            // several spaces and tabs in a row are kept
            sb.Append("white-space:pre-wrap\">").Append(WebUtility.HtmlEncode(r.Text).Replace("\n", "<br>", StringComparison.Ordinal)).Append("</span>");
        }
    }

    // ───────────── RTF ─────────────

    public static string Rtf(ClipContent content)
    {
        var fonts = new List<string> { "Calibri" };
        var colors = new List<Rgba>();
        static int Index<T>(List<T> list, T value)
        {
            if (list.IndexOf(value) is >= 0 and var i) return i;
            list.Add(value);
            return list.Count - 1;
        }
        var body = new StringBuilder();
        var all = content.Blocks.OfType<ClipParagraph>().ToArray();
        for (var i = 0; i < all.Length; i++)
        {
            var p = all[i];
            body.Append("\\pard").Append(p.Align switch { ClipAlign.Center => "\\qc", ClipAlign.Right => "\\qr", ClipAlign.Justify => "\\qj", _ => "\\ql" });
            if (p.List != ClipList.None)
                body.Append(CultureInfo.InvariantCulture, $"\\fi-360\\li{360 * (p.Level + 1)}{{\\*\\pn\\pnlvl{(p.List == ClipList.Number ? "body\\pnstart1\\pndec{\\pntxta.}" : "blt{\\pntxtb\\'B7}")}}}");
            foreach (var r in p.Runs)
            {
                var l = r.Look;
                body.Append("{\\plain");
                body.Append(CultureInfo.InvariantCulture, $"\\f{(l.Font is { } font ? Index(fonts, font) : 0)}\\fs{(int)Math.Round((l.Size ?? 11) * 2)}");
                if (l.Color is { } color) body.Append(CultureInfo.InvariantCulture, $"\\cf{Index(colors, color) + 1}");
                if (l.Bold) body.Append("\\b");
                if (l.Italic) body.Append("\\i");
                if (l.Underline) body.Append("\\ul");
                if (l.Strike) body.Append("\\strike");
                if (l.Superscript) body.Append("\\super");
                if (l.Subscript) body.Append("\\sub");
                body.Append(' ');
                Text(body, r.Text);
                body.Append('}');
            }
            if (i < all.Length - 1 || !content.Inline) body.Append("\\par\r\n");
        }
        var sb = new StringBuilder("{\\rtf1\\ansi\\deff0\\uc1{\\fonttbl");
        for (var i = 0; i < fonts.Count; i++)
        {
            sb.Append(CultureInfo.InvariantCulture, $"{{\\f{i}\\fnil ");
            Text(sb, fonts[i].Replace(";", "", StringComparison.Ordinal));
            sb.Append(";}");
        }
        sb.Append("}{\\colortbl;");
        foreach (var c in colors) sb.Append(CultureInfo.InvariantCulture, $"\\red{c.R}\\green{c.G}\\blue{c.B};");
        return sb.Append("}\r\n").Append(body).Append('}').ToString();
    }

    private static void Text(StringBuilder sb, string text)
    {
        foreach (var c in text)
            switch (c)
            {
                case '\\' or '{' or '}': sb.Append('\\').Append(c); break;
                case '\n': sb.Append("\\line "); break;
                case '\t': sb.Append("\\tab "); break;
                case >= ' ' and < '\u0080': sb.Append(c); break;
                case >= '\u0080': sb.Append(CultureInfo.InvariantCulture, $"\\u{(short)c}?"); break;
            }
    }
}
