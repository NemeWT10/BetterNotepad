using System.Globalization;
using System.Net;
using System.Text;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Wpf.View.Clipboard;

/// <summary>Text and tables of a slide as HTML for other programs (Word, mail, browsers), with the look they have on the slide.</summary>
internal static class SlideHtml
{
    /// <summary>The bytes of the clipboard format: a header with places, then the page.</summary>
    public static byte[] ForClipboard(string fragment)
    {
        const string head = "Version:0.9\r\nStartHTML:{0:D10}\r\nEndHTML:{1:D10}\r\nStartFragment:{2:D10}\r\nEndFragment:{3:D10}\r\n", before = "<html><head><meta charset=\"utf-8\"></head><body><!--StartFragment-->", after = "<!--EndFragment--></body></html>";
        var start = string.Format(CultureInfo.InvariantCulture, head, 0, 0, 0, 0).Length;
        int from = start + before.Length, to = from + Encoding.UTF8.GetByteCount(fragment);
        return Encoding.UTF8.GetBytes(string.Format(CultureInfo.InvariantCulture, head, start, to + after.Length, from, to) + before + fragment + after);
    }

    public static void Write(StringBuilder sb, IReadOnlyList<TextParagraph> paragraphs, TextStyles styles)
    {
        var open = new Stack<string>();
        foreach (var p in paragraphs)
        {
            var look = styles.Of(p);
            var list = look.Bullet switch { NumberBullet => "ol", NoBullet => null, _ => "ul" };
            var depth = list is null ? 0 : look.Level + 1;
            while (open.Count > depth || open.Count == depth && depth > 0 && open.Peek() != list) sb.Append("</").Append(open.Pop()).Append('>');
            while (open.Count < depth)
            {
                open.Push(list!);
                sb.Append('<').Append(list).Append('>');
            }
            var align = look.Align switch { TextAlign.Center => "center", TextAlign.Right => "right", TextAlign.Justify => "justify", _ => "left" };
            sb.Append(list is null ? "<p" : "<li").Append(" style=\"margin:0;text-align:").Append(align).Append("\">");
            Runs(sb, p, styles);
            sb.Append(list is null ? "</p>" : "</li>");
        }
        while (open.Count > 0) sb.Append("</").Append(open.Pop()).Append('>');
    }

    private static void Runs(StringBuilder sb, TextParagraph p, TextStyles styles)
    {
        if (p.Length == 0) sb.Append("&nbsp;");
        var at = 0;
        foreach (var (end, props) in p.Spans)
        {
            var l = styles.Of(p, props);
            sb.Append(CultureInfo.InvariantCulture, $"<span style=\"font-family:'{WebUtility.HtmlEncode(l.Latin)}';font-size:{l.Size * (l.Baseline == 0 ? 1 : 0.66):0.#}pt;color:#{l.Color.Hex}");
            if (l.Bold) sb.Append(";font-weight:bold");
            if (l.Italic) sb.Append(";font-style:italic");
            if (l.Underline != "none" || l.Strike != "noStrike") sb.Append(";text-decoration:").Append(l.Underline != "none" ? "underline" : "").Append(l.Strike != "noStrike" ? " line-through" : "");
            if (l.Baseline != 0) sb.Append(";vertical-align:").Append(l.Baseline > 0 ? "super" : "sub");
            if (l.Highlight is { } h) sb.Append(";background:#").Append(h.Hex);
            // several spaces in a row are kept: code
            sb.Append(";white-space:pre-wrap\">");
            for (; at < end; at++)
                sb.Append(p.Text[at] switch
                {
                    TextParagraph.LineBreak => "<br>", TextParagraph.Object => p.ObjectAt(at) is FieldObject f ? WebUtility.HtmlEncode(f.Shown) : "", var c => WebUtility.HtmlEncode(c.ToString()),
                });
            sb.Append("</span>");
        }
    }

    public static void Write(StringBuilder sb, Table t, TableLook look)
    {
        sb.Append("<table style=\"border-collapse:collapse\">");
        for (var r = 0; r < t.Rows.Length; r++)
        {
            sb.Append("<tr>");
            for (var c = 0; c < t.Columns.Length; c++)
            {
                var cell = t[r, c];
                if (cell.IsCovered) continue;
                sb.Append("<td");
                if (cell.ColumnSpan > 1) sb.Append(CultureInfo.InvariantCulture, $" colspan=\"{cell.ColumnSpan}\"");
                if (cell.RowSpan > 1) sb.Append(CultureInfo.InvariantCulture, $" rowspan=\"{cell.RowSpan}\"");
                sb.Append(CultureInfo.InvariantCulture, $" style=\"border:1px solid #BFBFBF;padding:3px 7px;width:{t.Columns[c].Width / 12700.0:0}pt");
                if (look[r, c].Fill is Office.Drawing.SolidFill f) sb.Append(";background:#").Append(f.Color.Hex);
                sb.Append("\">");
                Write(sb, cell.Text.Paragraphs, look[r, c].Styles);
                sb.Append("</td>");
            }
            sb.Append("</tr>");
        }
        sb.Append("</table>");
    }
}
