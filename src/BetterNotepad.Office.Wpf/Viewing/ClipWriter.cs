using System.Globalization;
using System.Net;
using System.Text;
using BetterNotepad.Office.Rtf;

namespace BetterNotepad.Office.Wpf.Viewing;

/// <summary>Formatted text for the clipboard as other programs read it: HTML and RTF. The way back of <see cref="HtmlClip"/> and <see cref="RtfClip"/>: paragraphs, lists, tables; pictures only in RTF.</summary>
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
        Html(sb, content.Blocks, content.Inline);
        return sb.ToString();
    }

    private static void Html(StringBuilder sb, List<ClipBlock> blocks, bool inline)
    {
        var open = new Stack<string>();
        foreach (var block in blocks)
        {
            if (block is ClipTable t)
            {
                while (open.Count > 0) sb.Append("</").Append(open.Pop()).Append('>');
                Html(sb, t);
                continue;
            }
            var p = (ClipParagraph)block;
            if (inline)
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
    }

    private static void Html(StringBuilder sb, ClipTable t)
    {
        sb.Append("<table style=\"border-collapse:collapse\">");
        var grid = ClipGrid.Of(t);
        for (var r = 0; r < t.Rows.Count; r++)
        {
            sb.Append("<tr>");
            foreach (var (cell, column) in grid[r])
            {
                if (cell.Merged) continue;
                var tag = t.Rows[r].Header ? "th" : "td";
                sb.Append('<').Append(tag);
                if (cell.Span > 1) sb.Append(CultureInfo.InvariantCulture, $" colspan=\"{cell.Span}\"");
                if (ClipGrid.RowsOf(grid, r, column) is > 1 and var rows) sb.Append(CultureInfo.InvariantCulture, $" rowspan=\"{rows}\"");
                sb.Append(" style=\"");
                if (t.Borders) sb.Append("border:0.5pt solid #808080;");
                if (cell.Fill is { } fill) sb.Append("background:#").Append(fill.Hex).Append(';');
                sb.Append("vertical-align:").Append(cell.VAlign switch { ClipVAlign.Center => "middle", ClipVAlign.Bottom => "bottom", _ => "top" }).Append("\">");
                Html(sb, cell.Blocks, false);
                sb.Append("</").Append(tag).Append('>');
            }
            sb.Append("</tr>");
        }
        sb.Append("</table>");
    }

    private static void Html(StringBuilder sb, ClipParagraph p)
    {
        foreach (var r in p.Runs)
        {
            var l = r.Look;
            var link = l.Link is { Length: > 0 };
            if (link) sb.Append("<a href=\"").Append(WebUtility.HtmlEncode(l.Link)).Append("\">");
            sb.Append("<span style=\"");
            if (l.Font is { } font) sb.Append("font-family:'").Append(WebUtility.HtmlEncode(font)).Append("';");
            if (l.Size is { } size) sb.Append("font-size:").Append(N(size)).Append("pt;");
            if (l.Color is { } color) sb.Append("color:#").Append(color.Hex).Append(';');
            if (l.Bold) sb.Append("font-weight:bold;");
            if (l.Italic) sb.Append("font-style:italic;");
            if (l.Underline || l.Strike) sb.Append("text-decoration:").Append(l.Underline ? "underline" : "").Append(l.Underline && l.Strike ? " " : "").Append(l.Strike ? "line-through" : "").Append(';');
            if (l.Superscript || l.Subscript) sb.Append("vertical-align:").Append(l.Superscript ? "super;" : "sub;");
            // several spaces and tabs in a row are kept
            sb.Append("white-space:pre-wrap\">").Append(WebUtility.HtmlEncode(r.Text).Replace("\n", "<br>", StringComparison.Ordinal)).Append("</span>").Append(link ? "</a>" : "");
        }
    }

    // ───────────── RTF ─────────────

    public static string Rtf(ClipContent content)
    {
        var text = new RtfText("Calibri");
        var body = new StringBuilder();
        Rtf(body, text, content.Blocks, 0, content.Inline ? "" : "\\par");
        return "{\\rtf1\\ansi\\ansicpg1252\\deff0\\uc1" + text.Tables() + body + "}";
    }

    /// <param name="end">What ends the last paragraph.</param>
    private static void Rtf(StringBuilder body, RtfText text, List<ClipBlock> blocks, int depth, string end)
    {
        for (var i = 0; i < blocks.Count; i++)
        {
            var last = i == blocks.Count - 1;
            if (blocks[i] is ClipTable t)
            {
                Rtf(body, text, t, depth + 1);
                // a cell ends with a paragraph, not with a table
                if (last && depth > 0) body.Append(CultureInfo.InvariantCulture, $"\\pard\\intbl\\itap{depth}{end}\r\n");
                continue;
            }
            Start(body, depth);
            Rtf(body, text, (ClipParagraph)blocks[i]);
            body.Append(last ? end : "\\par").Append("\r\n");
        }
        if (blocks.Count > 0 || depth == 0) return;
        Start(body, depth);
        body.Append(end).Append("\r\n");

        static void Start(StringBuilder body, int depth)
        {
            body.Append("\\pard");
            if (depth > 0) body.Append(CultureInfo.InvariantCulture, $"\\intbl\\itap{depth}");
        }
    }

    private static void Rtf(StringBuilder body, RtfText text, ClipParagraph p)
    {
        body.Append(p.Align switch { ClipAlign.Center => "\\qc", ClipAlign.Right => "\\qr", ClipAlign.Justify => "\\qj", _ => "\\ql" });
        if (p.List != ClipList.None)
            body.Append(CultureInfo.InvariantCulture, $"\\fi-360\\li{360 * (p.Level + 1)}{{\\*\\pn\\pnlvl{(p.List == ClipList.Number ? "body\\pnstart1\\pndec{\\pntxta.}" : "blt{\\pntxtb\\'B7}")}}}");
        else
        {
            if (p.First is { } first) body.Append(CultureInfo.InvariantCulture, $"\\fi{Twips(first)}");
            if (p.Left is { } left) body.Append(CultureInfo.InvariantCulture, $"\\li{Twips(left)}");
            if (p.Right is { } right) body.Append(CultureInfo.InvariantCulture, $"\\ri{Twips(right)}");
        }
        if (p.Before is > 0) body.Append(CultureInfo.InvariantCulture, $"\\sb{Twips(p.Before.Value)}");
        if (p.After is > 0) body.Append(CultureInfo.InvariantCulture, $"\\sa{Twips(p.After.Value)}");
        if (p.Line is { } line && line != 1) body.Append(CultureInfo.InvariantCulture, $"\\sl{(int)Math.Round(line * 240)}\\slmult1");
        if (p.Heading > 0) body.Append(CultureInfo.InvariantCulture, $"\\outlinelevel{p.Heading - 1}");
        foreach (var r in p.Runs)
        {
            var l = r.Look;
            var link = l.Link is { Length: > 0 };
            if (link)
            {
                body.Append("{\\field{\\*\\fldinst{HYPERLINK \"");
                RtfText.Append(body, l.Link!.Replace("\"", "%22", StringComparison.Ordinal));
                body.Append("\"}}{\\fldrslt");
            }
            body.Append("{\\plain");
            // (headings of a copied text say their size only when it is not the usual one)
            body.Append(CultureInfo.InvariantCulture, $"\\f{(l.Font is { } font ? text.Font(font) : 0)}\\fs{(int)Math.Round((l.Size ?? p.Heading switch { 0 => 11, 1 => 20, 2 => 16, 3 => 14, _ => 12 }) * 2)}");
            if (l.Color is { } color) body.Append(CultureInfo.InvariantCulture, $"\\cf{text.Color(color)}");
            if (l.Background is { } ground) body.Append(CultureInfo.InvariantCulture, $"\\chshdng0\\chcbpat{text.Color(ground)}");
            if (l.Bold) body.Append("\\b");
            if (l.Italic) body.Append("\\i");
            if (l.Underline) body.Append("\\ul");
            if (l.Strike) body.Append("\\strike");
            if (l.Superscript) body.Append("\\super");
            if (l.Subscript) body.Append("\\sub");
            body.Append(' ');
            RtfText.Append(body, r.Text);
            if (r.Picture is { } picture) Rtf(body, picture);
            body.Append(link ? "}}}" : "}");
        }
    }

    private static int Twips(double points) => (int)Math.Round(points * 20);

    private static void Rtf(StringBuilder body, ClipPicture p)
    {
        var kind = p.Bytes switch { [0x89, (byte)'P', (byte)'N', (byte)'G', ..] => "pngblip", [0xFF, 0xD8, ..] => "jpegblip", _ => null };
        if (kind is null) return;
        body.Append("{\\pict\\").Append(kind);
        if (p is { Width: > 0, Height: > 0 }) body.Append(CultureInfo.InvariantCulture, $"\\picwgoal{Twips(p.Width.Value)}\\pichgoal{Twips(p.Height.Value)}");
        RtfText.Hex(body, p.Bytes);
        body.Append('}');
    }

    private static void Rtf(StringBuilder body, RtfText text, ClipTable t, int depth)
    {
        var grid = ClipGrid.Of(t);
        var edges = ClipGrid.Edges(t, grid);
        for (var r = 0; r < t.Rows.Count; r++)
        {
            if (grid[r].Count == 0) continue;
            var row = new StringBuilder("\\trowd\\trgaph108\\trleft0\\trpaddl108\\trpaddr108\\trpaddfl3\\trpaddfr3");
            if (t.Rows[r].Header) row.Append("\\trhdr");
            foreach (var (cell, column) in grid[r])
            {
                if (cell.Merged) row.Append("\\clvmrg");
                else if (ClipGrid.RowsOf(grid, r, column) > 1) row.Append("\\clvmgf");
                row.Append(cell.VAlign switch { ClipVAlign.Center => "\\clvertalc", ClipVAlign.Bottom => "\\clvertalb", _ => "\\clvertalt" });
                if (t.Borders)
                    foreach (var side in "tlbr") row.Append("\\clbrdr").Append(side).Append("\\brdrs\\brdrw10");
                if (cell.Fill is { } fill) row.Append(CultureInfo.InvariantCulture, $"\\clcbpat{text.Color(fill)}");
                row.Append(CultureInfo.InvariantCulture, $"\\cellx{edges[Math.Min(column + cell.Span, edges.Length - 1)]}");
            }
            if (depth == 1) body.Append(row).Append("\r\n");
            foreach (var (cell, _) in grid[r]) Rtf(body, text, cell.Blocks, depth, depth == 1 ? "\\cell" : "\\nestcell");
            if (depth == 1) body.Append("\\pard\\intbl\\row\r\n");
            else body.Append(CultureInfo.InvariantCulture, $"\\pard\\intbl\\itap{depth}{{\\*\\nesttableprops{row}\\nestrow}}{{\\nonesttables\\par}}\r\n");
        }
    }
}

/// <summary>Where the cells of a copied table stand: a cell over several rows is there again in each of them, marked as going on.</summary>
internal static class ClipGrid
{
    public static List<(ClipCell Cell, int Column)>[] Of(ClipTable t)
    {
        var rows = new List<(ClipCell, int)>[t.Rows.Count];
        // cells from above that reach down: column → (rows left, columns)
        var down = new SortedDictionary<int, (int Rows, int Span)>();
        for (var r = 0; r < rows.Length; r++)
        {
            rows[r] = [];
            var column = 0;
            var said = t.Rows[r].Cells.Exists(static c => c.Merged);
            void Above()
            {
                while (!said && down.TryGetValue(column, out var above))
                {
                    rows[r].Add((new ClipCell { Merged = true, Span = above.Span }, column));
                    if (above.Rows > 1) down[column] = (above.Rows - 1, above.Span);
                    else down.Remove(column);
                    column += above.Span;
                }
            }
            foreach (var c in t.Rows[r].Cells)
            {
                Above();
                rows[r].Add((c, column));
                if (c is { Rows: > 1, Merged: false }) down[column] = (Math.Min(c.Rows, rows.Length - r) - 1 is > 0 and var more ? more : 0, c.Span);
                if (down.TryGetValue(column, out var own) && own.Rows == 0) down.Remove(column);
                column += c.Span;
            }
            Above();
            // sources that say it in every row need no memory
            if (said) down.Clear();
        }
        return rows;
    }

    /// <summary>How many rows the cell at this place covers.</summary>
    public static int RowsOf(List<(ClipCell Cell, int Column)>[] grid, int row, int column)
    {
        var n = 1;
        while (row + n < grid.Length && grid[row + n].Exists(c => c.Column == column && c.Cell.Merged)) n++;
        return n;
    }

    /// <summary>The edges of the columns in twips; columns nobody measured share what a page has.</summary>
    public static int[] Edges(ClipTable t, List<(ClipCell Cell, int Column)>[] grid)
    {
        var count = grid.Max(static r => r.Count == 0 ? 0 : r[^1].Column + r[^1].Cell.Span);
        var widths = Enumerable.Range(0, count).Select(i => i < t.Widths.Count ? t.Widths[i] * 20 : 0).ToArray();
        foreach (var (cell, column) in grid.SelectMany(static r => r))
            if (cell is { Span: 1, Width: > 0 } && widths[column] <= 0) widths[column] = cell.Width * 20;
        var open = widths.Count(static w => w <= 0);
        var share = open == 0 ? 0 : Math.Max(600, (9000 - widths.Sum()) / open);
        var edges = new int[count + 1];
        double at = 0;
        for (var i = 0; i < count; i++) edges[i + 1] = (int)Math.Round(at += widths[i] > 0 ? widths[i] : share);
        return edges;
    }
}
