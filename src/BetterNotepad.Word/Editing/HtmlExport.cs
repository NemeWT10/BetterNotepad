using System.Globalization;
using System.Net;
using System.Text;
using BetterNotepad.Office.Package;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

/// <summary>
/// Blocks as HTML other programs paste well: real headings, lists, tables and links, formatting as inline styles, pictures as data
/// addresses. No classes, no style sheet.
/// </summary>
internal sealed class HtmlExport(WordDocument d, OfficePackage package, string part, IReadOnlyDictionary<Block, string> labels)
{
    private readonly StringBuilder _o = new();
    private readonly Stack<string> _lists = new();
    private IReadOnlyDictionary<int, string>? _footnotes, _endnotes;

    public string Of(IReadOnlyList<Block> blocks)
    {
        Blocks(blocks, null);
        return _o.ToString();
    }

    private void Blocks(IReadOnlyList<Block> blocks, TableContext? table)
    {
        var depth = _lists.Count;
        foreach (var b in blocks)
            switch (b)
            {
                case Paragraph p: Paragraph(p, table, depth); break;
                case Table t:
                    CloseLists(depth);
                    Table(t);
                    break;
            }
        CloseLists(depth);
    }

    private static string N(double v) => Math.Round(v, 2).ToString(CultureInfo.InvariantCulture);

    private void CloseLists(int to)
    {
        while (_lists.Count > to) _o.Append("</li></").Append(_lists.Pop()).Append('>');
    }

    // ───────────── paragraphs ─────────────

    private void Paragraph(Paragraph p, TableContext? table, int depth)
    {
        var f = d.Styles.Resolve(p.Props, table);
        var css = new StringBuilder();
        css.Append(f.Align switch { ParaAlign.Center => "text-align:center;", ParaAlign.Right => "text-align:right;", ParaAlign.Justify or ParaAlign.Distribute => "text-align:justify;", _ => "" });
        css.Append("margin:").Append(N(f.SpaceBefore)).Append("pt ").Append(f.IndentEnd == 0 ? "0" : N(f.IndentEnd)
            + "pt").Append(' ').Append(N(f.SpaceAfter)).Append("pt ").Append(f.List is not null || f.IndentStart == 0 ? "0" : N(f.IndentStart) + "pt").Append(';');
        if (f.List is null && f.IndentFirst != 0) css.Append("text-indent:").Append(N(f.IndentFirst)).Append("pt;");
        if (f.LineRule == LineRule.Auto) css.Append(f.Line == 1 ? "" : "line-height:" + N(f.Line * 1.2) + ";");
        else if (f.LineRule == LineRule.Exact) css.Append("line-height:").Append(N(f.Line)).Append("pt;");
        if (Fill(f.Props.Shading) is { } fill) css.Append("background-color:#").Append(fill).Append(';');
        if (f.Props.Borders is { } b)
        {
            Border(css, "top", b.Top);
            Border(css, "right", b.Right);
            Border(css, "bottom", b.Bottom);
            Border(css, "left", b.Left);
        }
        string tag;
        if (f.List is { } level && labels.TryGetValue(p, out var label))
        {
            var kind = level.Format == "bullet" ? "ul" : "ol";
            var want = depth + f.NumLevel + 1;
            CloseLists(Math.Max(want, depth));
            if (_lists.Count == want && _lists.Peek() != kind) CloseLists(want - 1);
            if (_lists.Count == want) _o.Append("</li>");
            while (_lists.Count < want)
            {
                if (_lists.Count + 1 < want)
                {
                    // a level nobody used is skipped with an empty item
                    _o.Append('<').Append(kind).Append("><li style=\"list-style-type:none\">");
                    _lists.Push(kind);
                    continue;
                }
                _o.Append('<').Append(kind).Append(kind == "ol"
                    ? $" type=\"{level.Format switch { "lowerLetter" => "a", "upperLetter" => "A", "lowerRoman" => "i", "upperRoman" => "I", _ => "1" }}\"" : "");
                if (kind == "ol" && Ordinal(label, level.Format) is > 1 and var from) _o.Append(CultureInfo.InvariantCulture, $" start=\"{from}\"");
                _o.Append(" style=\"margin:0;padding-left:").Append(N(Math.Max(18, f.IndentStart - 36 * (f.NumLevel)))).Append("pt\">");
                _lists.Push(kind);
            }
            tag = "li";
        }
        else
        {
            CloseLists(depth);
            tag = f.OutlineLevel < 6 ? "h" + (f.OutlineLevel + 1).ToString(CultureInfo.InvariantCulture) : "p";
        }
        _o.Append('<').Append(tag).Append(" style=\"").Append(css).Append("\">");
        var before = _o.Length;
        Inline(p, f, table, tag);
        if (_o.Length == before) _o.Append("&nbsp;"); // an empty line keeps its height
        if (tag != "li") _o.Append("</").Append(tag).Append('>');
        // other programs have no text boxes: a frame with the text behind the paragraph it hangs on
        foreach (var x in p.Objects)
            if (x.Object is DrawingObject g)
                for (var i = 0; i < g.Boxes.Length; i++)
                    if (g.HasText(i))
                        _o.Append("<div style=\"border:0.5pt solid #000000;padding:3.6pt 7.2pt;margin:0 0 8pt 0\">").Append(new HtmlExport(d, package, part, TextExport.LabelsOf(d, g.Boxes[i].Blocks)).Of(g.Boxes[i].Blocks)).Append("</div>");
    }

    /// <summary>"7." → 7, "c)" → 3: where a copied list goes on.</summary>
    private static int? Ordinal(string label, string format)
    {
        var last = label.TrimEnd('.', ')', ' ').Split('.')[^1].Trim('(');
        for (var n = 1; n < 1000; n++)
            if (Numbering.FormatNumber(n, format) == last) return n;
        return null;
    }

    // ───────────── text ─────────────

    private void Inline(Paragraph p, ParaFormat f, TableContext? table, string tag)
    {
        int at = 0, mark = 0;
        var links = 0;
        foreach (var r in p.Runs)
        {
            var look = d.Styles.Resolve(r.Props, f.StyleId, table);
            while (at < r.End)
            {
                Marks(at);
                var end = r.End;
                if (mark < p.Marks.Length && p.Marks[mark].Offset < end) end = p.Marks[mark].Offset;
                if (!look.Hidden) Run(p, at, end, look, tag, links > 0);
                at = end;
            }
        }
        Marks(p.Text.Length);

        void Marks(int upTo)
        {
            for (; mark < p.Marks.Length && p.Marks[mark].Offset <= upTo; mark++)
            {
                var m = p.Marks[mark].Mark;
                if (m.Kind == MarkKind.LinkStart)
                {
                    _o.Append("<a href=\"").Append(WebUtility.HtmlEncode(Address(m))).Append("\">");
                    links++;
                }
                else if (m.Kind == MarkKind.LinkEnd && links > 0)
                {
                    _o.Append("</a>");
                    links--;
                }
            }
        }
    }

    private string Address(InlineMark m)
    {
        var v = m.Value ?? "#";
        if (!v.StartsWith("rel:", StringComparison.Ordinal)) return v;
        var hash = v.IndexOf('#');
        return (package.RelById(part, hash < 0 ? v[4..] : v[4..hash])?.Target ?? "") + (hash < 0 ? "" : v[hash..]);
    }

    private void Run(Paragraph p, int from, int to, RunFormat f, string tag, bool inLink)
    {
        var css = new StringBuilder();
        css.Append("font-family:'").Append(WebUtility.HtmlEncode(f.Ascii.Replace("'", "", StringComparison.Ordinal))).Append("';font-size:").Append(N(f.Size)).Append("pt;");
        if (f.Color is { } c) css.Append("color:#").Append(c.Hex).Append(';');
        if (f.Highlight is { } h && HighlightColor(h) is { } hc) css.Append("background-color:#").Append(hc).Append(';');
        else if (Fill(f.Props.Shading) is { } fill) css.Append("background-color:#").Append(fill).Append(';');
        if (f.Caps) css.Append("text-transform:uppercase;");
        if (f.SmallCaps) css.Append("font-variant:small-caps;");
        if (f.Spacing != 0) css.Append("letter-spacing:").Append(N(f.Spacing)).Append("pt;");
        // headings are bold in a browser unless told otherwise
        if (tag[0] == 'h' && !f.Bold) css.Append("font-weight:normal;");
        var open = new Stack<string>();
        _o.Append("<span style=\"").Append(css).Append("\">");
        if (f.Bold && tag[0] != 'h') Open("b");
        if (f.Italic) Open("i");
        if (f.Underline is not null && !inLink) Open("u");
        if (f.Strike || f.DoubleStrike) Open("s");
        if (f.Superscript) Open("sup");
        if (f.Subscript) Open("sub");
        for (var i = from; i < to; i++)
            switch (p.Text[i])
            {
                case Model.Paragraph.Object: Object(p.ObjectAtOffset(i)); break;
                case Model.Paragraph.Tab: _o.Append("<span style=\"white-space:pre\">\t</span>"); break;
                case Model.Paragraph.LineBreak or Model.Paragraph.PageBreak or Model.Paragraph.ColumnBreak: _o.Append("<br>"); break;
                case Model.Paragraph.SoftHyphen: _o.Append("&shy;"); break;
                case ' ' when i > from && p.Text[i - 1] == ' ': _o.Append("&nbsp;"); break;
                case '\uF0B7': _o.Append('•'); break;
                case var ch when char.IsHighSurrogate(ch) && i + 1 < to: _o.Append(ch).Append(p.Text[++i]); break;
                case var ch: _o.Append(ch switch { '<' => "&lt;", '>' => "&gt;", '&' => "&amp;", '\u00A0' => "&nbsp;", _ => ch.ToString() }); break;
            }
        while (open.Count > 0) _o.Append("</").Append(open.Pop()).Append('>');
        _o.Append("</span>");

        void Open(string name)
        {
            _o.Append('<').Append(name).Append('>');
            open.Push(name);
        }
    }

    private void Object(InlineObject? o)
    {
        switch (o)
        {
            case DrawingObject drawing: Picture(drawing); break;
            case NoteReference { CustomMark: false } n:
                var numbers = n.Endnote ? _endnotes ??= DocumentEditor.NoteNumbers(d, true) : _footnotes ??= DocumentEditor.NoteNumbers(d, false);
                _o.Append(WebUtility.HtmlEncode(numbers.GetValueOrDefault(n.Id, "")));
                break;
            case MathObject m: _o.Append("<i>").Append(WebUtility.HtmlEncode(string.Concat(m.Xml.Descendants().Where(x => x.Name == "m:t").Select(x => x.Text)))).Append("</i>"); break;
            case UnknownObject u: _o.Append(WebUtility.HtmlEncode(u.Shown)); break;
        }
    }

    private void Picture(DrawingObject o)
    {
        // the first picture in it; shapes and charts have none and are left out (text of boxes is written behind the paragraph)
        if (Enumerable.Range(0, o.Boxes.Length).Any(o.HasText)) return;
        if (o.Xml.Descendants().FirstOrDefault(x => x.Name == "a:blip")?["r:embed"] is not { } id || package.RelById(part, id) is not { External: false } rel || !package.Exists(rel.Target)) return;
        var type = package.ContentTypeOf(rel.Target);
        if (type is not ("image/png" or "image/jpeg" or "image/gif" or "image/bmp" or "image/svg+xml")) return;
        _o.Append("<img src=\"data:").Append(type).Append(";base64,").Append(Convert.ToBase64String(package.ReadBytes(rel.Target))).Append('"');
        if (DrawingFrame.Read(o.Raw) is { } l)
        {
            _o.Append(CultureInfo.InvariantCulture, $" width=\"{Math.Round(l.Width * 96 / 72)}\" height=\"{Math.Round(l.Height * 96 / 72)}\"");
            _o.Append(" alt=\"").Append(WebUtility.HtmlEncode(l.Description)).Append('"');
            if (l.Wrap is WrapKind.Square or WrapKind.Tight or WrapKind.Through && l.XAlign is "left" or "right") _o.Append(" style=\"float:").Append(l.XAlign).Append('"');
        }
        _o.Append('>');
    }

    // ───────────── tables ─────────────

    private void Table(Table t)
    {
        var props = d.Styles.ResolveTable(t.Props);
        var grid = new TableGrid(t);
        var widths = grid.Widths();
        _o.Append("<table style=\"border-collapse:collapse;").Append(props.Align switch { ParaAlign.Center => "margin:0 auto;", ParaAlign.Right => "margin-left:auto;", _ => "" }).Append("\"><tbody>");
        for (var r = 0; r < t.Rows.Length; r++)
        {
            _o.Append("<tr>");
            foreach (var g in grid.Row(r))
            {
                var cell = t.Rows[r].Cells[g.Cell];
                if (g.TopRow != r) continue; // the lower part of a merged cell
                var context = d.Styles.CellContext(t.Props.Style, StyleSheet.PartsOf(props.Look ?? TableLook.None, StyleSheet.HeadRows(t, props.Look ?? TableLook.None), r,
                    t.Rows.Length, g.Column, grid.Columns, props.RowBandSize ?? 1, props.ColumnBandSize ?? 1));
                var look = context.Cell.With(cell.Props);
                var css = new StringBuilder("width:").Append(N(widths.Skip(g.Column).Take(g.Span).Sum() / 20.0)).Append("pt;");
                var m = look.Margins ?? props.CellMargins;
                var outer = props.CellMargins;
                css.Append("padding:").Append(Side(m?.Top ?? outer?.Top)).Append(' ').Append(Side(m?.Right ?? outer?.Right)).Append(' ').Append(Side(m?.Bottom
                    ?? outer?.Bottom)).Append(' ').Append(Side(m?.Left ?? outer?.Left)).Append(';');
                css.Append("vertical-align:").Append(look.VAlign switch { CellAlign.Center => "middle", CellAlign.Bottom => "bottom", _ => "top" }).Append(';');
                var b = look.Borders;
                Border(css, "top", b?.Top ?? (r == 0 ? props.Borders?.Top : props.Borders?.InsideH));
                Border(css, "bottom", b?.Bottom ?? (r + g.Rows == t.Rows.Length ? props.Borders?.Bottom : props.Borders?.InsideH));
                Border(css, "left", b?.Left ?? (g.Column == 0 ? props.Borders?.Left : props.Borders?.InsideV));
                Border(css, "right", b?.Right ?? (g.EndColumn >= grid.Columns ? props.Borders?.Right : props.Borders?.InsideV));
                if (Fill(look.Shading ?? props.Shading) is { } fill) css.Append("background-color:#").Append(fill).Append(';');
                _o.Append("<td");
                if (g.Span > 1) _o.Append(CultureInfo.InvariantCulture, $" colspan=\"{g.Span}\"");
                if (g.Rows > 1) _o.Append(CultureInfo.InvariantCulture, $" rowspan=\"{g.Rows}\"");
                _o.Append(" style=\"").Append(css).Append("\">");
                Blocks(cell.Blocks, context);
                _o.Append("</td>");
            }
            _o.Append("</tr>");
        }
        _o.Append("</tbody></table>");

        static string Side(int? twips) => twips is > 0 ? N(twips.Value / 20.0) + "pt" : "0";
    }

    private void Border(StringBuilder css, string side, WBorder? b)
    {
        if (b is not { Visible: true }) return;
        var style = b.Style switch { "double" or "triple" => "double", "dotted" => "dotted", "dashed" or "dashSmallGap" or "dotDash" or "dotDotDash" => "dashed", _ => "solid" };
        css.Append("border-").Append(side).Append(':').Append(N(Math.Max(0.5, b.Size / 8.0))).Append("pt ").Append(style).Append(" #").Append(b.Color.Resolve(d.Theme)?.Hex ?? "000000").Append(';');
    }

    private string? Fill(WShading? s) => s is null || s.Pattern == "nil" ? null : (s.Pattern == "solid" ? s.Color : s.Fill).Resolve(d.Theme)?.Hex;

    private static string? HighlightColor(string name) => name switch
    {
        "yellow" => "FFFF00", "green" => "00FF00", "cyan" => "00FFFF", "magenta" => "FF00FF", "blue" => "0000FF", "red" => "FF0000", "darkBlue" => "00008B", "darkCyan" => "008B8B", "darkGreen" =>
            "006400",
        "darkMagenta" => "800080", "darkRed" => "8B0000", "darkYellow" => "808000", "darkGray" => "A9A9A9", "lightGray" => "D3D3D3", "black" => "000000", "white" => "FFFFFF", _ => null,
    };
}
