using System.Globalization;
using System.Text;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.Word;

/// <summary>Writes one stretch of text — the document, a header, a note, a box — as paragraphs and tables.</summary>
internal sealed class DocStory
{
    private readonly record struct Para(int From, int Mark, int Style, List<Sprm> Changes, int Depth, bool EndsCell, bool EndsRow);

    /// <summary>A field that is open: whether its code is being read and whether only its result is kept.</summary>
    private sealed class Field
    {
        public bool InCode = true, Dropped;
    }

    /// <summary>Fields that bring in something from outside, run something, or are controls: what they show stays, the code goes.</summary>
    private static readonly HashSet<string> Dropped = new(StringComparer.OrdinalIgnoreCase)
        { "DDE", "DDEAUTO", "LINK", "EMBED", "CONTROL", "HTMLCONTROL", "HTMLACTIVEX", "MACROBUTTON", "INCLUDETEXT", "INCLUDEPICTURE", "INCLUDE", "IMPORT", "SHAPE", "FORMCHECKBOX", "FORMTEXT", "FORMDROPDOWN", "ADDIN", "PRINT", "DATABASE", "AUTOTEXT" };

    private const int MaxDepth = 24;

    private readonly DocConverter _doc;
    private readonly DocFile _file;
    private readonly DocStyles _styles;
    private readonly DocDrawing _drawing;
    private readonly List<Para> _paras = [];
    private readonly Stack<Field> _fields = new();
    private readonly StringBuilder _sb = new();
    private string _openLook = "", _openWrap = "";
    private bool _open;

    /// <param name="drawing">Knows the part this text goes to, where its pictures are linked.</param>
    public DocStory(DocConverter doc, DocDrawing drawing) => (_doc, _file, _styles, _drawing) = (doc, doc.File, doc.Styles, drawing);

    /// <summary>The paragraphs from a character up to another one.</summary>
    public string Write(int from, int to)
    {
        to = Math.Min(to, _file.Text.Length);
        for (var at = from; at < to;)
        {
            var mark = at;
            while (mark < to && !(_file.Text[mark] is '\r' or '\a' || (_file.Text[mark] == '\f' && _doc.EndsSection(mark)))) mark++;
            mark = Math.Min(mark, to - 1);
            _paras.Add(ReadPara(at, mark));
            at = mark + 1;
        }
        Blocks(0, _paras.Count, 0);
        // a cell, a box and a page need at least one paragraph
        if (_paras.Count == 0) _sb.Append("<w:p/>");
        return _sb.ToString();
    }

    private Para ReadPara(int from, int mark)
    {
        var (style, changes) = _file.ParagraphChanges(mark);
        int depth = 0, inner = 0;
        bool row = false, innerCell = false, innerRow = false;
        foreach (var s in changes)
        {
            switch (s.Code)
            {
                case 0x2416: depth = s.Byte != 0 ? Math.Max(depth, 1) : 0; break;
                case 0x2417: row = s.Byte != 0; break;
                case 0x6649: inner = s.I32; break;
                case 0x664A: inner += s.I32; break;
                case 0x244B: innerCell = s.Byte != 0; break;
                case 0x244C: innerRow = s.Byte != 0; break;
            }
        }
        if (inner > 0) depth = Math.Min(inner, MaxDepth);
        var bell = _file.Text[mark] == '\a';
        return depth <= 1 ? new Para(from, mark, style, changes, depth, depth == 1 && bell && !row, depth == 1 && row) : new Para(from, mark, style, changes, depth, innerCell && !innerRow, innerRow);
    }

    // ───────────── blocks ─────────────

    private void Blocks(int first, int end, int depth)
    {
        for (var i = first; i < end;)
        {
            if (_paras[i].Depth <= depth)
            {
                Paragraph(_paras[i++]);
                continue;
            }
            var next = i;
            while (next < end && _paras[next].Depth > depth) next++;
            Table(i, next, depth + 1);
            i = next;
            // a table cannot end a cell or a box, nor touch the next one
            if (i == end) _sb.Append("<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"20\" w:lineRule=\"exact\"/></w:pPr></w:p>");
        }
    }

    private void Table(int first, int end, int depth)
    {
        var rows = new List<DocRow>();
        var cells = new List<(int First, int End)>();
        var cell = first;
        var row = first;
        for (var i = first; i < end; i++)
        {
            var p = _paras[i];
            if (p.Depth != depth) continue;
            if (p.EndsCell)
            {
                cells.Add((cell, i + 1));
                cell = i + 1;
            }
            else if (p.EndsRow)
            {
                var r = new DocRow(p.Changes);
                // the definition may be damaged: the text decides how many cells there are
                while (r.Cells.Count > cells.Count) r.Cells.RemoveAt(r.Cells.Count - 1);
                while (r.Edges.Count > cells.Count + 1) r.Edges.RemoveAt(r.Edges.Count - 1);
                while (r.Cells.Count < cells.Count) r.Cells.Add(new DocRow.Cell());
                while (r.Edges.Count < cells.Count + 1) r.Edges.Add(r.Edges.Count == 0 ? 0 : r.Edges[^1] + 1440);
                for (var n = 0; n < cells.Count; n++) (r.Cells[n].First, r.Cells[n].Last) = cells[n];
                if (cells.Count > 0) rows.Add(r);
                cells.Clear();
                cell = row = i + 1;
            }
        }
        if (rows.Count > 0)
        {
            // edges out of order in a broken file would give cells of no width
            foreach (var r in rows)
                for (var i = 1; i < r.Edges.Count; i++) r.Edges[i] = Math.Max(r.Edges[i], r.Edges[i - 1]);
            var grid = rows.SelectMany(r => r.Edges).Distinct().Order().ToList();
            _sb.Append("<w:tbl>").Append(rows[0].TableXml(rows[0].Edges[0])).Append("<w:tblGrid>");
            for (var i = 1; i < grid.Count; i++) _sb.Append($"<w:gridCol w:w=\"{grid[i] - grid[i - 1]}\"/>");
            _sb.Append("</w:tblGrid>");
            foreach (var r in rows) r.Write(_sb, grid, rows[0], c => Blocks(c.First, c.Last, depth));
            _sb.Append("</w:tbl>");
        }
        // paragraphs of a row without an end: kept as plain text
        for (var i = row; i < end; i++) Paragraph(_paras[i]);
    }

    private void Paragraph(Para p)
    {
        var look = new PropSet(PropSet.ParagraphOrder);
        if (p.Style != 0 && _styles.IdOf(p.Style, 1) is { } style) look.Val("pStyle", style);
        DocProps.Paragraph(look, p.Changes);
        var mark = MarkXml(p);
        var section = _file.Text[p.Mark] == '\f' ? _doc.SectionEndingAt(p.Mark) : null;
        var properties = look.ToXml() + (mark.Length > 0 ? $"<w:rPr>{mark}</w:rPr>" : "") + section;
        _sb.Append("<w:p>");
        if (properties.Length > 0) _sb.Append("<w:pPr>").Append(properties).Append("</w:pPr>");
        Runs(p.From, p.Mark, p.Style);
        _doc.Events(_sb, p.Mark);
        _sb.Append("</w:p>");
    }

    /// <summary>The look of the mark at the end: it gives the height of an empty line and the look of a number.</summary>
    private string MarkXml(Para p)
    {
        var changes = _file.CharacterChanges(p.Mark, p.Mark + 1, out _);
        var changed = Revision(changes) is { } r ? $"<w:{r.Kind} {r.Attributes}/>" : "";
        return changed + Look(changes, p.Style);
    }

    // ───────────── runs ─────────────

    private string Look(List<Sprm> changes, int style)
    {
        var p = new PropSet(PropSet.RunOrder);
        var own = changes.FindLast(s => s.Code == 0x4A30);
        DocProps.Characters(p, changes, _styles, toggle => _styles.Has(style, toggle) ^ (own.Code != 0 && _styles.Has(own.U16, toggle)));
        return p.ToXml();
    }

    private (string Kind, string Attributes)? Revision(List<Sprm> changes)
    {
        (string Kind, int Author, int Date)? found = null;
        int author = 0, date = 0, deleter = 0, deleted = 0;
        foreach (var s in changes)
        {
            switch (s.Code)
            {
                case 0x4804: author = s.U16; break;
                case 0x6805: date = s.I32; break;
                case 0x4863: deleter = s.U16; break;
                case 0x6864: deleted = s.I32; break;
            }
        }
        foreach (var s in changes)
        {
            if (s.Code == 0x0801 && s.Byte == 1 && found?.Kind != "del") found = ("ins", author, date);
            if (s.Code == 0x0800 && s.Byte == 1) found = ("del", deleter, deleted);
        }
        return found is { } f ? (f.Kind, _doc.RevisionAttributes(f.Author, f.Date)) : null;
    }

    private void Runs(int from, int to, int style)
    {
        while (from < to)
        {
            var changes = _file.CharacterChanges(from, to, out var until);
            until = Math.Min(until, _doc.NextEvent(from, until));
            _doc.Events(_sb, from, Close);
            var look = Look(changes, style);
            var special = changes.Exists(s => s.Code == 0x0855 && s.Byte == 1);
            var changed = Revision(changes);
            Characters(from, until, look, special, changes, changed);
            from = until;
        }
        Close();
    }

    private void Open(string look, (string Kind, string Attributes)? changed)
    {
        var wrap = changed is { } c ? $"<w:{c.Kind} {c.Attributes}>" : "";
        if (_open && look == _openLook && wrap == _openWrap) return;
        Close();
        _sb.Append(wrap).Append("<w:r>");
        if (look.Length > 0) _sb.Append("<w:rPr>").Append(look).Append("</w:rPr>");
        (_open, _openLook, _openWrap) = (true, look, wrap);
    }

    private void Close()
    {
        if (!_open) return;
        _sb.Append("</w:r>");
        if (_openWrap.Length > 0) _sb.Append(_openWrap.StartsWith("<w:ins", StringComparison.Ordinal) ? "</w:ins>" : "</w:del>");
        _open = false;
    }

    private bool Skipping => _fields.Any(f => f is { Dropped: true, InCode: true });

    private void Characters(int from, int to, string look, bool special, List<Sprm> changes, (string Kind, string Attributes)? changed)
    {
        var text = _file.Text;
        var start = from;
        void Flush(int end)
        {
            if (end > start && !Skipping)
            {
                Open(look, changed);
                var code = _fields.TryPeek(out var f) && f.InCode;
                var name = code ? changed?.Kind == "del" ? "delInstrText" : "instrText" : changed?.Kind == "del" ? "delText" : "t";
                _sb.Append("<w:").Append(name).Append(" xml:space=\"preserve\">").Append(XmlText.Content(text[start..end])).Append("</w:").Append(name).Append('>');
            }
            start = end + 1;
        }
        void Element(string xml)
        {
            if (Skipping) return;
            Open(look, changed);
            _sb.Append(xml);
        }
        for (var i = from; i < to; i++)
        {
            var c = text[i];
            if (c >= ' ' && !(special && c == '(')) continue;
            Flush(i);
            switch (c)
            {
                case '\t': Element("<w:tab/>"); break;
                case '\v': Element("<w:br/>"); break;
                case '\f': Element("<w:br w:type=\"page\"/>"); break;
                case '\u000E': Element("<w:br w:type=\"column\"/>"); break;
                case '\u001E': Element("<w:noBreakHyphen/>"); break;
                case '\u001F': Element("<w:softHyphen/>"); break;
                case '\u0013': StartField(i, Element); break;
                case '\u0014':
                    if (_fields.TryPeek(out var middle))
                    {
                        middle.InCode = false;
                        if (!middle.Dropped) Element("<w:fldChar w:fldCharType=\"separate\"/>");
                    }
                    break;
                case '\u0015':
                    if (_fields.TryPop(out var ended) && !ended.Dropped) Element("<w:fldChar w:fldCharType=\"end\"/>");
                    break;
                case '(':
                    if (changes.FindLast(s => s.Code == 0x6A09) is { Value.Length: 4 } symbol)
                        Element($"<w:sym w:font=\"{DocLook.Attr(_styles.Font(symbol.U16) ?? "Symbol")}\" w:char=\"{DocFile.U16(symbol.Value.Span, 2):X4}\"/>");
                    else Element("<w:t>(</w:t>");
                    break;
                default:
                    if (special && Special(c, i, changes) is { } xml) Element(xml);
                    break;
            }
        }
        Flush(to);
    }

    private string? Special(char c, int at, List<Sprm> changes)
    {
        switch (c)
        {
            case '\u0001':
                // the same character stands for the data of a form field
                if (changes.Exists(s => s.Code == 0x0806 && s.Byte == 1) || changes.FindLast(s => s.Code == 0x6A03) is not { Code: > 0 } place) return null;
                return _drawing.Inline(place.I32);
            case '\u0002': return _doc.NoteMark(at);
            case '\u0003': return "<w:separator/>";
            case '\u0004': return "<w:continuationSeparator/>";
            case '\u0005': return _doc.CommentMark(at);
            case '\u0008': return _doc.AnchorAt(at) is { } anchor ? _drawing.Floating(anchor) : null;
            default: return null;
        }
    }

    private void StartField(int at, Action<string> element)
    {
        var code = new StringBuilder();
        var depth = 0;
        for (var i = at + 1; i < _file.Text.Length && code.Length < 1024; i++)
        {
            var c = _file.Text[i];
            if (c == '\u0013') depth++;
            else if (c == '\u0015' && depth-- == 0 || c == '\u0014' && depth == 0) break;
            else if (depth == 0) code.Append(c);
        }
        var words = code.ToString().Split(' ', 3, StringSplitOptions.RemoveEmptyEntries);
        var name = words.FirstOrDefault() ?? "";
        var field = new Field { Dropped = Dropped.Contains(name) };
        if (field.Dropped && name.Equals("FORMCHECKBOX", StringComparison.OrdinalIgnoreCase)) element(_doc.CheckBox(at) ? "<w:t>\u2612</w:t>" : "<w:t>\u2610</w:t>");
        else if (field.Dropped && name.Equals("MACROBUTTON", StringComparison.OrdinalIgnoreCase) && words.Length > 2) element($"<w:t xml:space=\"preserve\">{XmlText.Content(words[2])}</w:t>");
        else if (!field.Dropped) element("<w:fldChar w:fldCharType=\"begin\"/>");
        _fields.Push(field);
    }

    public static string Date(int d)
    {
        if (d == 0) return "";
        int minute = d & 63, hour = d >> 6 & 31, day = d >> 11 & 31, month = d >> 16 & 15, year = 1900 + (d >> 20 & 511);
        return month is < 1 or > 12 || day < 1 || day > DateTime.DaysInMonth(year, month) || hour > 23 || minute > 59 ? ""
            : new DateTime(year, month, day, hour, minute, 0).ToString("yyyy-MM-ddTHH:mm:00", CultureInfo.InvariantCulture);
    }
}
