using System.Text;
using BetterNotepad.Office.Legacy.Word;
using BetterNotepad.Office.Rtf;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.Rtf;

/// <summary>One flow of text — the document, a header, a note, a box — written as paragraphs and tables of a docx part.</summary>
/// <param name="part">The part it goes to: pictures and links are related to that.</param>
internal sealed class RtfStory(RtfReader reader, string part, RtfStoryKind kind) : RtfDest
{
    /// <summary>A field that is open.</summary>
    public sealed class Field
    {
        public bool InCode, Dropped, Coded, Locked;
        public readonly StringBuilder Code = new();
        /// <summary>What is shown in place of a form field.</summary>
        public string? Shown;
        public StringBuilder? Around;
        public bool AroundContent;
    }

    /// <summary>Fields that bring in something from outside, run something, or are controls: what they show stays, the code goes.</summary>
    private static readonly HashSet<string> Dropped = new(StringComparer.OrdinalIgnoreCase)
        { "DDE", "DDEAUTO", "LINK", "EMBED", "CONTROL", "HTMLCONTROL", "HTMLACTIVEX", "MACROBUTTON", "INCLUDETEXT", "INCLUDEPICTURE", "INCLUDE", "IMPORT", "SHAPE", "FORMCHECKBOX", "FORMTEXT", "FORMDROPDOWN", "ADDIN", "PRINT", "DATABASE", "AUTOTEXT" };

    private sealed class Level
    {
        public readonly StringBuilder Cell = new();
        public List<string> Cells = [];
        public readonly List<(RtfRow Row, List<string> Cells)> Rows = [];
    }

    private readonly StringBuilder _body = new();
    private readonly List<Level> _levels = [];
    private readonly Stack<Field> _fields = new();
    private StringBuilder _text = new();
    private bool _content, _runOpen;
    private RtfState? _noteMark;
    private string _runLook = "", _runWrap = "";
    private int _lastText = -1, _oldList, _oldNumber;
    private string _marker = "";
    private int[]? _markerLook;
    private (int At, string Xml, int Length)? _section;

    // the look of the last run, not worked out again for every word
    private long _lookOf = -1;
    private int _lookStyle = -1;
    private string _look = "";

    public string Part => part;

    public RtfStoryKind Kind => kind;

    /// <summary>In a footnote: \ftnalt made an endnote of it.</summary>
    public bool Endnote { get; private set; }

    // ───────────── characters ─────────────

    private string Look(RtfState s)
    {
        var style = s.P[(int)Pa.Style];
        if (_lookOf == s.Version && _lookStyle == style && s.Version != 0) return _look;
        (_lookOf, _lookStyle) = (s.Version, style);
        var character = s.C[(int)Ch.Style];
        return _look = reader.Chars.Xml(s.C, reader.Styles.Under(style, character), reader.Styles.Character(character)?.Id);
    }

    private static (string Kind, int Author, int Date)? Revision(int[] c) =>
        c[(int)Ch.Deleted] != 0 ? ("del", c[(int)Ch.DeletedBy], c[(int)Ch.DeletedAt]) : c[(int)Ch.Inserted] != 0 ? ("ins", c[(int)Ch.InsertedBy], c[(int)Ch.InsertedAt]) : null;

    private void OpenRun(RtfState s)
    {
        var look = Look(s);
        var change = Revision(s.C);
        var wrap = change is { } c ? $"{c.Kind},{c.Author},{c.Date}" : "";
        if (_runOpen && look == _runLook && wrap == _runWrap) return;
        CloseRun();
        if (change is { } r) _text.Append($"<w:{r.Kind} {reader.Tables.Change(reader.NextId(), r.Author, r.Date)}>");
        _text.Append("<w:r>");
        if (look.Length > 0) _text.Append("<w:rPr>").Append(look).Append("</w:rPr>");
        (_runOpen, _runLook, _runWrap) = (true, look, wrap);
    }

    private void CloseRun()
    {
        if (!_runOpen) return;
        _text.Append("</w:r>");
        if (_runWrap.Length > 0) _text.Append(_runWrap.StartsWith("ins", StringComparison.Ordinal) ? "</w:ins>" : "</w:del>");
        (_runOpen, _lastText) = (false, -1);
    }

    private bool InCode => _fields.TryPeek(out var f) && (f.InCode || _fields.Any(static x => x.InCode));

    public override void Text(RtfState s, string text)
    {
        if (text.Length == 0) return;
        if (_fields.TryPeek(out var field) && field.InCode) field.Code.Append(text);
        var font = s.TextFont >= 0 ? s.TextFont : reader.Tables.DefaultFont;
        if (reader.Tables.IsSymbol(font) && !InCode)
        {
            Symbols(s, text, font);
            return;
        }
        OpenRun(s);
        _content = true;
        var deleted = _runWrap.StartsWith("del", StringComparison.Ordinal);
        var name = InCode ? deleted ? "w:delInstrText" : "w:instrText" : deleted ? "w:delText" : "w:t";
        var end = "</" + name + ">";
        // text goes on in the element it began in
        if (_lastText >= 0 && EndsWith(_text, end)) _text.Length -= end.Length;
        else
        {
            _lastText = _text.Length;
            _text.Append('<').Append(name).Append(" xml:space=\"preserve\">");
        }
        _text.Append(XmlText.Content(text)).Append(end);
    }

    private static bool EndsWith(StringBuilder sb, string end)
    {
        if (sb.Length < end.Length) return false;
        for (int i = 0, at = sb.Length - end.Length; i < end.Length; i++)
            if (sb[at + i] != end[i]) return false;
        return true;
    }

    /// <summary>Letters of a symbol font are places in it.</summary>
    private void Symbols(RtfState s, string text, int font)
    {
        var name = DocLook.Attr(reader.Tables.FontName(font + 1) ?? "Symbol");
        foreach (var c in text)
        {
            // some programs write real characters in such a font
            var code = c < 0x20 ? 0 : c < 0x100 ? 0xF000 + c : c;
            if (code == 0) continue;
            Element(s, $"<w:sym w:font=\"{name}\" w:char=\"{code:X4}\"/>");
        }
    }

    /// <summary>Something in the text that is no letter.</summary>
    public void Element(RtfState s, string xml, bool content = true)
    {
        OpenRun(s);
        _text.Append(xml);
        _lastText = -1;
        _content |= content;
    }

    /// <summary>Something between runs: a bookmark, the start of a comment, an equation.</summary>
    public void Between(string xml, bool content = false)
    {
        CloseRun();
        _text.Append(xml);
        _content |= content;
    }

    public override void Word(RtfState s, RtfScanner t)
    {
        switch (t.Word)
        {
            case "par": EndParagraph(s); return;
            case "sect" when kind == RtfStoryKind.Body: EndSection(s); return;
            case "sectd" when kind == RtfStoryKind.Body: reader.NewSection(); return;
            case "tab": Element(s, "<w:tab/>"); return;
            case "line": Element(s, "<w:br/>"); return;
            case "lbr": Element(s, t.Number switch { 1 => "<w:br w:type=\"textWrapping\" w:clear=\"left\"/>", 2 => "<w:br w:type=\"textWrapping\" w:clear=\"right\"/>", 3 => "<w:br w:type=\"textWrapping\" w:clear=\"all\"/>", _ => "<w:br/>" }); return;
            case "page": Element(s, "<w:br w:type=\"page\"/>"); return;
            case "column": Element(s, "<w:br w:type=\"column\"/>"); return;
            case "cell": EndCell(s, 1); return;
            case "nestcell": EndCell(s, Math.Max(2, Depth(s))); return;
            case "row": EndRow(1); return;
            case "nestrow": EndRow(Math.Max(2, Depth(s))); return;
            case "chftn":
                if (kind is RtfStoryKind.Footnote) Element(s, Endnote ? "<w:endnoteRef/>" : "<w:footnoteRef/>");
                else _noteMark = s.Clone();
                return;
            case "ftnalt" when kind == RtfStoryKind.Footnote:
                Endnote = true;
                _body.Replace("<w:footnoteRef/>", "<w:endnoteRef/>");
                _text.Replace("<w:footnoteRef/>", "<w:endnoteRef/>");
                return;
            case "chatn": return;
            case "chftnsep": Element(s, "<w:separator/>"); return;
            case "chftnsepc": Element(s, "<w:continuationSeparator/>"); return;
            case "chpgn": Simple(s, "PAGE", "1"); return;
            case "chdate" or "chdpl" or "chdpa": Simple(s, "DATE", ""); return;
            case "chtime": Simple(s, "TIME", ""); return;
            case "sectnum": Simple(s, "SECTION", "1"); return;
            case "trowd": reader.Row = new RtfRow(reader.Tables); return;
            case "flddirty" or "fldedit" or "fldpriv": return;
            case "fldlock" when _fields.TryPeek(out var field): field.Locked = true; return;
        }
        reader.Format(s, t);
    }

    // ───────────── fields ─────────────

    private void Simple(RtfState s, string code, string shown)
    {
        Element(s, "<w:fldChar w:fldCharType=\"begin\"/>");
        Element(s, $"<w:instrText xml:space=\"preserve\"> {code} </w:instrText>");
        Element(s, "<w:fldChar w:fldCharType=\"separate\"/>");
        if (shown.Length > 0) Element(s, $"<w:t>{shown}</w:t>");
        Element(s, "<w:fldChar w:fldCharType=\"end\"/>");
    }

    /// <summary>The field whose code is being read.</summary>
    public Field? OpenField => _fields.TryPeek(out var f) && f.InCode ? f : null;

    public Field StartField()
    {
        var f = new Field();
        _fields.Push(f);
        return f;
    }

    /// <summary>What follows is the code of the field: kept aside until it is known which field it is.</summary>
    public void StartCode(Field f)
    {
        if (f.Coded || f.InCode) return;
        CloseRun();
        (f.InCode, f.Around, f.AroundContent) = (true, _text, _content);
        _text = new StringBuilder();
    }

    public void EndCode(Field f, RtfState s)
    {
        if (!f.InCode) return;
        CloseRun();
        var code = _text.ToString();
        (_text, _content) = (f.Around!, f.AroundContent);
        (f.InCode, f.Coded, f.Around) = (false, true, null);
        var words = f.Code.ToString().Split([' ', '\t'], 3, StringSplitOptions.RemoveEmptyEntries);
        var name = words.FirstOrDefault() ?? "";
        f.Dropped = name.Length == 0 || Dropped.Contains(name);
        if (!f.Dropped)
        {
            Element(s, f.Locked ? "<w:fldChar w:fldCharType=\"begin\" w:fldLock=\"1\"/>" : "<w:fldChar w:fldCharType=\"begin\"/>");
            CloseRun();
            _text.Append(code);
            Element(s, "<w:fldChar w:fldCharType=\"separate\"/>");
        }
        else if (f.Shown is not null) Text(s, f.Shown);
        else if (name.Equals("MACROBUTTON", StringComparison.OrdinalIgnoreCase) && words.Length > 2) Text(s, words[2]);
    }

    public void EndField(Field f, RtfState s)
    {
        // an inner one that was cut off ends with it
        while (_fields.TryPop(out var top))
        {
            if (top.InCode) EndCode(top, s);
            if (top is { Coded: true, Dropped: false }) Element(s, "<w:fldChar w:fldCharType=\"end\"/>");
            if (top == f) break;
        }
    }

    // ───────────── notes ─────────────

    /// <summary>The number of a note, at the place where its text was opened. A mark typed instead stands in front of it already.</summary>
    public void NoteReference(RtfState s, bool endnote, int id)
    {
        var name = endnote ? "w:endnoteReference" : "w:footnoteReference";
        if (_noteMark is null && _runOpen && _lastText >= 0) _text.Insert(_lastText, $"<{name} w:customMarkFollows=\"1\" w:id=\"{id}\"/>");
        else Element(_noteMark ?? s, $"<{name} w:id=\"{id}\"/>");
        _noteMark = null;
    }

    // ───────────── lists ─────────────

    /// <summary>The bullet or number as text, for programs that know no lists: needed where the list itself is missing.</summary>
    public void Marker(string text, RtfState s) => (_marker, _markerLook) = (text, s.C);

    /// <summary>w:numPr of the paragraph, and what its indents are measured against.</summary>
    private (string Number, int[] Under) NumberOf(int[] p, RtfStyles.Style style)
    {
        var under = style.P;
        int list = p[(int)Pa.List], level = p[(int)Pa.Level];
        if (list > 0 && reader.Lists.Knows(list))
        {
            _oldList = 0;
            var number = list == under[(int)Pa.List] && level == under[(int)Pa.Level] ? "" : $"<w:numPr><w:ilvl w:val=\"{level}\"/><w:numId w:val=\"{list}\"/></w:numPr>";
            under = (int[])under.Clone();
            // the indents of the level come in between
            var l = reader.Lists.LevelOf(list, level)?.P ?? RtfState.NoPara;
            foreach (var x in (ReadOnlySpan<Pa>)[Pa.Left, Pa.First]) under[(int)x] = number.Length > 0 ? l[(int)x] : l[(int)x] == under[(int)x] ? under[(int)x] : int.MinValue;
            return (number, under);
        }
        if (p[(int)Pa.OldList] > 0 && reader.Store.Get<RtfOldList>(p[(int)Pa.OldList]) is { } old)
        {
            if (_oldList != p[(int)Pa.OldList]) (_oldList, _oldNumber) = (p[(int)Pa.OldList], reader.Lists.AddOld(old));
            // a number of its own next to the text: where it stands is said by the paragraph
            return ($"<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"{_oldNumber}\"/></w:numPr>", under);
        }
        _oldList = 0;
        // out of the list of the style
        return (under[(int)Pa.List] > 0 && list == 0 ? "<w:numPr><w:numId w:val=\"0\"/></w:numPr>" : "", under);
    }

    // ───────────── paragraphs ─────────────

    private static int Depth(RtfState s) => s.P[(int)Pa.InTable] == 0 ? 0 : Math.Max(1, s.P[(int)Pa.Depth]);

    private StringBuilder At(int depth) => depth == 0 ? _body : _levels[depth - 1].Cell;

    private void EndParagraph(RtfState s, int? depth = null, string section = "")
    {
        if (_fields.TryPeek(out var field) && field.InCode) return; // the code of a field is one line
        CloseRun();
        var d = depth ?? Depth(s);
        To(d);
        var style = reader.Styles.Paragraph(s.P[(int)Pa.Style]);
        var (number, under) = NumberOf(s.P, style);
        if (_marker.Length > 0)
        {
            if (number.Length == 0 && under[(int)Pa.List] == 0) Typed(style);
            _marker = "";
        }
        var look = reader.Paras.Xml(s.P, under, reader.Styles.IdOf(s.P[(int)Pa.Style]), number);
        var mark = Look(s);
        if (Revision(s.C) is { } r) mark = $"<w:{r.Kind} {reader.Tables.Change(reader.NextId(), r.Author, r.Date)}/>" + mark;
        var to = At(d);
        to.Append("<w:p>");
        if (look.Length + mark.Length + section.Length > 0)
        {
            to.Append("<w:pPr>").Append(look);
            if (mark.Length > 0) to.Append("<w:rPr>").Append(mark).Append("</w:rPr>");
            to.Append(section).Append("</w:pPr>");
        }
        to.Append(_text).Append("</w:p>");
        _text.Clear();
        _content = false;
    }

    /// <summary>The number as the program that wrote the file typed it.</summary>
    private void Typed(RtfStyles.Style style)
    {
        var text = new StringBuilder("<w:r>");
        if (reader.Chars.Xml(_markerLook!, style.C) is { Length: > 0 } look) text.Append("<w:rPr>").Append(look).Append("</w:rPr>");
        var pieces = _marker.Split('\t');
        for (var i = 0; i < pieces.Length; i++)
        {
            if (i > 0) text.Append("<w:tab/>");
            if (pieces[i].Length > 0) text.Append("<w:t xml:space=\"preserve\">").Append(XmlText.Content(pieces[i])).Append("</w:t>");
        }
        _text.Insert(0, text.Append("</w:r>"));
    }

    private void EndSection(RtfState s)
    {
        var xml = reader.EndSection();
        var before = _body.Length;
        EndParagraph(s, 0, xml);
        _section = (before, xml, _body.Length);
    }

    // ───────────── tables ─────────────

    /// <summary>Goes to a depth of tables: what is deeper ends.</summary>
    private void To(int depth)
    {
        while (_levels.Count > depth) EndTable();
        while (_levels.Count < depth) _levels.Add(new Level());
    }

    private void EndCell(RtfState s, int depth)
    {
        EndParagraph(s, depth);
        var level = _levels[depth - 1];
        if (level.Cells.Count < 200) level.Cells.Add(level.Cell.ToString());
        level.Cell.Clear();
    }

    private void EndRow(int depth)
    {
        if (_levels.Count < depth) return;
        CloseRun();
        To(depth);
        var level = _levels[depth - 1];
        if (level.Cells.Count == 0) return;
        var row = reader.Row ?? new RtfRow(reader.Tables);
        if (level.Rows.Count > 0 && level.Rows[^1].Row.Frame != row.Frame) Build(level, depth);
        level.Rows.Add((row, level.Cells));
        level.Cells = [];
    }

    private void Build(Level level, int depth)
    {
        if (level.Rows.Count == 0) return;
        var to = At(depth - 1);
        var first = level.Rows[0].Row;
        var grid = RtfRow.Grid(level.Rows.Select(static r => r.Row.Edges(r.Cells.Count)));
        to.Append("<w:tbl>").Append(first.TableXml(reader.Styles.TableId)).Append("<w:tblGrid>");
        for (var i = 1; i < grid.Length; i++) to.Append($"<w:gridCol w:w=\"{grid[i] - grid[i - 1]}\"/>");
        to.Append("</w:tblGrid>");
        foreach (var (row, cells) in level.Rows) row.Write(to, grid, first, cells);
        to.Append("</w:tbl>");
        level.Rows.Clear();
    }

    private void EndTable()
    {
        var level = _levels[^1];
        Build(level, _levels.Count);
        var to = At(_levels.Count - 1);
        _levels.RemoveAt(_levels.Count - 1);
        // cells of a row that has no end are plain text
        foreach (var cell in level.Cells) to.Append(cell);
        to.Append(level.Cell);
    }

    // ───────────── the end ─────────────

    public bool IsEmpty => _body.Length == 0 && _text.Length == 0 && _levels.Count == 0;

    /// <summary>All of it. The last section of the document comes back without its page setup when nothing follows it.</summary>
    public string Finish(RtfState s, out string? section)
    {
        section = null;
        while (_fields.TryPeek(out var open)) EndField(open, s);
        if (_content || kind != RtfStoryKind.Body && _body.Length == 0 && _levels.Count == 0) EndParagraph(s);
        CloseRun();
        To(0);
        // ends of bookmarks behind the last paragraph
        var rest = _text.ToString();
        _text.Clear();
        if (_section is { } last && last.Length == _body.Length)
        {
            _body.Replace(last.Xml, "", last.At, _body.Length - last.At);
            section = last.Xml;
        }
        _body.Append(rest);
        // a table can neither end a text nor touch the next one
        if (_body.Length == 0 || EndsWith(_body, "</w:tbl>")) _body.Append("<w:p/>");
        return _body.ToString();
    }

    public void Paragraph(RtfState s) => EndParagraph(s);
}

internal enum RtfStoryKind { Body, Head, Footnote, Comment, Box }
