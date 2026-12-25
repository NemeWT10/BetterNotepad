using System.Globalization;
using System.Text;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Office.Wpf.Viewing;

/// <summary>
/// Reads Rich Text Format: character and paragraph formatting, lists, tables, links and pictures. For programs that offer no HTML
/// (WordPad, older ones); everything it does not know is left out.
/// </summary>
internal sealed class RtfClip
{
    private enum Target { Text, Skip, Fonts, Colors, Styles, Picture, Marker, FieldCode }

    private struct State
    {
        public Target Target;
        public ClipLook Look;
        public int Font, UnicodeSkip;
        public bool Hidden, Upper;
    }

    private struct Para
    {
        public ClipAlign? Align;
        public double? Left, Right, First, Before, After, Line;
        public int List, Level, Style;
        public bool InTable, PageBreak;
    }

    private sealed class CellDef
    {
        public int Right;
        public Rgba? Fill;
        public bool MergeStart, Merged, SpanStart, Spanned, Lines;
        public ClipVAlign? VAlign;
    }

    private readonly string _rtf;
    private readonly Stack<State> _stack = new();
    private readonly Dictionary<int, (string Name, Encoding? Encoding)> _fonts = [];
    private readonly List<Rgba?> _colors = [];
    private readonly Dictionary<int, int> _headings = [];
    private readonly ClipContent _result = new();
    private readonly StringBuilder _name = new(), _marker = new(), _code = new(), _picture = new();
    private readonly List<byte> _bytes = [];
    private State _s = new() { Look = ClipLook.Plain, UnicodeSkip = 1 };
    private Para _p;
    private Encoding _encoding = Page(1252);
    private int _at, _fontId = -1, _skip, _red, _green, _blue, _styleId;
    private bool _colorSet;
    private string? _link;
    private readonly Stack<string?> _links = new();
    private ClipParagraph? _open;
    private bool _paragraphs;

    // picture
    private double _goalWidth, _goalHeight, _scaleX = 100, _scaleY = 100;
    private string? _pictureKind;
    private byte[]? _pictureBinary;

    // table
    private ClipTable? _table;
    private ClipRow? _row;
    private List<ClipBlock> _cell = [];
    private List<CellDef> _defs = [];
    private CellDef _def = new();
    private bool _headerRow;
    private int _rowLeft;

    private RtfClip(string rtf) => _rtf = rtf;

    public static ClipContent Read(string rtf)
    {
        var r = new RtfClip(rtf);
        r.Run();
        return r._result;
    }

    private static Encoding Page(int page)
    {
        try
        {
            return page == 65001 ? Encoding.UTF8 : CodePagesEncodingProvider.Instance.GetEncoding(page) ?? Encoding.Latin1;
        }
        catch (ArgumentException)
        {
            return Encoding.Latin1;
        }
    }

    // ───────────── tokens ─────────────

    private void Run()
    {
        while (_at < _rtf.Length)
        {
            var c = _rtf[_at++];
            switch (c)
            {
                case '{':
                    Flush();
                    _stack.Push(_s);
                    _links.Push(_link);
                    break;
                case '}':
                    Flush();
                    EndGroup();
                    break;
                case '\\': Control(); break;
                case '\r' or '\n': break;
                default:
                    if (_skip > 0) _skip--;
                    else if (_s.Target == Target.Picture) _picture.Append(c);
                    else if (c < 0x80)
                    {
                        Flush();
                        Char(c);
                    }
                    else _bytes.Add((byte)c);
                    break;
            }
        }
        Flush();
        if (_open is { Runs.Count: > 0 }) EndParagraph(false);
        EndTable();
        _result.Inline = !_paragraphs && _result.Blocks is [ClipParagraph];
    }

    private void EndGroup()
    {
        if (_stack.Count == 0) return;
        var was = _s;
        _s = _stack.Pop();
        _link = _links.Pop();
        if (was.Target == Target.Picture && _s.Target != Target.Picture) EndPicture();
        if (was.Target == Target.FieldCode && _s.Target != Target.FieldCode)
        {
            var code = _code.ToString().Trim();
            _code.Clear();
            if (code.StartsWith("HYPERLINK", StringComparison.OrdinalIgnoreCase) && code.IndexOf('"') is >= 0 and var a && code.IndexOf('"', a + 1) is > 0 and var b && Uri.TryCreate(code[(a + 1)..b], UriKind.Absolute, out var u)
                && u.Scheme is "http" or "https" or "mailto" or "ftp") _link = code[(a + 1)..b];
        }
        if (was.Target == Target.Fonts && _s.Target != Target.Fonts) _s.Font = 0;
    }

    private void Control()
    {
        if (_at >= _rtf.Length) return;
        var c = _rtf[_at];
        if (!char.IsAsciiLetter(c))
        {
            _at++;
            if (c == '\'')
            {
                if (_at + 2 > _rtf.Length) return;
                var ok = byte.TryParse(_rtf.AsSpan(_at, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var b);
                _at += 2;
                if (_skip > 0) _skip--;
                else if (ok) _bytes.Add(b);
                return;
            }
            Flush();
            switch (c)
            {
                case '~': Char('\u00A0'); break;
                case '_': Char('\u2011'); break;
                case '-': Char('\u00AD'); break;
                case '*':
                    // an unknown destination may be left out; the ones used here say so themselves
                    if (!Peek("\\shppict") && !Peek("\\fldinst") && !Peek("\\listtext")) _s.Target = Target.Skip;
                    break;
                case '\\' or '{' or '}': Char(c); break;
                case '\r' or '\n': EndParagraph(true); break;
            }
            return;
        }
        var start = _at;
        while (_at < _rtf.Length && char.IsAsciiLetter(_rtf[_at])) _at++;
        var word = _rtf[start.._at];
        var number = 0;
        var has = false;
        var from = _at;
        if (_at < _rtf.Length && _rtf[_at] == '-') _at++;
        while (_at < _rtf.Length && char.IsAsciiDigit(_rtf[_at])) _at++;
        if (_at > from) has = int.TryParse(_rtf.AsSpan(from, _at - from), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out number);
        if (_at < _rtf.Length && _rtf[_at] == ' ') _at++;
        if (word != "u") Flush();
        Word(word, number, has);
    }

    private bool Peek(string word) => string.CompareOrdinal(_rtf, _at, word, 0, word.Length) == 0;

    private void Flush()
    {
        if (_bytes.Count == 0) return;
        var e = _fonts.TryGetValue(_s.Font, out var f) && f.Encoding is { } own ? own : _encoding;
        var text = e.GetString([.. _bytes]);
        _bytes.Clear();
        foreach (var ch in text) Char(ch);
    }

    private void Char(char c)
    {
        switch (_s.Target)
        {
            case Target.Text:
                if (!_s.Hidden) Append((_s.Upper ? char.ToUpper(c, System.Globalization.CultureInfo.CurrentCulture) : c).ToString());
                break;
            case Target.Fonts:
                if (c != ';')
                {
                    _name.Append(c);
                    break;
                }
                if (_fontId >= 0) _fonts[_fontId] = (_name.ToString().Trim(), _fonts.GetValueOrDefault(_fontId).Encoding);
                _name.Clear();
                break;
            case Target.Colors when c == ';':
                _colors.Add(_colorSet ? Rgba.From(255, (byte)_red, (byte)_green, (byte)_blue) : null);
                _colorSet = false;
                _red = _green = _blue = 0;
                break;
            case Target.Styles:
                if (c != ';')
                {
                    _name.Append(c);
                    break;
                }
                var name = _name.ToString().Trim();
                _name.Clear();
                if (name.StartsWith("heading ", StringComparison.OrdinalIgnoreCase) && name.Length > 8 && char.IsAsciiDigit(name[8]) && name[8] != '0') _headings[_styleId] = name[8] - '0';
                _styleId = 0;
                break;
            case Target.Marker: _marker.Append(c); break;
            case Target.FieldCode: _code.Append(c); break;
        }
    }

    // ───────────── control words ─────────────

    private void Word(string word, int n, bool has)
    {
        var on = !has || n != 0;
        switch (word)
        {
            // destinations
            case "fonttbl": _s.Target = Target.Fonts; return;
            case "colortbl": _s.Target = Target.Colors; return;
            case "stylesheet": _s.Target = Target.Styles; return;
            case "info" or "header" or "footer" or "headerl" or "headerr" or "headerf" or "footerl" or "footerr" or "footerf" or "footnote" or "nonshppict" or "object" or "xe" or "tc" or "listtable" or "listoverridetable" or "generator" or "themedata" or "datastore":
                _s.Target = Target.Skip;
                return;
            case "fldinst": _s.Target = Target.FieldCode; return;
            case "fldrslt": return;
            case "pict":
                if (_s.Target == Target.Skip) return;
                _s.Target = Target.Picture;
                _picture.Clear();
                (_goalWidth, _goalHeight, _scaleX, _scaleY, _pictureKind, _pictureBinary) = (0, 0, 100, 100, null, null);
                return;
            case "listtext" or "pntext":
                _s.Target = Target.Marker;
                _marker.Clear();
                return;
            case "bin":
                var end = Math.Min(_rtf.Length, _at + Math.Max(0, n));
                if (_s.Target == Target.Picture) _pictureBinary = Encoding.Latin1.GetBytes(_rtf[_at..end]);
                _at = end;
                return;
            // text
            case "u":
                Flush();
                Char((char)(n < 0 ? n + 65536 : n));
                _skip = _s.UnicodeSkip;
                return;
            case "uc": _s.UnicodeSkip = Math.Max(0, n); return;
            case "ansicpg": _encoding = Page(n); return;
            case "par" or "sect": EndParagraph(true); return;
            case "line": Char('\n'); return;
            case "tab": Char('\t'); return;
            case "page": _p.PageBreak = true; return;
            case "emdash": Char('—'); return;
            case "endash": Char('–'); return;
            case "lquote": Char('‘'); return;
            case "rquote": Char('’'); return;
            case "ldblquote": Char('“'); return;
            case "rdblquote": Char('”'); return;
            case "bullet": Char('•'); return;
            case "emspace" or "enspace" or "qmspace": Char(' '); return;
        }
        if (_s.Target == Target.Skip) return;
        if (_s.Target == Target.Picture)
        {
            switch (word)
            {
                case "pngblip" or "jpegblip" or "emfblip" or "wmetafile": _pictureKind = word; break;
                case "picwgoal": _goalWidth = n / 20.0; break;
                case "pichgoal": _goalHeight = n / 20.0; break;
                case "picscalex": _scaleX = n; break;
                case "picscaley": _scaleY = n; break;
            }
            return;
        }
        switch (word)
        {
            case "f":
                if (_s.Target == Target.Fonts) _fontId = n;
                _s.Font = n;
                if (_s.Target == Target.Text) _s.Look = _s.Look with { Font = _fonts.TryGetValue(n, out var font) && font.Name.Length > 0 ? font.Name : null };
                return;
            case "fcharset" when _s.Target == Target.Fonts && _fontId >= 0:
                var page = n switch { 0 => 1252, 238 => 1250, 204 => 1251, 161 => 1253, 162 => 1254, 177 => 1255, 178 => 1256, 186 => 1257, 163 => 1258, 128 => 932, 129 => 949, 134 => 936, 136 => 950, 222 => 874, _ => 0 };
                _fonts[_fontId] = ("", page > 0 ? Page(page) : null);
                return;
            case "red": (_red, _colorSet) = (n, true); return;
            case "green": (_green, _colorSet) = (n, true); return;
            case "blue": (_blue, _colorSet) = (n, true); return;
            case "s":
                if (_s.Target == Target.Styles) _styleId = n;
                else _p.Style = n;
                return;
            // characters
            case "plain":
                _s.Look = ClipLook.Plain;
                (_s.Hidden, _s.Upper) = (false, false);
                return;
            case "caps": _s.Upper = on; return;
            case "b": _s.Look = _s.Look with { Bold = on }; return;
            case "i": _s.Look = _s.Look with { Italic = on }; return;
            case "ul" or "uld" or "uldb" or "ulw" or "uldash" or "ulwave": _s.Look = _s.Look with { Underline = on }; return;
            case "ulnone": _s.Look = _s.Look with { Underline = false }; return;
            case "strike" or "striked": _s.Look = _s.Look with { Strike = on }; return;
            case "super": _s.Look = _s.Look with { Superscript = on, Subscript = false }; return;
            case "sub": _s.Look = _s.Look with { Subscript = on, Superscript = false }; return;
            case "nosupersub": _s.Look = _s.Look with { Subscript = false, Superscript = false }; return;
            case "v": _s.Hidden = on; return;
            case "fs": _s.Look = _s.Look with { Size = n is > 0 and < 3200 ? n / 2.0 : null }; return;
            case "cf": _s.Look = _s.Look with { Color = ColorAt(n) }; return;
            case "cb" or "chcbpat" or "highlight": _s.Look = _s.Look with { Background = ColorAt(n) }; return;
            // paragraphs
            case "pard":
                _p = new Para { PageBreak = _p.PageBreak };
                return;
            case "ql": _p.Align = ClipAlign.Left; return;
            case "qc": _p.Align = ClipAlign.Center; return;
            case "qr": _p.Align = ClipAlign.Right; return;
            case "qj": _p.Align = ClipAlign.Justify; return;
            case "li": _p.Left = n / 20.0; return;
            case "ri": _p.Right = n / 20.0; return;
            case "fi": _p.First = n / 20.0; return;
            case "sb": _p.Before = n / 20.0; return;
            case "sa": _p.After = n / 20.0; return;
            case "sl": _p.Line = n is > 0 and < 2400 ? n / 240.0 : null; return;
            case "slmult":
                if (n == 0) _p.Line = null;
                return;
            case "ls": _p.List = n; return;
            case "ilvl": _p.Level = Math.Clamp(n, 0, 8); return;
            case "intbl": _p.InTable = true; return;
            case "outlinelevel" when n is >= 0 and < 9 && _p.Style == 0: _p.Style = -1 - n; return;
            // tables
            case "trowd":
                _defs = [];
                _def = new CellDef();
                _headerRow = false;
                _rowLeft = 0;
                return;
            case "trleft": _rowLeft = n; return;
            case "trhdr": _headerRow = true; return;
            case "cellx":
                _def.Right = n;
                _defs.Add(_def);
                _def = new CellDef();
                return;
            case "clvmgf": _def.MergeStart = true; return;
            case "clvmrg": _def.Merged = true; return;
            case "clmgf": _def.SpanStart = true; return;
            case "clmrg": _def.Spanned = true; return;
            case "clcbpat": _def.Fill = ColorAt(n); return;
            case "clvertalc": _def.VAlign = ClipVAlign.Center; return;
            case "clvertalb": _def.VAlign = ClipVAlign.Bottom; return;
            case "clbrdrt" or "clbrdrl" or "clbrdrb" or "clbrdrr": _def.Lines = true; return;
            case "cell": EndCell(); return;
            case "row": EndRow(); return;
        }
    }

    private Rgba? ColorAt(int n) => n > 0 && n < _colors.Count ? _colors[n] : null;

    // ───────────── building ─────────────

    private ClipParagraph Open()
    {
        if (_open is { } p) return p;
        if (!_p.InTable) EndTable();
        var heading = _p.Style < 0 ? -_p.Style : _headings.GetValueOrDefault(_p.Style);
        p = _open = new ClipParagraph
        {
            Heading = heading, Align = _p.Align, Left = Not0(_p.Left), Right = Not0(_p.Right), First = Not0(_p.First), Before = _p.Before, After = _p.After, Line = _p.Line, PageBreakBefore = _p.PageBreak,
        };
        _p.PageBreak = false;
        var m = _marker.ToString().Trim(' ', '\t', '\u00A0');
        _marker.Clear();
        if (m.Length == 0) return p;
        p.ListId = _p.List > 0 ? _p.List : 1;
        p.Level = _p.Level;
        p.Left = p.Right = p.First = null;
        var core = m.TrimEnd('.', ')').TrimStart('(');
        if (core.Contains('.')) core = core[(core.LastIndexOf('.') + 1)..];
        if (core.Length > 0 && char.IsAsciiLetterOrDigit(core[0]) && m != "o")
        {
            p.List = ClipList.Number;
            p.NumberFormat = char.IsAsciiDigit(core[0]) ? "decimal" : core is "i" or "ii" or "iii" or "iv" or "v" ? "lowerRoman" : core is "I" or "II" or "III" or "IV" or "V" ? "upperRoman" : char.IsAsciiLetterUpper(core[0]) ? "upperLetter" : "lowerLetter";
            if (int.TryParse(core, out var first)) p.Start = first;
        }
        else p.List = ClipList.Bullet;
        return p;

        static double? Not0(double? v) => v is { } x && Math.Abs(x) > 0.1 ? x : null;
    }

    private void Append(string text)
    {
        var p = Open();
        var look = _link is null ? _s.Look : _s.Look with { Link = _link };
        if (p.Runs is [.., { Picture: null } last] && last.Look == look) p.Runs[^1] = last with { Text = last.Text + text };
        else p.Runs.Add(new ClipRun(text, look));
    }

    private void EndParagraph(bool marked)
    {
        if (_s.Target != Target.Text) return;
        var p = Open();
        _open = null;
        if (marked && _table is null) _paragraphs = true;
        if (_p.InTable) _cell.Add(p);
        else _result.Blocks.Add(p);
    }

    private void EndPicture()
    {
        if (_s.Target == Target.Skip) return;
        byte[]? bytes = _pictureBinary;
        try
        {
            if (bytes is null && _picture.Length > 0) bytes = Convert.FromHexString(string.Concat(_picture.ToString().Where(char.IsAsciiHexDigit)));
        }
        catch (FormatException)
        {
            bytes = null;
        }
        _picture.Clear();
        // plain metafiles have no header of their own; the picture is normally there a second time as PNG
        if (bytes is not { Length: > 0 } || _pictureKind is null or "wmetafile") return;
        double? w = _goalWidth > 0 ? _goalWidth * _scaleX / 100 : null, h = _goalHeight > 0 ? _goalHeight * _scaleY / 100 : null;
        Open().Runs.Add(new ClipRun("", _s.Look) { Picture = new ClipPicture(bytes, w, h, "") });
    }

    private void EndCell()
    {
        _p.InTable = true;
        if (_open is not null || _cell.Count == 0) EndParagraph(false);
        _table ??= new ClipTable();
        _row ??= new ClipRow();
        var c = new ClipCell();
        c.Blocks.AddRange(_cell);
        _cell = [];
        _row.Cells.Add(c);
        _paragraphs = true;
    }

    private void EndRow()
    {
        if (_table is null || _row is null) return;
        if (_table.Rows.Count == 0)
        {
            var left = _rowLeft;
            foreach (var d in _defs)
            {
                _table.Widths.Add(Math.Max(0, d.Right - left) / 20.0);
                left = d.Right;
            }
        }
        var cells = new List<ClipCell>();
        for (var i = 0; i < _row.Cells.Count; i++)
        {
            var c = _row.Cells[i];
            if (i < _defs.Count)
            {
                var d = _defs[i];
                if (d.Spanned && cells.Count > 0)
                {
                    cells[^1].Span++;
                    continue;
                }
                (c.Fill, c.VAlign, c.Merged, c.Rows) = (d.Fill, d.VAlign, d.Merged, d.MergeStart ? 2 : 1);
                _table.Borders |= d.Lines;
            }
            cells.Add(c);
        }
        _row.Cells.Clear();
        _row.Cells.AddRange(cells);
        _row.Header = _headerRow;
        _table.Rows.Add(_row);
        _row = null;
    }

    private void EndTable()
    {
        if (_table is not { } t) return;
        _table = null;
        _row = null;
        if (t.Rows.Count > 0) _result.Blocks.Add(t);
    }
}
