using System.Text;
using BetterNotepad.Office.Rtf;

namespace BetterNotepad.Office.Legacy.Rtf;

/// <summary>Page setup: of the document as the start of every section, and of one section.</summary>
internal sealed class RtfSection
{
    /// <summary>Notes: where, how numbered.</summary>
    public sealed class NoteKind
    {
        public string? Place, Format, Restart;
        public int Start = 1;

        public NoteKind Clone() => (NoteKind)MemberwiseClone();

        public string Xml(string name)
        {
            var inner = (Place is null ? "" : $"<w:pos w:val=\"{Place}\"/>") + (Format is null ? "" : $"<w:numFmt w:val=\"{Format}\"/>") + (Start > 1 ? $"<w:numStart w:val=\"{Start}\"/>" : "") + (Restart is null ? "" : $"<w:numRestart w:val=\"{Restart}\"/>");
            return inner.Length == 0 ? "" : $"<w:{name}Pr>{inner}</w:{name}Pr>";
        }
    }

    // Word on a metric system, where the file says nothing
    private int _width = 12240, _height = 15840, _left = 1417, _right = 1417, _top = 1417, _bottom = 1417, _gutter, _header = 708, _footer = 708;
    private int _kind = 2, _columns = 1, _gap = 708, _column, _pageStart = 1, _paperFirst, _paperOther, _lines, _linesFrom = 1, _linesGap, _linesKind, _align, _direction, _grid, _pitch, _expand, _borderOptions;
    private bool _landscape, _title, _between, _pageRestart, _bidi, _rtlGutter;
    private string? _format;
    private readonly SortedDictionary<int, int> _widths = [], _gaps = [];
    private readonly RtfBorder?[] _borders = new RtfBorder?[4];

    public NoteKind Footnotes { get; private init; } = new();

    public NoteKind Endnotes { get; private init; } = new();

    /// <summary>Its headers and footers: "header default" → the reference.</summary>
    public SortedDictionary<string, string> Heads { get; init; } = new(StringComparer.Ordinal);

    /// <summary>A section that starts as this one (the document) says.</summary>
    public RtfSection New() => new()
    {
        _width = _width, _height = _height, _left = _left, _right = _right, _top = _top, _bottom = _bottom, _gutter = _gutter, _landscape = _landscape, _pageStart = _pageStart, _bidi = _bidi, _rtlGutter = _rtlGutter,
        Footnotes = Footnotes.Clone(), Endnotes = Endnotes.Clone(),
    };

    /// <summary>The section behind this one, when it does not say anything about itself: it goes on the same way, with the headers of the one before.</summary>
    public RtfSection Next()
    {
        var s = New();
        (s._width, s._height, s._left, s._right, s._top, s._bottom, s._gutter, s._header, s._footer) = (_width, _height, _left, _right, _top, _bottom, _gutter, _header, _footer);
        (s._kind, s._columns, s._gap, s._lines, s._linesFrom, s._linesGap, s._linesKind, s._align, s._direction, s._grid, s._pitch, s._expand) = (_kind, _columns, _gap, _lines, _linesFrom, _linesGap, _linesKind, _align, _direction, _grid, _pitch, _expand);
        (s._landscape, s._title, s._between, s._bidi, s._rtlGutter, s._format, s._borderOptions, s._pageStart) = (_landscape, _title, _between, _bidi, _rtlGutter, _format, _borderOptions, 1);
        foreach (var (k, v) in _widths) s._widths[k] = v;
        foreach (var (k, v) in _gaps) s._gaps[k] = v;
        _borders.CopyTo(s._borders, 0);
        return s;
    }

    public void SetBorder(int side, Func<RtfBorder, RtfBorder> change) => _borders[side] = change(_borders[side] ?? RtfBorder.New);

    /// <summary>Words about the pages of the whole document. False: not one of them.</summary>
    public bool DocumentWord(RtfScanner t)
    {
        var n = t.Number;
        switch (t.Word)
        {
            case "paperw": _width = Size(n, _width); return true;
            case "paperh": _height = Size(n, _height); return true;
            case "margl": _left = Margin(n); return true;
            case "margr": _right = Margin(n); return true;
            case "margt": _top = Math.Clamp(n, -31680, 31680); return true;
            case "margb": _bottom = Math.Clamp(n, -31680, 31680); return true;
            case "gutter": _gutter = Margin(n); return true;
            case "landscape": _landscape = t.On; return true;
            case "pgnstart": _pageStart = n; return true;
            case "rtlgutter": _rtlGutter = true; return true;
            case "rtldoc": _bidi = true; return true;
            case "ftnbj": Footnotes.Place = null; return true;
            case "ftntj": Footnotes.Place = "beneathText"; return true;
            case "endnotes": Footnotes.Place = "sectEnd"; return true;
            case "enddoc": Footnotes.Place = "docEnd"; return true;
            case "aenddoc": Endnotes.Place = null; return true;
            case "aendnotes": Endnotes.Place = "sectEnd"; return true;
        }
        return Notes(t, "ftn", Footnotes, false) || Notes(t, "aftn", Endnotes, true);
    }

    private static int Size(int n, int otherwise) => n is >= 144 and <= 31680 ? n : otherwise;

    private static int Margin(int n) => Math.Clamp(n, 0, 31680);

    private static bool Notes(RtfScanner t, string prefix, NoteKind k, bool end)
    {
        if (!t.Word.StartsWith(prefix, StringComparison.Ordinal)) return false;
        switch (t.Word[prefix.Length..])
        {
            case "start": k.Start = Math.Max(1, t.Number); return true;
            case "rstcont": k.Restart = null; return true;
            case "restart": k.Restart = "eachSect"; return true;
            case "rstpg": k.Restart = "eachPage"; return true;
            // (footnotes count 1, 2, 3 where nothing is said, endnotes i, ii, iii)
            case "nar": k.Format = end ? "decimal" : null; return true;
            case "nalc": k.Format = "lowerLetter"; return true;
            case "nauc": k.Format = "upperLetter"; return true;
            case "nrlc": k.Format = end ? null : "lowerRoman"; return true;
            case "nruc": k.Format = "upperRoman"; return true;
            case "nchi": k.Format = "chicago"; return true;
            default: return false;
        }
    }

    /// <summary>False: not a word of sections.</summary>
    public bool Word(RtfState s, RtfScanner t)
    {
        var n = t.Number;
        switch (t.Word)
        {
            case "sbknone": _kind = 0; return true;
            case "sbkcol": _kind = 1; return true;
            case "sbkpage": _kind = 2; return true;
            case "sbkeven": _kind = 3; return true;
            case "sbkodd": _kind = 4; return true;
            case "pgwsxn": _width = Size(n, _width); return true;
            case "pghsxn": _height = Size(n, _height); return true;
            case "marglsxn": _left = Margin(n); return true;
            case "margrsxn": _right = Margin(n); return true;
            case "margtsxn": _top = Math.Clamp(n, -31680, 31680); return true;
            case "margbsxn": _bottom = Math.Clamp(n, -31680, 31680); return true;
            case "guttersxn": _gutter = Margin(n); return true;
            case "headery": _header = Margin(n); return true;
            case "footery": _footer = Margin(n); return true;
            case "lndscpsxn": _landscape = t.On; return true;
            case "titlepg": _title = t.On; return true;
            case "cols": _columns = Math.Clamp(n, 1, 45); return true;
            case "colsx": _gap = Margin(n); return true;
            case "colno": _column = n; return true;
            case "colw" when _column is >= 1 and <= 45: _widths[_column] = Margin(n); return true;
            case "colsr" when _column is >= 1 and <= 45: _gaps[_column] = Margin(n); return true;
            case "linebetcol": _between = t.On; return true;
            case "pgnstarts": _pageStart = n; return true;
            case "pgnrestart": _pageRestart = t.On; return true;
            case "pgncont": _pageRestart = false; return true;
            case "pgndec": _format = null; return true;
            case "pgnucrm": _format = "upperRoman"; return true;
            case "pgnlcrm": _format = "lowerRoman"; return true;
            case "pgnucltr": _format = "upperLetter"; return true;
            case "pgnlcltr": _format = "lowerLetter"; return true;
            case "pgnid": _format = "numberInDash"; return true;
            case "linemod": _lines = Math.Clamp(n, 0, 100); return true;
            case "linex": _linesGap = Margin(n); return true;
            case "linestarts": _linesFrom = n; return true;
            case "linerestart": _linesKind = 1; return true;
            case "lineppage": _linesKind = 0; return true;
            case "linecont": _linesKind = 2; return true;
            case "vertalt": _align = 0; return true;
            case "vertalc": _align = 1; return true;
            case "vertalj": _align = 2; return true;
            case "vertal" or "vertalb": _align = 3; return true;
            case "binfsxn": _paperFirst = n; return true;
            case "binsxn": _paperOther = n; return true;
            case "rtlsect": _bidi = true; return true;
            case "ltrsect": _bidi = false; return true;
            case "stextflow": _direction = n; return true;
            case "sectlinegrid": _pitch = n; return true;
            case "sectexpand": _expand = n; return true;
            case "sectdefaultcl": _grid = 0; return true;
            case "sectspecifycl": _grid = 1; return true;
            case "sectspecifyl": _grid = 2; return true;
            case "sectspecifygen": _grid = 3; return true;
            case "pgbrdropt": _borderOptions = n; return true;
            case "pgbrdrt": s.StartBorder(RtfBorderPlace.Page, 0); return true;
            case "pgbrdrl": s.StartBorder(RtfBorderPlace.Page, 1); return true;
            case "pgbrdrb": s.StartBorder(RtfBorderPlace.Page, 2); return true;
            case "pgbrdrr": s.StartBorder(RtfBorderPlace.Page, 3); return true;
            case "sftnbj": Footnotes.Place = null; return true;
            case "sftntj": Footnotes.Place = "beneathText"; return true;
        }
        return Notes(t, "sftn", Footnotes, false) || Notes(t, "saftn", Endnotes, true);
    }

    private static readonly string[] Sides = ["top", "left", "bottom", "right"];

    public string Xml(RtfTables tables, bool first)
    {
        var sb = new StringBuilder("<w:sectPr>");
        foreach (var head in Heads.Values) sb.Append(head);
        sb.Append(Footnotes.Xml("footnote")).Append(Endnotes.Xml("endnote"));
        sb.Append($"<w:type w:val=\"{_kind switch { 0 => "continuous", 1 => "nextColumn", 3 => "evenPage", 4 => "oddPage", _ => "nextPage" }}\"/>");
        sb.Append($"<w:pgSz w:w=\"{_width}\" w:h=\"{_height}\"{(_landscape ? " w:orient=\"landscape\"" : "")}/>");
        sb.Append($"<w:pgMar w:top=\"{_top}\" w:right=\"{_right}\" w:bottom=\"{_bottom}\" w:left=\"{_left}\" w:header=\"{_header}\" w:footer=\"{_footer}\" w:gutter=\"{_gutter}\"/>");
        if (_paperFirst > 0 || _paperOther > 0) sb.Append($"<w:paperSrc w:first=\"{_paperFirst}\" w:other=\"{_paperOther}\"/>");
        if (_borders.Any(static b => b is not null and not { Line: "nil" }))
        {
            sb.Append($"<w:pgBorders{((_borderOptions >> 3 & 3) == 1 ? " w:zOrder=\"back\"" : "")}{((_borderOptions & 7) switch { 1 => " w:display=\"firstPage\"", 2 => " w:display=\"notFirstPage\"", _ => "" })}{((_borderOptions >> 5 & 7) == 1 ? " w:offsetFrom=\"page\"" : "")}>");
            for (var i = 0; i < 4; i++)
                if (_borders[i] is { } b) sb.Append(tables.BorderXml(Sides[i], b));
            sb.Append("</w:pgBorders>");
        }
        if (_lines > 0) sb.Append($"<w:lnNumType w:countBy=\"{_lines}\"{(_linesFrom > 1 ? $" w:start=\"{_linesFrom - 1}\"" : "")}{(_linesGap > 0 ? $" w:distance=\"{_linesGap}\"" : "")}{_linesKind switch { 1 => " w:restart=\"newSection\"", 2 => " w:restart=\"continuous\"", _ => "" }}/>");
        var start = _pageRestart || first && _pageStart != 1;
        if (_format is not null || start) sb.Append($"<w:pgNumType{(_format is null ? "" : $" w:fmt=\"{_format}\"")}{(start ? $" w:start=\"{Math.Max(0, _pageStart)}\"" : "")}/>");
        sb.Append($"<w:cols{(_columns > 1 ? $" w:num=\"{_columns}\"" : "")}{(_between ? " w:sep=\"1\"" : "")} w:space=\"{_gap}\"");
        if (_columns > 1 && _widths.Count > 0)
        {
            sb.Append(" w:equalWidth=\"0\">");
            for (var i = 1; i <= _columns; i++) sb.Append($"<w:col w:w=\"{_widths.GetValueOrDefault(i, 1440)}\"{(i < _columns ? $" w:space=\"{_gaps.GetValueOrDefault(i, _gap)}\"" : "")}/>");
            sb.Append("</w:cols>");
        }
        else sb.Append("/>");
        if (_align > 0) sb.Append($"<w:vAlign w:val=\"{_align switch { 1 => "center", 2 => "both", _ => "bottom" }}\"/>");
        if (_title) sb.Append("<w:titlePg/>");
        if (_direction is 1 or 3 or 4 or 5) sb.Append($"<w:textDirection w:val=\"{_direction switch { 1 => "tbRl", 3 => "btLr", 4 => "lrTbV", _ => "tbRlV" }}\"/>");
        if (_bidi) sb.Append("<w:bidi/>");
        if (_rtlGutter) sb.Append("<w:rtlGutter/>");
        if (_pitch > 0) sb.Append($"<w:docGrid{_grid switch { 1 => " w:type=\"linesAndChars\"", 2 => " w:type=\"lines\"", 3 => " w:type=\"snapToChars\"", _ => "" }} w:linePitch=\"{_pitch}\"{(_expand != 0 ? $" w:charSpace=\"{_expand}\"" : "")}/>");
        return sb.Append("</w:sectPr>").ToString();
    }
}
