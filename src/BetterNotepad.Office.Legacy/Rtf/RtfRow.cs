using System.Globalization;
using System.Text;
using BetterNotepad.Office.Rtf;

namespace BetterNotepad.Office.Legacy.Rtf;

/// <summary>The definition of a table row, from \trowd on.</summary>
internal sealed class RtfRow(RtfTables tables)
{
    private sealed class Cell
    {
        public int Edge, Merge, Vertical, Align, Flow, Width, WidthKind;
        public bool NoWrap, Fit, HideMark;
        public readonly RtfBorder?[] Borders = new RtfBorder?[6];
        public RtfShade? Shade;
        public readonly int?[] Padding = new int?[4];
    }

    private static readonly string[] Sides = ["top", "left", "bottom", "right", "insideH", "insideV"], CellSides = ["top", "left", "bottom", "right", "tl2br", "tr2bl"];

    private readonly List<Cell> _cells = [];
    private Cell _next = new();
    private readonly RtfBorder?[] _borders = new RtfBorder?[6];
    private readonly int?[] _padding = new int?[4];
    private int _left, _gap, _height, _align, _width, _widthKind, _spacing, _style = -1, _look;
    private int? _indent;
    private bool _header, _keep, _autofit, _bidi, _noOverlap;
    private readonly SortedDictionary<string, string> _place = new(StringComparer.Ordinal);

    public int Count => _cells.Count;

    /// <summary>A border of the row or of the cell being described.</summary>
    public void SetBorder(RtfBorderPlace place, int side, Func<RtfBorder, RtfBorder> change)
    {
        var borders = place == RtfBorderPlace.Row ? _borders : _next.Borders;
        borders[side] = change(borders[side] ?? RtfBorder.New);
    }

    /// <summary>False: not a word of rows and cells.</summary>
    public bool Word(RtfState s, RtfScanner t)
    {
        var n = t.Number;
        switch (t.Word)
        {
            case "cellx":
                if (_cells.Count >= 200) return true;
                _next.Edge = n;
                _cells.Add(_next);
                _next = new Cell();
                return true;
            case "trgaph": _gap = Math.Max(0, n); return true;
            case "trleft": _left = n; return true;
            case "tblind": _indent = n; return true;
            case "tblindtype":
                if (n != 3) _indent = null;
                return true;
            case "trrh": _height = n; return true;
            case "trhdr": _header = true; return true;
            case "trkeep": _keep = true; return true;
            case "trql": _align = 0; return true;
            case "trqc": _align = 1; return true;
            case "trqr": _align = 2; return true;
            case "rtlrow": _bidi = true; return true;
            case "ltrrow": _bidi = false; return true;
            case "trautofit": _autofit = t.On; return true;
            case "trftsWidth": _widthKind = n; return true;
            case "trwWidth": _width = n; return true;
            case "ts": _style = n; return true;
            case "tabsnoovrlp": _noOverlap = true; return true;
            case "trspdl" or "trspdt" or "trspdb" or "trspdr": _spacing = Math.Max(_spacing, n); return true;
            case "trpaddt": _padding[0] = n; return true;
            case "trpaddl": _padding[1] = n; return true;
            case "trpaddb": _padding[2] = n; return true;
            case "trpaddr": _padding[3] = n; return true;
            case "tblrsid" or "irow" or "irowband" or "lastrow" or "trpaddfl" or "trpaddfr" or "trpaddft" or "trpaddfb" or "trspdfl" or "trspdfr" or "trspdft" or "trspdfb" or "trftsWidthB" or "trftsWidthA" or "trwWidthB" or "trwWidthA": return true;
            case "tbllkhdrrows": _look |= 0x20; return true;
            case "tbllklastrow": _look |= 0x40; return true;
            case "tbllkhdrcols": _look |= 0x80; return true;
            case "tbllklastcol": _look |= 0x100; return true;
            case "tbllknorowband": _look |= 0x200; return true;
            case "tbllknocolband": _look |= 0x400; return true;
            case "trbrdrt": s.StartBorder(RtfBorderPlace.Row, 0); return true;
            case "trbrdrl": s.StartBorder(RtfBorderPlace.Row, 1); return true;
            case "trbrdrb": s.StartBorder(RtfBorderPlace.Row, 2); return true;
            case "trbrdrr": s.StartBorder(RtfBorderPlace.Row, 3); return true;
            case "trbrdrh": s.StartBorder(RtfBorderPlace.Row, 4); return true;
            case "trbrdrv": s.StartBorder(RtfBorderPlace.Row, 5); return true;
            // cells
            case "clbrdrt": s.StartBorder(RtfBorderPlace.Cell, 0); return true;
            case "clbrdrl": s.StartBorder(RtfBorderPlace.Cell, 1); return true;
            case "clbrdrb": s.StartBorder(RtfBorderPlace.Cell, 2); return true;
            case "clbrdrr": s.StartBorder(RtfBorderPlace.Cell, 3); return true;
            case "cldglu": s.StartBorder(RtfBorderPlace.Cell, 4); return true;
            case "cldgll": s.StartBorder(RtfBorderPlace.Cell, 5); return true;
            case "clmgf": _next.Merge = 2; return true;
            case "clmrg": _next.Merge = 1; return true;
            case "clvmgf": _next.Vertical = 2; return true;
            case "clvmrg": _next.Vertical = 1; return true;
            case "clvertalt": _next.Align = 0; return true;
            case "clvertalc": _next.Align = 1; return true;
            case "clvertalb": _next.Align = 2; return true;
            case "cltxlrtb": _next.Flow = 0; return true;
            case "cltxtbrl": _next.Flow = 1; return true;
            case "cltxbtlr": _next.Flow = 3; return true;
            case "cltxlrtbv": _next.Flow = 4; return true;
            case "cltxtbrlv": _next.Flow = 5; return true;
            case "clNoWrap": _next.NoWrap = true; return true;
            case "clFitText": _next.Fit = true; return true;
            case "clhidemark": _next.HideMark = true; return true;
            case "clftsWidth": _next.WidthKind = n; return true;
            case "clwWidth": _next.Width = n; return true;
            // Word has the names of these two the wrong way round, and everybody follows it
            case "clpadl": _next.Padding[0] = n; return true;
            case "clpadt": _next.Padding[1] = n; return true;
            case "clpadb": _next.Padding[2] = n; return true;
            case "clpadr": _next.Padding[3] = n; return true;
            case "clpadfl" or "clpadft" or "clpadfb" or "clpadfr": return true;
            case "clcbpat": _next.Shade = (_next.Shade ?? default) with { Back = n }; return true;
            case "clcfpat": _next.Shade = (_next.Shade ?? default) with { Front = n }; return true;
            case "clshdng": _next.Shade = (_next.Shade ?? default) with { Percent = n }; return true;
            case "clshdrawnil" or "clcbpatraw" or "clcfpatraw" or "clshdngraw": return true;
            // a table text goes around
            case "tposx" or "tposnegx": return Place("tblpX", n);
            case "tposy" or "tposnegy": return Place("tblpY", n);
            case "tposxl": return Place("tblpXSpec", "left");
            case "tposxc": return Place("tblpXSpec", "center");
            case "tposxr": return Place("tblpXSpec", "right");
            case "tposxi": return Place("tblpXSpec", "inside");
            case "tposxo": return Place("tblpXSpec", "outside");
            case "tposyt": return Place("tblpYSpec", "top");
            case "tposyc": return Place("tblpYSpec", "center");
            case "tposyb": return Place("tblpYSpec", "bottom");
            case "tposyin": return Place("tblpYSpec", "inside");
            case "tposyout" or "tposyoutv": return Place("tblpYSpec", "outside");
            case "tphmrg": return Place("horzAnchor", "margin");
            case "tphpg": return Place("horzAnchor", "page");
            case "tphcol": return Place("horzAnchor", "text");
            case "tpvmrg": return Place("vertAnchor", "margin");
            case "tpvpg": return Place("vertAnchor", "page");
            case "tpvpara": return Place("vertAnchor", "text");
            case "tdfrmtxtLeft": return Place("leftFromText", n);
            case "tdfrmtxtRight": return Place("rightFromText", n);
            case "tdfrmtxtTop": return Place("topFromText", n);
            case "tdfrmtxtBottom": return Place("bottomFromText", n);
        }
        if (RtfTables.Pattern(t.Word, "clbg") is { } pattern)
        {
            _next.Shade = (_next.Shade ?? default) with { Pattern = pattern };
            return true;
        }
        return RtfTables.Pattern(t.Word, "trbg") is not null || t.Word is "trcbpat" or "trcfpat" or "trshdng";
    }

    private bool Place(string name, object value)
    {
        _place[name] = Convert.ToString(value, CultureInfo.InvariantCulture)!;
        return true;
    }

    // ───────────── writing ─────────────

    /// <summary>Rows that stand somewhere else are another table, even without a paragraph between them.</summary>
    public string Frame => string.Join(';', _place.Select(static p => p.Key + "=" + p.Value));

    /// <summary>Its vertical edges: as many as the text has cells, whatever the definition says.</summary>
    public int[] Edges(int cells)
    {
        var edges = new int[cells + 1];
        edges[0] = _left;
        for (var i = 0; i < cells; i++) edges[i + 1] = Math.Max(edges[i], i < _cells.Count ? _cells[i].Edge : edges[i] + 1440);
        return edges;
    }

    private string BordersXml()
    {
        if (_borders.All(static b => b is null or { Line: "nil" })) return "";
        var sb = new StringBuilder("<w:tblBorders>");
        for (var i = 0; i < 6; i++)
            if (_borders[i] is { } b) sb.Append(tables.BorderXml(Sides[i], b));
        return sb.Append("</w:tblBorders>").ToString();
    }

    private string PaddingXml()
    {
        var sb = new StringBuilder("<w:tblCellMar>");
        for (var i = 0; i < 4; i++) sb.Append($"<w:{Sides[i]} w:w=\"{Math.Max(0, _padding[i] ?? (i is 1 or 3 ? _gap : 0))}\" w:type=\"dxa\"/>");
        return sb.Append("</w:tblCellMar>").ToString();
    }

    /// <summary>What belongs to the whole table, taken from its first row.</summary>
    public string TableXml(Func<int, string?> styleId)
    {
        var sb = new StringBuilder("<w:tblPr>");
        if (_style >= 0 && styleId(_style) is { } id) sb.Append($"<w:tblStyle w:val=\"{id}\"/>");
        if (_place.Count > 0) sb.Append("<w:tblpPr").Append(string.Concat(_place.Select(static p => $" w:{p.Key}=\"{p.Value}\""))).Append("/>");
        if (_noOverlap) sb.Append("<w:tblOverlap w:val=\"never\"/>");
        if (_bidi) sb.Append("<w:bidiVisual/>");
        sb.Append(_widthKind switch { 2 when _width > 0 => $"<w:tblW w:w=\"{_width}\" w:type=\"pct\"/>", 3 when _width > 0 => $"<w:tblW w:w=\"{_width}\" w:type=\"dxa\"/>", _ => "<w:tblW w:w=\"0\" w:type=\"auto\"/>" });
        if (_align > 0) sb.Append($"<w:jc w:val=\"{(_align == 1 ? "center" : "right")}\"/>");
        if (_spacing > 0) sb.Append($"<w:tblCellSpacing w:w=\"{_spacing}\" w:type=\"dxa\"/>");
        // edges are counted to the line of the table, the indent to its text
        if (_place.Count == 0 && _align == 0 && (_indent ?? _left + _gap) is not 0 and var indent) sb.Append($"<w:tblInd w:w=\"{indent}\" w:type=\"dxa\"/>");
        sb.Append(BordersXml());
        if (!_autofit) sb.Append("<w:tblLayout w:type=\"fixed\"/>");
        return sb.Append(PaddingXml()).Append($"<w:tblLook w:val=\"{_look:X4}\"/></w:tblPr>").ToString();
    }

    /// <param name="grid">All vertical edges of the table.</param>
    /// <param name="cells">The paragraphs of its cells.</param>
    public void Write(StringBuilder sb, int[] grid, RtfRow first, IReadOnlyList<string> cells)
    {
        var edges = Edges(cells.Count);
        int At(int edge) => Nearest(grid, edge);
        sb.Append("<w:tr>");
        if (this != first)
        {
            var own = (BordersXml() is var b && b != first.BordersXml() ? b : "") + (PaddingXml() is var p && p != first.PaddingXml() ? p : "");
            if (own.Length > 0) sb.Append("<w:tblPrEx>").Append(own).Append("</w:tblPrEx>");
        }
        int before = At(edges[0]), after = grid.Length - 1 - At(edges[^1]);
        var row = new StringBuilder();
        if (before > 0) row.Append($"<w:gridBefore w:val=\"{before}\"/>");
        if (after > 0) row.Append($"<w:gridAfter w:val=\"{after}\"/>");
        if (before > 0) row.Append($"<w:wBefore w:w=\"{edges[0] - grid[0]}\" w:type=\"dxa\"/>");
        if (after > 0) row.Append($"<w:wAfter w:w=\"{grid[^1] - edges[^1]}\" w:type=\"dxa\"/>");
        if (_keep) row.Append("<w:cantSplit/>");
        if (_height != 0) row.Append($"<w:trHeight w:val=\"{Math.Abs((long)_height)}\"{(_height < 0 ? " w:hRule=\"exact\"" : "")}/>");
        if (_header) row.Append("<w:tblHeader/>");
        if (_align > 0) row.Append($"<w:jc w:val=\"{(_align == 1 ? "center" : "right")}\"/>");
        if (row.Length > 0) sb.Append("<w:trPr>").Append(row).Append("</w:trPr>");
        for (var i = 0; i < cells.Count; i++)
        {
            var c = i < _cells.Count ? _cells[i] : new Cell();
            var last = i;
            while (c.Merge == 2 && last + 1 < cells.Count && last + 1 < _cells.Count && _cells[last + 1].Merge == 1) last++;
            int left = edges[i], right = edges[last + 1], span = Math.Max(1, At(right) - At(left));
            sb.Append(c.WidthKind == 2 && last == i ? $"<w:tc><w:tcPr><w:tcW w:w=\"{c.Width}\" w:type=\"pct\"/>" : $"<w:tc><w:tcPr><w:tcW w:w=\"{(c.WidthKind == 3 && c.Width > 0 && last == i ? c.Width : right - left)}\" w:type=\"dxa\"/>");
            if (span > 1) sb.Append($"<w:gridSpan w:val=\"{span}\"/>");
            if (c.Vertical != 0) sb.Append(c.Vertical == 1 ? "<w:vMerge/>" : "<w:vMerge w:val=\"restart\"/>");
            CellXml(sb, c, last < _cells.Count ? _cells[last] : c);
            sb.Append("</w:tcPr>").Append(cells[i]);
            // text of merged parts would be lost otherwise
            for (var n = i + 1; n <= last; n++)
                if (cells[n].Contains("<w:t", StringComparison.Ordinal) || cells[n].Contains("<w:drawing", StringComparison.Ordinal)) sb.Append(cells[n]);
            sb.Append("</w:tc>");
            i = last;
        }
        sb.Append("</w:tr>");
    }

    private void CellXml(StringBuilder sb, Cell c, Cell end)
    {
        // a merged cell ends with the line of the last of its parts
        RtfBorder?[] borders = [c.Borders[0], c.Borders[1], c.Borders[2], end.Borders[3], c.Borders[4], c.Borders[5]];
        if (borders.Any(static b => b is not null))
        {
            sb.Append("<w:tcBorders>");
            for (var i = 0; i < 6; i++)
                if (borders[i] is { } b) sb.Append(tables.BorderXml(CellSides[i], b));
            sb.Append("</w:tcBorders>");
        }
        if (c.Shade is { } shade) sb.Append(tables.ShadeXml(shade));
        if (c.NoWrap) sb.Append("<w:noWrap/>");
        if (c.Padding.Any(static p => p is not null))
        {
            sb.Append("<w:tcMar>");
            for (var i = 0; i < 4; i++)
                if (c.Padding[i] is { } p) sb.Append($"<w:{Sides[i]} w:w=\"{Math.Max(0, p)}\" w:type=\"dxa\"/>");
            sb.Append("</w:tcMar>");
        }
        if (c.Flow != 0) sb.Append($"<w:textDirection w:val=\"{c.Flow switch { 1 => "tbRl", 3 => "btLr", 4 => "lrTbV", _ => "tbRlV" }}\"/>");
        if (c.Fit) sb.Append("<w:tcFitText/>");
        if (c.Align != 0) sb.Append(c.Align == 1 ? "<w:vAlign w:val=\"center\"/>" : "<w:vAlign w:val=\"bottom\"/>");
        if (c.HideMark) sb.Append("<w:hideMark/>");
    }

    /// <summary>The place of an edge in the grid.</summary>
    private static int Nearest(int[] grid, int edge)
    {
        var at = Array.BinarySearch(grid, edge);
        if (at >= 0) return at;
        at = ~at;
        return at == 0 ? 0 : at >= grid.Length ? grid.Length - 1 : edge - grid[at - 1] <= grid[at] - edge ? at - 1 : at;
    }

    /// <summary>The edges of all rows; ones that are a hair apart (rounding of the program that wrote them) are one.</summary>
    public static int[] Grid(IEnumerable<int[]> rows)
    {
        const int hair = 5;
        var grid = new List<int>();
        foreach (var e in rows.SelectMany(static r => r).Distinct().Order())
            if (grid.Count == 0 || e - grid[^1] > hair) grid.Add(e);
        if (grid.Count == 1) grid.Add(grid[0] + 1440);
        return [.. grid];
    }
}
