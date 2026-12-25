using System.Text;

namespace BetterNotepad.Office.Legacy.Word;

/// <summary>The definition of one table row, kept with the mark at its end.</summary>
internal sealed class DocRow
{
    public sealed class Cell
    {
        public int Merge, Vertical, Align, Flow;
        public bool NoWrap, Fit;
        public readonly string?[] Borders = new string?[4];
        public (string Pattern, string Color, string Fill)? Shading;
        public readonly int?[] Padding = new int?[4];

        /// <summary>The paragraphs inside, as first and last number.</summary>
        public int First, Last;
    }

    private static readonly string[] Sides = ["top", "left", "bottom", "right", "insideH", "insideV"];

    /// <summary>The bits of a set of sides, in the order of <see cref="Sides"/>.</summary>
    private static readonly int[] SideBits = [1, 2, 4, 8];

    public List<int> Edges = [];
    public List<Cell> Cells = [];
    private int _gap, _height, _jc = -1, _spacing;
    private bool _header, _keep, _autofit, _bidi;
    private readonly string?[] _borders = new string?[6];
    private readonly int[] _padding = [0, 108, 0, 108];
    private (int Kind, int Width) _width;
    private int? _indent;
    private readonly PropSet _place = new(["tblpPr", "tblOverlap"]);

    public int LeftPadding => _padding[1];

    public DocRow(IEnumerable<Sprm> changes)
    {
        foreach (var s in changes) Apply(s);
        while (Edges.Count < Cells.Count + 1) Edges.Add(Edges.Count == 0 ? 0 : Edges[^1] + 1440);
    }

    private IEnumerable<Cell> Some(int first, int limit) => Cells.Skip(first).Take(Math.Max(0, limit - first));

    private void Apply(Sprm s)
    {
        var b = s.Value.Span;
        switch (s.Code)
        {
            case 0xD608: Define(b); break;
            case 0x9601:
                if (Edges.Count == 0) break;
                Move(s.I16 - _gap - Edges[0]);
                break;
            case 0x9602:
                if (Edges.Count > 0) Edges[0] += _gap - s.I16;
                (_gap, _padding[1], _padding[3]) = (s.I16, s.I16, s.I16);
                break;
            case 0x5400 or 0x548A: _jc = s.U16; break;
            case 0x9407: _height = s.I16; break;
            case 0x3403 or 0x3466: _keep = s.Byte != 0; break;
            case 0x3404: _header = s.Byte != 0; break;
            case 0x3615: _autofit = s.Byte != 0; break;
            case 0x560B: _bidi = s.U16 != 0; break;
            case 0xF614 when b.Length >= 3: _width = (b[0], DocFile.I16(b, 1)); break;
            case 0xF661 when b.Length >= 3 && b[0] is 0 or 3: _indent = b[0] == 3 ? DocFile.I16(b, 1) : 0; break;
            case 0xD605 or 0xD613:
                var size = s.Code == 0xD605 ? 4 : 8;
                for (var i = 0; i < 6 && (i + 1) * size <= b.Length; i++) _borders[i] = DocLook.Border(Sides[i], b.Slice(i * size, size));
                break;
            case 0xD620 or 0xD62F when b.Length >= 7:
                foreach (var c in Some(b[0], b[1]))
                    for (var i = 0; i < 4; i++)
                        if ((b[2] & SideBits[i]) != 0) c.Borders[i] = CellBorder(i, b[3..]);
                break;
            case 0xD61A or 0xD61B or 0xD61C or 0xD61D:
                // full colors for the lines given before by a number of a color
                for (var i = 0; i < Cells.Count && (i + 1) * 4 <= b.Length; i++)
                    if (Cells[i].Borders[s.Code - 0xD61A] is { } border && border.IndexOf("w:color=\"", StringComparison.Ordinal) is > 0 and var at) Cells[i].Borders[s.Code - 0xD61A] = border[..(at + 9)] + DocLook.Color(b.Slice(i * 4, 4)) + "\"/>";
                break;
            case 0xD609:
                for (var i = 0; i < Cells.Count && (i + 1) * 2 <= b.Length; i++) Cells[i].Shading = DocLook.Shading(b.Slice(i * 2, 2));
                break;
            case 0xD612 or 0xD616 or 0xD60C:
                var from = s.Code == 0xD612 ? 0 : s.Code == 0xD616 ? 22 : 44;
                for (var i = 0; from + i < Cells.Count && (i + 1) * 10 <= b.Length; i++) Cells[from + i].Shading = DocLook.Shading(b.Slice(i * 10, 10));
                break;
            case 0xD62D when b.Length >= 12:
                foreach (var c in Some(b[0], b[1])) c.Shading = DocLook.Shading(b.Slice(2, 10));
                break;
            case 0xD632 when b.Length >= 6:
                foreach (var c in Some(b[0], b[1])) SetPadding(b, (side, value) => c.Padding[side] = value);
                break;
            case 0xD634 when b.Length >= 6: SetPadding(b, (side, value) => _padding[side] = value); break;
            case 0xD633 when b.Length >= 6: _spacing = DocFile.I16(b, 4); break;
            case 0xD62B when b.Length >= 2:
                foreach (var c in Some(b[0], b[0] + 1)) c.Vertical = b[1];
                break;
            case 0xD62C when b.Length >= 3:
                foreach (var c in Some(b[0], b[1])) c.Align = b[2];
                break;
            case 0xD639 when b.Length >= 3:
                foreach (var c in Some(b[0], b[1])) c.NoWrap = b[2] != 0;
                break;
            case 0xF636 when b.Length >= 3:
                foreach (var c in Some(b[0], b[1])) c.Fit = b[2] != 0;
                break;
            case 0x7629 when b.Length >= 4:
                foreach (var c in Some(b[0], b[1])) c.Flow = DocFile.U16(b, 2);
                break;
            case 0x7623 when b.Length >= 4:
                for (int i = b[0]; i < b[1] && i + 1 < Edges.Count; i++)
                {
                    var change = DocFile.I16(b, 2) - (Edges[i + 1] - Edges[i]);
                    for (var n = i + 1; n < Edges.Count; n++) Edges[n] += change;
                }
                break;
            case 0x5624 when b.Length >= 2:
                foreach (var c in Some(b[0], b[1])) c.Merge = 1;
                foreach (var c in Some(b[0], b[0] + 1)) c.Merge = 3;
                break;
            case 0x5625 when b.Length >= 2:
                foreach (var c in Some(b[0], b[1])) c.Merge = 0;
                break;
            case 0x5622 when b.Length >= 2 && b[1] > b[0] && b[1] <= Cells.Count:
                Cells.RemoveRange(b[0], b[1] - b[0]);
                Edges.RemoveRange(b[0], Math.Min(b[1] - b[0], Edges.Count - b[0]));
                break;
            case 0x7621 when b.Length >= 4 && b[0] <= Cells.Count && Cells.Count + b[1] <= 64 && Edges.Count > b[0]:
                for (var i = 0; i < b[1]; i++)
                {
                    for (var n = b[0] + i + 1; n < Edges.Count; n++) Edges[n] += DocFile.I16(b, 2);
                    Edges.Insert(b[0] + i + 1, Edges[b[0] + i] + DocFile.I16(b, 2));
                    Cells.Insert(b[0] + i, new Cell());
                }
                break;
            case 0x360D:
                _place.Attr("tblpPr", "vertAnchor", (s.Byte >> 4 & 3) switch { 0 => "margin", 1 => "page", _ => "text" });
                _place.Attr("tblpPr", "horzAnchor", (s.Byte >> 6 & 3) switch { 1 => "margin", 2 => "page", _ => "text" });
                break;
            case 0x940E: Place("tblpX", s.I16, [(0, "left"), (-4, "center"), (-8, "right"), (-12, "inside"), (-16, "outside")]); break;
            case 0x940F: Place("tblpY", s.I16, [(-4, "top"), (-8, "center"), (-12, "bottom"), (-16, "inside"), (-20, "outside")]); break;
            case 0x9410: _place.Attr("tblpPr", "leftFromText", s.U16); break;
            case 0x941E: _place.Attr("tblpPr", "rightFromText", s.U16); break;
            case 0x9411: _place.Attr("tblpPr", "topFromText", s.U16); break;
            case 0x941F: _place.Attr("tblpPr", "bottomFromText", s.U16); break;
            case 0x3465 when s.Byte != 0: _place.Val("tblOverlap", "never"); break;
        }
    }

    private void Place(string name, int value, (int Code, string Name)[] names)
    {
        foreach (var (code, text) in names)
        {
            if (code != value) continue;
            _place.Attr("tblpPr", name + "Spec", text);
            return;
        }
        _place.Attr("tblpPr", name, value > 0 ? value - 1 : value);
    }

    private void Move(int by)
    {
        for (var i = 0; i < Edges.Count; i++) Edges[i] += by;
    }

    private static void SetPadding(ReadOnlySpan<byte> b, Action<int, int> set)
    {
        if (b[3] is not (0 or 3)) return;
        for (var i = 0; i < 4; i++)
            if ((b[2] & SideBits[i]) != 0) set(i, b[3] == 0 ? 0 : DocFile.U16(b, 4));
    }

    /// <summary>A line of a cell; null leaves it to the table.</summary>
    private static string? CellBorder(int side, ReadOnlySpan<byte> b) => b.Length >= 4 && (b.Length >= 8 ? b[5] : b[1]) != 0 ? DocLook.Border(Sides[side], b) : null;

    private void Define(ReadOnlySpan<byte> b)
    {
        if (b.Length < 1) return;
        int count = b[0];
        if (count > 64 || b.Length < 1 + (count + 1) * 2) return;
        (Edges, Cells) = ([], []);
        for (var i = 0; i <= count; i++) Edges.Add(DocFile.I16(b, 1 + i * 2));
        for (var i = 0; i < count; i++)
        {
            var c = new Cell();
            Cells.Add(c);
            var at = 1 + (count + 1) * 2 + i * 20;
            if (at + 20 > b.Length) continue;
            var flags = DocFile.U16(b, at);
            (c.Merge, c.Flow, c.Vertical, c.Align) = (flags & 3, flags >> 2 & 7, flags >> 5 & 3, flags >> 7 & 3);
            (c.Fit, c.NoWrap) = ((flags & 0x1000) != 0, (flags & 0x2000) != 0);
            for (var n = 0; n < 4; n++) c.Borders[n] = CellBorder(n, b.Slice(at + 4 + n * 4, 4));
        }
    }

    // ───────────── writing ─────────────

    /// <summary>What belongs to the whole table, taken from its first row.</summary>
    public string TableXml(int left)
    {
        var sb = new StringBuilder("<w:tblPr>").Append(_place.Has("tblpPr") ? _place.ToXml() : "");
        if (_bidi) sb.Append("<w:bidiVisual/>");
        sb.Append(_width.Kind switch { 2 => $"<w:tblW w:w=\"{_width.Width}\" w:type=\"pct\"/>", 3 => $"<w:tblW w:w=\"{_width.Width}\" w:type=\"dxa\"/>", _ => "<w:tblW w:w=\"0\" w:type=\"auto\"/>" });
        if (_jc is 1 or 2) sb.Append(_jc == 1 ? "<w:jc w:val=\"center\"/>" : "<w:jc w:val=\"right\"/>");
        if (_spacing > 0) sb.Append($"<w:tblCellSpacing w:w=\"{_spacing}\" w:type=\"dxa\"/>");
        // edges are counted to the line of the table, the indent to its text; newer versions say the indent themselves
        if ((_indent ?? left + _gap) is not 0 and var indent) sb.Append($"<w:tblInd w:w=\"{indent}\" w:type=\"dxa\"/>");
        sb.Append(BordersXml());
        if (!_autofit) sb.Append("<w:tblLayout w:type=\"fixed\"/>");
        sb.Append("<w:tblCellMar>");
        for (var i = 0; i < 4; i++) sb.Append($"<w:{Sides[i]} w:w=\"{_padding[i]}\" w:type=\"dxa\"/>");
        return sb.Append("</w:tblCellMar><w:tblLook w:val=\"0000\"/></w:tblPr>").ToString();
    }

    private string BordersXml() => _borders.Any(x => x is not null) ? "<w:tblBorders>" + string.Concat(_borders) + "</w:tblBorders>" : "";

    /// <param name="grid">All vertical edges of the table.</param>
    /// <param name="content">Writes the paragraphs of a cell.</param>
    public void Write(StringBuilder sb, List<int> grid, DocRow first, Action<Cell> content)
    {
        sb.Append("<w:tr>");
        if (this != first && BordersXml() is var own && own != first.BordersXml() && own.Length > 0) sb.Append($"<w:tblPrEx>{own}</w:tblPrEx>");
        int before = grid.IndexOf(Edges[0]), after = grid.Count - 1 - grid.IndexOf(Edges[^1]);
        var row = new StringBuilder();
        if (before > 0) row.Append($"<w:gridBefore w:val=\"{before}\"/>");
        if (after > 0) row.Append($"<w:gridAfter w:val=\"{after}\"/>");
        if (before > 0) row.Append($"<w:wBefore w:w=\"{Edges[0] - grid[0]}\" w:type=\"dxa\"/>");
        if (after > 0) row.Append($"<w:wAfter w:w=\"{grid[^1] - Edges[^1]}\" w:type=\"dxa\"/>");
        if (_keep) row.Append("<w:cantSplit/>");
        if (_height != 0) row.Append($"<w:trHeight w:val=\"{Math.Abs(_height)}\"{(_height < 0 ? " w:hRule=\"exact\"" : "")}/>");
        if (_header) row.Append("<w:tblHeader/>");
        if (_jc is 1 or 2) row.Append(_jc == 1 ? "<w:jc w:val=\"center\"/>" : "<w:jc w:val=\"right\"/>");
        if (row.Length > 0) sb.Append("<w:trPr>").Append(row).Append("</w:trPr>");
        for (var i = 0; i < Cells.Count; i++)
        {
            var c = Cells[i];
            var last = i;
            while (c.Merge != 1 && c.Merge != 0 && last + 1 < Cells.Count && Cells[last + 1].Merge == 1) last++;
            int left = Edges[i], right = Edges[last + 1];
            var span = Math.Max(1, grid.IndexOf(right) - grid.IndexOf(left));
            sb.Append($"<w:tc><w:tcPr><w:tcW w:w=\"{Math.Max(0, right - left)}\" w:type=\"dxa\"/>");
            if (span > 1) sb.Append($"<w:gridSpan w:val=\"{span}\"/>");
            if (c.Vertical != 0) sb.Append(c.Vertical == 1 ? "<w:vMerge/>" : "<w:vMerge w:val=\"restart\"/>");
            // a merged cell ends with the line of the last of its parts
            string?[] borders = [c.Borders[0], c.Borders[1], c.Borders[2], Cells[last].Borders[3]];
            if (borders.Any(b => b is not null)) sb.Append("<w:tcBorders>").Append(string.Concat(borders)).Append("</w:tcBorders>");
            if (c.Shading is { } shading) sb.Append(DocLook.ShadingXml(shading));
            if (c.NoWrap) sb.Append("<w:noWrap/>");
            if (c.Padding.Any(p => p is not null))
            {
                sb.Append("<w:tcMar>");
                for (var n = 0; n < 4; n++)
                    if (c.Padding[n] is { } p) sb.Append($"<w:{Sides[n]} w:w=\"{p}\" w:type=\"dxa\"/>");
                sb.Append("</w:tcMar>");
            }
            if (c.Flow is 1 or 3 or 4 or 5) sb.Append($"<w:textDirection w:val=\"{c.Flow switch { 1 => "tbRl", 3 => "btLr", 4 => "lrTbV", _ => "tbRlV" }}\"/>");
            if (c.Fit) sb.Append("<w:tcFitText/>");
            if (c.Align is 1 or 2) sb.Append(c.Align == 1 ? "<w:vAlign w:val=\"center\"/>" : "<w:vAlign w:val=\"bottom\"/>");
            sb.Append("</w:tcPr>");
            content(c);
            sb.Append("</w:tc>");
            i = last;
        }
        sb.Append("</w:tr>");
    }
}
