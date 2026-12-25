using System.Globalization;
using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;

namespace BetterNotepad.Office.Legacy.Rtf;

/// <summary>Tables: RTF knows only rows, each with everything about itself and its cells, and nothing of table styles.</summary>
internal sealed partial class RtfWriter
{
    private void WriteTable(Flow f, XElem e)
    {
        var direct = f.Props.Table(e.Child("w:tblPr"));
        var table = _doc.Styles.ResolveTable(direct);
        var look = table.Look ?? TableLook.None;
        var rows = StoryReader.Unwrapped(e, "w:tr").ToList();
        var cells = rows.Select(static r => StoryReader.Unwrapped(r, "w:tc").ToList()).ToList();
        var props = rows.Select(r => f.Props.Row(r.Child("w:trPr"), r.Child("w:tblPrEx"))).ToList();
        var looks = cells.Select(r => r.Select(c => f.Props.Cell(c.Child("w:tcPr"))).ToList()).ToList();
        var grid = GridOf(e, props, looks);
        var columns = grid.Length - 1;
        var heads = look.HasFlag(TableLook.FirstRow) ? 1 : 0;
        while (heads < rows.Count && props[heads].Header == true) heads++;
        var (outer, above) = (f.Table, f.OuterFields);
        f.Depth++;
        for (var i = 0; i < rows.Count; i++)
        {
            if (cells[i].Count == 0) continue;
            var row = props[i].TableOverride is { } own ? table.With(own) : table;
            var contexts = new List<TableContext>();
            var at = props[i].GridBefore;
            foreach (var c in looks[i])
            {
                contexts.Add(_doc.Styles.CellContext(direct.Style, StyleSheet.PartsOf(look, heads, i, rows.Count, at, columns, table.RowBandSize ?? 1, table.ColumnBandSize ?? 1)));
                at += c.Span;
            }
            var before = _sb;
            _sb = new StringBuilder();
            Row(row, props[i], looks[i], contexts, grid, columns, i, rows.Count);
            var definition = _sb.ToString();
            _sb = before;
            if (f.Depth == 1) _sb.Append(definition).Append("\r\n");
            for (var n = 0; n < cells[i].Count; n++)
            {
                (f.Table, f.OuterFields) = (contexts[n], f.Fields.Count);
                Text(f, [.. Blocks(cells[i][n])], f.Depth == 1 ? "\\cell" : "\\nestcell");
            }
            f.OuterFields = above;
            // said again behind the cells: readers take the one that comes last, and tables inside had theirs in between
            if (f.Depth == 1) _sb.Append("\\pard\\intbl{").Append(definition).Append("\\row}\r\n");
            else W("pard\\intbl\\itap", f.Depth).Append("{{\\*\\nesttableprops").Append(definition).Append("\\nestrow}{\\nonesttables\\par}}\r\n");
        }
        f.Depth--;
        (f.Table, f.OuterFields) = (outer, above);
    }

    /// <summary>The vertical edges of the table in twips, from 0.</summary>
    private static int[] GridOf(XElem e, List<RowProps> rows, List<List<CellProps>> cells)
    {
        var widths = e.Child("w:tblGrid")?.ChildrenNamed("w:gridCol").Select(static c => Math.Max(0, c.Int("w:w") ?? 0)).ToList() ?? [];
        // columns the grid does not know, and grids without widths: what the cells say
        for (var i = 0; i < rows.Count; i++)
        {
            var at = rows[i].GridBefore;
            foreach (var c in cells[i])
            {
                while (widths.Count < at + c.Span) widths.Add(0);
                if (c is { Span: 1, Width: { Type: "dxa", Value: > 0 } w } && widths[at] == 0) widths[at] = w.Value;
                at += c.Span;
            }
        }
        var edges = new int[widths.Count + 1];
        for (var i = 0; i < widths.Count; i++) edges[i + 1] = edges[i] + (widths[i] > 0 ? widths[i] : 1000);
        return edges;
    }

    private void Row(TableProps t, RowProps r, List<CellProps> cells, List<TableContext> contexts, int[] grid, int columns, int index, int count)
    {
        int paddingLeft = t.CellMargins?.Left ?? 108, paddingRight = t.CellMargins?.Right ?? 108;
        // up to Word 2010 the indent is where the text begins, later where the line at the edge does; here it is said where the middle of that line is
        var edge = (cells[0].Borders?.Left ?? contexts[0].Cell.Borders?.Left ?? t.Borders?.Left) is { Visible: true } line ? line.Size * 20 / 8 / 2 : 0;
        var left = (t.Indent ?? 0) + (_doc.Settings.Compatibility < 15 ? -paddingLeft : edge);
        W("trowd").Append("\\irow").Append(index).Append("\\irowband").Append(index);
        if (index == count - 1) W("lastrow");
        W(t.RightToLeft == true ? "rtlrow" : "ltrrow");
        if (t.Style is { } style && _styleNumbers.TryGetValue(style, out var number)) W("ts", number);
        W("trgaph", (paddingLeft + paddingRight) / 2);
        W("trleft", left);
        if (r.Header == true) W("trhdr");
        if (r.CantSplit == true) W("trkeep");
        if (r.Height is > 0) W("trrh", r.HeightRule == LineRule.Exact ? -r.Height.Value : r.Height.Value);
        if ((r.Align ?? t.Align) is ParaAlign.Center or ParaAlign.Right) W((r.Align ?? t.Align) == ParaAlign.Center ? "trqc" : "trqr");
        if (t.Position is { } p) Place(p, t.NoOverlap == true);
        Border("trbrdrt", t.Borders?.Top);
        Border("trbrdrl", t.Borders?.Left);
        Border("trbrdrb", t.Borders?.Bottom);
        Border("trbrdrr", t.Borders?.Right);
        Border("trbrdrh", t.Borders?.InsideH);
        Border("trbrdrv", t.Borders?.InsideV);
        if (t.Width is { Type: "dxa" or "pct", Value: > 0 } w) W("trftsWidth", w.Type == "pct" ? 2 : 3).Append("\\trwWidth").Append(w.Value.ToString(CultureInfo.InvariantCulture));
        else W("trftsWidth1");
        if (t.FixedLayout != true) W("trautofit1");
        W("trpaddl", paddingLeft).Append("\\trpaddr").Append(paddingRight).Append("\\trpaddfl3\\trpaddfr3");
        if (t.CellMargins?.Top is > 0 and var top) W("trpaddt", top).Append("\\trpaddft3");
        if (t.CellMargins?.Bottom is > 0 and var bottom) W("trpaddb", bottom).Append("\\trpaddfb3");
        if ((r.CellSpacing ?? t.CellSpacing) is > 0 and var spacing)
            foreach (var side in "ltbr") W("trspd" + side, spacing).Append("\\trspdf").Append(side).Append('3');
        W("tblind", t.Indent ?? 0).Append("\\tblindtype3");
        if (t.Look is { } look)
        {
            if (look.HasFlag(TableLook.FirstRow)) W("tbllkhdrrows");
            if (look.HasFlag(TableLook.LastRow)) W("tbllklastrow");
            if (look.HasFlag(TableLook.FirstColumn)) W("tbllkhdrcols");
            if (look.HasFlag(TableLook.LastColumn)) W("tbllklastcol");
            if (look.HasFlag(TableLook.NoRowBands)) W("tbllknorowband");
            if (look.HasFlag(TableLook.NoColumnBands)) W("tbllknocolband");
        }
        var at = r.GridBefore;
        if (at > 0 && at < grid.Length) W("trftsWidthB3\\trwWidthB", grid[at]);
        for (var i = 0; i < cells.Count; i++)
        {
            var c = cells[i];
            var end = Math.Min(at + c.Span, grid.Length - 1);
            Cell(c, contexts[i].Cell, t, firstRow: index == 0, lastRow: index == count - 1, firstColumn: at == 0, lastColumn: at + c.Span >= columns);
            if (c.Width is { Type: "pct" } percent) W("clftsWidth2\\clwWidth", percent.Value);
            else W("clftsWidth3\\clwWidth", c.Width is { Type: "dxa", Value: > 0 } own ? own.Value : grid[end] - grid[Math.Min(at, end)]);
            W("cellx", left + grid[end]);
            at += c.Span;
        }
    }

    private void Place(TablePosition p, bool alone)
    {
        W(p.HAnchor switch { "page" => "tphpg", "margin" => "tphmrg", _ => "tphcol" });
        W(p.VAnchor switch { "page" => "tpvpg", "margin" => "tpvmrg", _ => "tpvpara" });
        if (p.XAlign is { } x) W(x switch { "center" => "tposxc", "right" => "tposxr", "inside" => "tposxi", "outside" => "tposxo", _ => "tposxl" });
        else W(p.X < 0 ? "tposnegx" : "tposx", p.X);
        if (p.YAlign is { } y) W(y switch { "center" => "tposyc", "bottom" => "tposyb", "inside" => "tposyin", "outside" => "tposyout", _ => "tposyt" });
        else W(p.Y < 0 ? "tposnegy" : "tposy", p.Y);
        if (p.LeftFromText > 0) W("tdfrmtxtLeft", p.LeftFromText);
        if (p.RightFromText > 0) W("tdfrmtxtRight", p.RightFromText);
        if (p.TopFromText > 0) W("tdfrmtxtTop", p.TopFromText);
        if (p.BottomFromText > 0) W("tdfrmtxtBottom", p.BottomFromText);
        if (alone) W("tabsnoovrlp1");
    }

    private void Cell(CellProps c, CellProps style, TableProps table, bool firstRow, bool lastRow, bool firstColumn, bool lastColumn)
    {
        if (c.Merge != VerticalMerge.None) W(c.Merge == VerticalMerge.Restart ? "clvmgf" : "clvmrg");
        W((c.VAlign ?? style.VAlign) switch { CellAlign.Center => "clvertalc", CellAlign.Bottom => "clvertalb", _ => "clvertalt" });
        // the lines a style draws between the cells of a part of the table belong to these cells, and so do those of the table:
        // Word makes room for a line above and below the text only when the cell itself has it
        var s = style.Borders;
        var b = c.Borders;
        var t = table.Borders;
        Border("clbrdrt", b?.Top ?? s?.Top ?? (firstRow ? t?.Top : t?.InsideH), none: true);
        Border("clbrdrl", b?.Left ?? (firstColumn ? s?.Left ?? t?.Left : s?.InsideV ?? s?.Left ?? t?.InsideV), none: true);
        Border("clbrdrb", b?.Bottom ?? s?.Bottom ?? (lastRow ? t?.Bottom : t?.InsideH), none: true);
        Border("clbrdrr", b?.Right ?? (lastColumn ? s?.Right ?? t?.Right : s?.InsideV ?? s?.Right ?? t?.InsideV), none: true);
        Border("cldglu", b?.DiagonalDown);
        Border("cldgll", b?.DiagonalUp);
        if ((c.Shading ?? style.Shading ?? table.Shading) is { } shading) Shading(shading, "clcbpat", "clcfpat", "clshdng", "clbg");
        W(c.TextDirection switch { "tbRl" => "cltxtbrl", "btLr" => "cltxbtlr", "lrTbV" => "cltxlrtbv", "tbRlV" => "cltxtbrlv", _ => "cltxlrtb" });
        if (c.NoWrap == true) W("clNoWrap");
        if (c.FitText == true) W("clFitText");
        if (c.HideMark == true) W("clhidemark");
        if ((c.Margins ?? style.Margins) is { } m)
        {
            // (Word has "top" and "left" the wrong way round, and everybody follows it)
            if (m.Left is { } l) W("clpadt", l).Append("\\clpadft3");
            if (m.Top is { } top) W("clpadl", top).Append("\\clpadfl3");
            if (m.Bottom is { } bottom) W("clpadb", bottom).Append("\\clpadfb3");
            if (m.Right is { } right) W("clpadr", right).Append("\\clpadfr3");
        }
    }
}
