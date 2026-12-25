using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using static BetterNotepad.OpenDocument.Common.OdfUnits;

namespace BetterNotepad.OpenDocument.Text;

internal sealed partial class OdtReader
{
    /// <summary>More cells than this in one table of a text are a trick.</summary>
    private const int MaxTableRows = 40_000, MaxTableColumns = 63;

    private sealed partial class Story
    {
        private const string TableGroup = "style:table-properties", CellGroup = "style:table-cell-properties", RowGroup = "style:table-row-properties";

        private int _inTable;

        private void Table(XElem e)
        {
            var columns = new List<int?>();
            var shares = new List<double?>();
            ReadColumns(e, columns, shares);
            var rows = new List<(XElem Row, bool Header)>();
            ReadRows(e, rows, false);
            if (rows.Count == 0) return;
            var style = reader._styles.Find("table", e["table:style-name"], scope);
            if (_columnsEnd) ChangeColumns(_after, null);
            var newPage = StartPage(style, TableGroup, false);
            var asked = reader._styles.Get(style, TableGroup, "fo:break-before");
            var breaks = !newPage && _hasContent && (asked == "page" || _breakBefore == "page");
            _breakBefore = null;

            // Word joins tables that follow one another: something has to stand between them
            if (_lastIsTable) _xml.Append("<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"20\" w:lineRule=\"exact\"/><w:rPr><w:sz w:val=\"2\"/></w:rPr></w:pPr></w:p>");
            // what waits for a paragraph finds one in the first cell only if that has text; a field must not begin there
            string? P(string name) => reader._styles.Get(style, TableGroup, name);
            var count = Math.Clamp(Math.Max(columns.Count, rows.Max(r => CellCount(r.Row))), 1, MaxTableColumns);
            while (columns.Count < count)
            {
                columns.Add(null);
                shares.Add(null);
            }
            var align = P("table:align") ?? "margins";
            int left = Twips(P("fo:margin-left") ?? P("fo:margin")) ?? 0, right = Twips(P("fo:margin-right") ?? P("fo:margin")) ?? 0;
            var room = RoomFor(align == "margins" ? left + right : 0);
            var relative = Percent(P("style:rel-width"));
            var width = align == "margins" && relative is null && columns.Take(count).All(c => c is null) ? room : relative is { } part && part > 0 ? (int)(room * part) : Twips(P("style:width")) ?? 0;
            var grid = Widths(columns, shares, count, width > 0 ? width : columns.Take(count).All(c => c is null) ? room : 0);

            _xml.Append("<w:tbl><w:tblPr>");
            _xml.Append($"<w:tblW w:w=\"{(relative is { } r && r > 0 && r <= 1 ? (int)Math.Round(r * 5000) : grid.Sum())}\" w:type=\"{(relative is > 0 and <= 1 ? "pct" : "dxa")}\"/>");
            if (align is "center" or "right") _xml.Append($"<w:jc w:val=\"{align}\"/>");
            else if (left != 0) _xml.Append($"<w:tblInd w:w=\"{left}\" w:type=\"dxa\"/>");
            if (Hex(P("fo:background-color")) is { } ground) _xml.Append($"<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"{ground}\"/>");
            _xml.Append("<w:tblLayout w:type=\"fixed\"/><w:tblCellMar><w:top w:w=\"0\" w:type=\"dxa\"/><w:left w:w=\"0\" w:type=\"dxa\"/><w:bottom w:w=\"0\" w:type=\"dxa\"/><w:right w:w=\"0\" w:type=\"dxa\"/></w:tblCellMar>");
            _xml.Append("<w:tblLook w:val=\"0000\"/>");
            if (e["table:name"] is { Length: > 0 } name && !IsMadeUp(name)) _xml.Append($"<w:tblCaption w:val=\"{A(name)}\"/>");
            _xml.Append("</w:tblPr><w:tblGrid>");
            foreach (var g in grid) _xml.Append($"<w:gridCol w:w=\"{g}\"/>");
            _xml.Append("</w:tblGrid>");
            if (_xml.Length > 0 && P("style:writing-mode")?.StartsWith("rl", StringComparison.Ordinal) == true) _xml.Replace("<w:tblW ", "<w:bidiVisual/><w:tblW ", _xml.Length - 2000 > 0 ? _xml.Length - 2000 : 0, Math.Min(2000, _xml.Length));

            _inTable++;
            var merges = new Merge[count];
            var defaults = DefaultCells(e, count);
            var firstRow = true;
            foreach (var (row, header) in rows)
            {
                Row(row, header, grid, merges, defaults, breaks && firstRow);
                firstRow = false;
            }
            _inTable--;
            _xml.Append("</w:tbl>");
            (_properties, _end, _lastIsTable, _hasContent) = (-1, -1, true, true);
            _breakBefore = reader._styles.Get(style, TableGroup, "fo:break-after") == "page" ? "page" : null;
        }

        /// <summary>"Table3", "Tabela1": nobody gave the table this name.</summary>
        private static bool IsMadeUp(string name) => name.TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9') is "Table" or "Tabela" or "local-table";

        /// <summary>A cell that goes on below: how many rows are left, how many columns it has, how it looks.</summary>
        private record struct Merge(int Rows, int Span, OdfStyle? Style);

        private void ReadColumns(XElem e, List<int?> widths, List<double?> shares)
        {
            foreach (var c in e.Children)
            {
                if (c.Name is "table:table-columns" or "table:table-header-columns" or "table:table-column-group") ReadColumns(c, widths, shares);
                if (c.Name != "table:table-column") continue;
                var style = reader._styles.Find("table-column", c["table:style-name"], scope);
                var width = Twips(reader._styles.Get(style, "style:table-column-properties", "style:column-width"));
                var share = Number(reader._styles.Get(style, "style:table-column-properties", "style:rel-column-width")?.TrimEnd('*'));
                for (var i = Math.Min(c.Int("table:number-columns-repeated") ?? 1, MaxTableColumns); i > 0 && widths.Count < MaxTableColumns; i--)
                {
                    widths.Add(width);
                    shares.Add(share);
                }
            }
        }

        private OdfStyle?[] DefaultCells(XElem e, int count)
        {
            var all = new OdfStyle?[count];
            var at = 0;
            void Walk(XElem x)
            {
                foreach (var c in x.Children)
                {
                    if (c.Name is "table:table-columns" or "table:table-header-columns" or "table:table-column-group") Walk(c);
                    if (c.Name != "table:table-column") continue;
                    var style = reader._styles.Find("table-cell", c["table:default-cell-style-name"], scope);
                    for (var i = c.Int("table:number-columns-repeated") ?? 1; i > 0 && at < count; i--) all[at++] = style;
                }
            }
            Walk(e);
            return all;
        }

        private static void ReadRows(XElem e, List<(XElem, bool)> rows, bool header)
        {
            foreach (var c in e.Children)
            {
                if (c.Name is "table:table-rows" or "table:table-row-group") ReadRows(c, rows, header);
                else if (c.Name == "table:table-header-rows") ReadRows(c, rows, true);
                else if (c.Name == "table:table-row")
                    for (var i = Math.Clamp(c.Int("table:number-rows-repeated") ?? 1, 1, 1000); i > 0 && rows.Count < MaxTableRows; i--) rows.Add((c, header));
            }
        }

        private static int CellCount(XElem row) => (int)Math.Min(MaxTableColumns, row.Children.Where(c => c.Name is "table:table-cell" or "table:covered-table-cell").Sum(c => (long)Math.Clamp(c.Int("table:number-columns-repeated") ?? 1, 1, 1000)));

        /// <summary>The width of the text here, in twips.</summary>
        public int Room() => RoomFor(0);

        private int RoomFor(int less)
        {
            var props = _page is { Master.LayoutName: { } name } ? reader._styles.FindLayout(name)?.Props : reader._styles.FindLayout(reader.MasterFor(null).Master?.LayoutName)?.Props;
            var width = (Points(props?["fo:page-width"]) ?? 595.3) - OdfPageLayout.Side(props, "fo:margin", "left") - OdfPageLayout.Side(props, "fo:margin", "right");
            var columns = ColumnCount(_page?.Columns);
            return Math.Max(400, (int)(width * 20 / columns) - less);
        }

        private static int[] Widths(List<int?> columns, List<double?> shares, int count, int total)
        {
            var widths = new double[count];
            var known = columns.Take(count).All(c => c is > 0);
            for (var i = 0; i < count; i++) widths[i] = known ? columns[i]!.Value : shares[i] is > 0 and var s && shares.Take(count).All(x => x is > 0) ? s : columns[i] ?? 0;
            var sum = widths.Sum();
            if (sum <= 0)
            {
                Array.Fill(widths, 1);
                sum = count;
            }
            // without widths the shares divide the whole; widths that do not fill it are stretched
            if (total > 0 && (!known || Math.Abs(sum - total) > 40)) for (var i = 0; i < count; i++) widths[i] = widths[i] * total / sum;
            return [.. widths.Select(w => (int)Math.Clamp(Math.Round(w), 10, 31680))];
        }

        private void Row(XElem row, bool header, int[] grid, Merge[] merges, OdfStyle?[] defaults, bool breaks)
        {
            var style = reader._styles.Find("table-row", row["table:style-name"], scope);
            string? P(string name) => reader._styles.Get(style, RowGroup, name);
            _xml.Append("<w:tr>");
            var props = new StringBuilder();
            if (P("fo:keep-together") == "always") props.Append("<w:cantSplit/>");
            var fixedHeight = Twips(P("style:row-height"));
            if (fixedHeight is > 0 && P("style:use-optimal-row-height") != "true") props.Append($"<w:trHeight w:val=\"{fixedHeight}\" w:hRule=\"exact\"/>");
            else if (Twips(P("style:min-row-height")) is > 0 and var least) props.Append($"<w:trHeight w:val=\"{least}\"/>");
            if (header) props.Append("<w:tblHeader/>");
            if (props.Length > 0) _xml.Append("<w:trPr>").Append(props).Append("</w:trPr>");
            var ground = Hex(P("fo:background-color"));
            var rowDefault = reader._styles.Find("table-cell", row["table:default-cell-style-name"], scope);

            var at = 0;
            foreach (var c in row.Children)
            {
                if (c.Name is not ("table:table-cell" or "table:covered-table-cell")) continue;
                for (var again = Math.Clamp(c.Int("table:number-columns-repeated") ?? 1, 1, MaxTableColumns); again > 0 && at < grid.Length; again--)
                {
                    if (merges[at].Rows > 0) at = Continue(at);
                    if (at >= grid.Length || c.Name == "table:covered-table-cell") { if (at < grid.Length && merges[at].Rows == 0 && _skip-- <= 0) { Cell(c, at, 1, 1); at++; } continue; }
                    var span = Math.Clamp(c.Int("table:number-columns-spanned") ?? 1, 1, grid.Length - at);
                    var down = Math.Clamp(c.Int("table:number-rows-spanned") ?? 1, 1, MaxTableRows);
                    Cell(c, at, span, down);
                    if (down > 1) merges[at] = new Merge(down - 1, span, CellStyle(c, at));
                    _skip = span - 1;
                    at += span;
                }
            }
            while (at < grid.Length)
            {
                if (merges[at].Rows > 0) at = Continue(at);
                else
                {
                    Cell(XElem.Around("table:table-cell"), at, 1, 1);
                    at++;
                }
            }
            _skip = 0;
            _xml.Append("</w:tr>");

            OdfStyle? CellStyle(XElem c, int column) => reader._styles.Find("table-cell", c["table:style-name"], scope) ?? rowDefault ?? defaults[column];

            // the part of a cell from above that lies in this row
            int Continue(int column)
            {
                var m = merges[column];
                merges[column] = m with { Rows = m.Rows - 1 };
                CellStart(m.Style, column, m.Span, "<w:vMerge/>", ground);
                _xml.Append("<w:p/></w:tc>");
                _skip = m.Span;
                return column + m.Span;
            }

            void Cell(XElem c, int column, int span, int down)
            {
                CellStart(CellStyle(c, column), column, span, down > 1 ? "<w:vMerge w:val=\"restart\"/>" : "", ground);
                var before = _xml.Length;
                (_properties, _end, _lastIsTable) = (-1, -1, false);
                if (breaks) _breakBefore = "page";
                Blocks(c);
                if (_xml.Length == before || _lastIsTable) _xml.Append("<w:p/>");
                breaks = false;
                _breakBefore = null;
                _xml.Append("</w:tc>");
                _lastIsTable = false;
            }

            void CellStart(OdfStyle? cell, int column, int span, string merge, string? rowGround)
            {
                _xml.Append($"<w:tc><w:tcPr><w:tcW w:w=\"{grid.Skip(column).Take(span).Sum()}\" w:type=\"dxa\"/>");
                if (span > 1) _xml.Append($"<w:gridSpan w:val=\"{span}\"/>");
                _xml.Append(merge);
                var borders = new StringBuilder();
                foreach (var side in new[] { "top", "left", "bottom", "right" })
                    if (OdtProps.Border(side, reader._styles.GetSide(cell, CellGroup, "fo:border", side), reader._styles.GetSide(cell, CellGroup, "style:border-line-width", side), 0) is { } b) borders.Append(b);
                foreach (var (name, element) in new[] { ("style:diagonal-tl-br", "tl2br"), ("style:diagonal-bl-tr", "tr2bl") })
                    if (OdtProps.Border(element, reader._styles.Get(cell, CellGroup, name), null, 0) is { } b) borders.Append(b);
                if (borders.Length > 0) _xml.Append("<w:tcBorders>").Append(borders).Append("</w:tcBorders>");
                if ((Hex(reader._styles.Get(cell, CellGroup, "fo:background-color")) ?? rowGround) is { } fill) _xml.Append($"<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"{fill}\"/>");
                if (reader._styles.Get(cell, CellGroup, "fo:wrap-option") == "no-wrap") _xml.Append("<w:noWrap/>");
                var margins = new StringBuilder();
                foreach (var side in new[] { "top", "left", "bottom", "right" })
                    if (Twips(reader._styles.GetSide(cell, CellGroup, "fo:padding", side)) is > 0 and var room) margins.Append($"<w:{side} w:w=\"{room}\" w:type=\"dxa\"/>");
                if (margins.Length > 0) _xml.Append("<w:tcMar>").Append(margins).Append("</w:tcMar>");
                var mode = reader._styles.Get(cell, CellGroup, "style:writing-mode");
                if (mode?.StartsWith("tb", StringComparison.Ordinal) == true) _xml.Append("<w:textDirection w:val=\"tbRl\"/>");
                else if (mode?.StartsWith("bt", StringComparison.Ordinal) == true || reader._styles.Get(cell, CellGroup, "style:rotation-angle") is "90") _xml.Append("<w:textDirection w:val=\"btLr\"/>");
                if (reader._styles.Get(cell, CellGroup, "style:vertical-align") is ("middle" or "bottom") and var vertical) _xml.Append($"<w:vAlign w:val=\"{(vertical == "middle" ? "center" : "bottom")}\"/>");
                _xml.Append("</w:tcPr>");
            }
        }

        /// <summary>Covered cells still to come that belong to the last cell across.</summary>
        private int _skip;
    }
}
