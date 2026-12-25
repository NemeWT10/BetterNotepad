using System.Globalization;
using System.Text;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.OpenDocument.Slides;

/// <summary>A table on a slide: table:table → a:tbl. What the template of the table and its cells say is written at every cell, unless the template is one of PowerPoint.</summary>
/// <param name="whole">All a style says about letters and paragraphs.</param>
internal sealed class DeckTable(OdfStyles styles, OdfPaint paint, OdfShapeText text, OdfLevels plain, Func<OdfStyle?, (List<XElem> Letters, List<XElem> Paragraphs)> whole, string part)
{
    private const int MaxCells = 250_000;

    private sealed record Cell(XElem? Element, int Across, int Down, bool IsCovered, string? Default);

    public string? Write(OdfShape shape)
    {
        var table = shape.Table!;
        var columns = new List<(double Width, string? Style)>();
        Columns(table);
        var rows = new List<(double Height, List<Cell> Cells)>();
        Rows(table);
        var count = Math.Max(columns.Count, rows.Select(static r => r.Cells.Count).DefaultIfEmpty(0).Max());
        if (count == 0 || rows.Count == 0) return null;
        while (columns.Count < count) columns.Add((0, null));
        // widths nobody gives share what is left
        var free = columns.Count(static c => c.Width <= 0);
        var rest = Math.Max(shape.Box.WidthPt - columns.Sum(static c => c.Width), free * 20.0) / Math.Max(1, free);
        var usual = Math.Max(shape.Box.HeightPt / rows.Count, 1);

        bool Uses(string name) => table.Bool($"table:use-{name}-styles") == true;
        var options = (Uses("first-row") ? " firstRow=\"1\"" : "") + (Uses("last-row") ? " lastRow=\"1\"" : "") + (Uses("first-column") ? " firstCol=\"1\"" : "") + (Uses("last-column") ? " lastCol=\"1\"" : "") + (Uses("banding-rows") ? " bandRow=\"1\"" : "") + (Uses("banding-columns") ? " bandCol=\"1\"" : "");
        // PowerPoint names its own styles, which are at hand here too
        var builtIn = TableStyles.All.FirstOrDefault(s => s.Id == table["table:template-name"])?.Id;
        var template = builtIn is not null ? null : styles.Document.StylesRoot.Child("office:styles")?.ChildrenNamed("table:table-template").FirstOrDefault(t => (t["table:name"] ?? t["text:style-name"]) == table["table:template-name"] && table["table:template-name"] is not null);
        var sb = new StringBuilder($"<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/table\"><a:tbl><a:tblPr{options}><a:tableStyleId>{builtIn ?? TableStyles.NoStyleNoGrid}</a:tableStyleId></a:tblPr><a:tblGrid>");
        foreach (var (width, _) in columns) sb.Append(CultureInfo.InvariantCulture, $"<a:gridCol w=\"{Units.PtToEmu(width > 0 ? width : rest)}\"/>");
        sb.Append("</a:tblGrid>");
        // cells covered from above, column by column
        var below = new (int Rows, int Columns)[count];
        for (var r = 0; r < rows.Count; r++)
        {
            sb.Append(CultureInfo.InvariantCulture, $"<a:tr h=\"{Units.PtToEmu(rows[r].Height > 0 ? rows[r].Height : usual)}\">");
            var across = 0;
            for (var c = 0; c < count; c++)
            {
                var cell = c < rows[r].Cells.Count ? rows[r].Cells[c] : new Cell(null, 1, 1, false, null);
                if (across > 0)
                {
                    across--;
                    sb.Append("<a:tc hMerge=\"1\"" + (below[c].Rows > 0 ? " vMerge=\"1\"" : "") + ">" + Empty);
                    if (below[c].Rows > 0) below[c].Rows--;
                    continue;
                }
                if (below[c].Rows > 0)
                {
                    below[c].Rows--;
                    across = below[c].Columns - 1;
                    sb.Append($"<a:tc{(across > 0 ? $" gridSpan=\"{across + 1}\"" : "")} vMerge=\"1\">" + Empty);
                    continue;
                }
                int wide = Math.Clamp(cell.Across, 1, count - c), tall = Math.Clamp(cell.Down, 1, rows.Count - r);
                across = wide - 1;
                if (tall > 1)
                    for (var k = c; k < c + wide; k++) below[k] = (tall - 1, k == c ? wide : 1);
                sb.Append($"<a:tc{(tall > 1 ? $" rowSpan=\"{tall}\"" : "")}{(wide > 1 ? $" gridSpan=\"{wide}\"" : "")}>").Append(Inside(cell, columns[c].Style, template, r, c, rows.Count, count, Uses, shape.Scope, builtIn is not null));
            }
            sb.Append("</a:tr>");
        }
        return sb.Append("</a:tbl></a:graphicData></a:graphic>").ToString();

        void Columns(XElem holder)
        {
            foreach (var e in holder.Children)
                if (e.Name is "table:table-columns" or "table:table-header-columns" or "table:table-column-group") Columns(e);
                else if (e.Name == "table:table-column")
                {
                    var width = OdfUnits.Points(styles.Get(styles.Find("table-column", e["table:style-name"], shape.Scope), "style:table-column-properties", "style:column-width")) ?? 0;
                    for (var n = Math.Clamp(e.Int("table:number-columns-repeated") ?? 1, 1, 1000); n > 0 && columns.Count < 1000; n--) columns.Add((width, e["table:default-cell-style-name"]));
                }
        }

        void Rows(XElem holder)
        {
            foreach (var e in holder.Children)
                if (e.Name is "table:table-rows" or "table:table-header-rows" or "table:table-row-group") Rows(e);
                else if (e.Name == "table:table-row")
                {
                    var style = styles.Find("table-row", e["table:style-name"], shape.Scope);
                    var height = OdfUnits.Points(styles.Get(style, "style:table-row-properties", "style:row-height")) ?? OdfUnits.Points(styles.Get(style, "style:table-row-properties", "style:min-row-height")) ?? 0;
                    var cells = new List<Cell>();
                    foreach (var c in e.Children)
                        if (c.Name is "table:table-cell" or "table:covered-table-cell")
                            for (var n = Math.Clamp(c.Int("table:number-columns-repeated") ?? 1, 1, 1000); n > 0 && cells.Count < 1000; n--)
                                cells.Add(new Cell(c, c.Int("table:number-columns-spanned") ?? 1, c.Int("table:number-rows-spanned") ?? 1, c.Name == "table:covered-table-cell", e["table:default-cell-style-name"]));
                    for (var n = Math.Clamp(e.Int("table:number-rows-repeated") ?? 1, 1, 1000); n > 0 && (rows.Count + 1) * Math.Max(1, cells.Count) < MaxCells; n--) rows.Add((height, cells));
                }
        }
    }

    private const string Empty = "<a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc>";

    private OdfStyle? Find(string? name, OdfScope scope) => string.IsNullOrEmpty(name) ? null : styles.Find("table-cell", name, scope) ?? styles.Find("table-cell", name, OdfScope.Styles);

    private string Inside(Cell cell, string? columnStyle, XElem? template, int row, int column, int rows, int columns, Func<string, bool> uses, OdfScope scope, bool styled)
    {
        // the nearest that says something counts: the cell, its row, its column, then the parts of the template
        var chain = new List<OdfStyle>();
        void Add(OdfStyle? s)
        {
            if (s is not null) chain.AddRange(styles.Chain(s, false).Where(x => !chain.Contains(x)));
        }
        Add(Find(cell.Element?["table:style-name"], scope));
        if (cell.Element?["table:style-name"] is not { Length: > 0 }) Add(Find(cell.Default, scope) ?? Find(columnStyle, scope));
        void Part(string name) => Add(Find(template?.Child("table:" + name)?["table:style-name"] ?? template?.Child("table:" + name)?["text:style-name"], OdfScope.Styles));
        if (template is not null)
        {
            var first = uses("first-row") ? 1 : 0;
            if (row == 0 && first == 1) Part("first-row");
            else if (row == rows - 1 && uses("last-row")) Part("last-row");
            else if (column == 0 && uses("first-column")) Part("first-column");
            else if (column == columns - 1 && uses("last-column")) Part("last-column");
            else if (uses("banding-rows")) Part((row - first) % 2 == 0 ? "odd-rows" : "even-rows");
            else if (uses("banding-columns")) Part(column % 2 == 0 ? "odd-columns" : "even-columns");
            Part("body");
        }
        string[] groups = ["style:table-cell-properties", "style:graphic-properties", "loext:graphic-properties", "style:paragraph-properties"];
        string? Get(string attribute)
        {
            foreach (var s in chain)
                foreach (var g in groups)
                    if (s.Element.Child(g)?[attribute] is { } v) return v;
            return null;
        }
        string? Side(string what, string side)
        {
            foreach (var s in chain)
                foreach (var g in groups)
                    if (s.Element.Child(g) is { } e && (e[$"{what}-{side}"] ?? e[what]) is { } v) return v;
            return null;
        }

        var sb = new StringBuilder("<a:tcPr");
        foreach (var (name, side, usual) in new[] { ("marL", "left", 7.2), ("marR", "right", 7.2), ("marT", "top", 3.6), ("marB", "bottom", 3.6) })
            sb.Append(CultureInfo.InvariantCulture, $" {name}=\"{Units.PtToEmu(OdfUnits.Points(Side("fo:padding", side)) ?? usual)}\"");
        if (Get("style:writing-mode") is "tb-rl" or "tb-rl90" or "sideways-rl") sb.Append(" vert=\"vert\"");
        else if (Get("style:writing-mode") is "bt-lr" or "sideways-lr") sb.Append(" vert=\"vert270\"");
        sb.Append((Get("draw:textarea-vertical-align") ?? Get("style:vertical-align")) switch { "middle" => " anchor=\"ctr\"", "bottom" => " anchor=\"b\"", _ => "" }).Append('>');
        foreach (var (element, side) in new[] { ("a:lnL", "left"), ("a:lnR", "right"), ("a:lnT", "top"), ("a:lnB", "bottom") })
            if (Side("fo:border", side) is var border && (border is not null || !styled)) sb.Append(paint.Border(border, element));
        foreach (var (element, attribute) in new[] { ("a:lnTlToBr", "style:diagonal-tl-br"), ("a:lnBlToTr", "style:diagonal-bl-tr") })
            if (Get(attribute) is { } line and not "none") sb.Append(paint.Border(line, element));
        sb.Append(Fill()).Append("</a:tcPr>");

        var letters = new List<XElem>();
        var paragraphs = new List<XElem>();
        foreach (var s in chain)
        {
            if (s.Element.Child("style:text-properties") is { } t) letters.Add(t);
            if (s.Element.Child("style:paragraph-properties") is { } p) paragraphs.Add(p);
        }
        if (!styled)
        {
            var under = whole(null);
            letters.AddRange(under.Letters);
            paragraphs.AddRange(under.Paragraphs);
        }
        var words = cell.Element is null ? "<a:p/>" : text.Write(cell.Element, new OdfShapeText.Setting { Scope = scope, Known = plain, ShapeLetters = _ => letters, ShapeParagraphs = _ => paragraphs });
        return $"<a:txBody><a:bodyPr/><a:lstStyle/>{words}</a:txBody>{sb}</a:tc>";

        string Painted(OdfStyle s, XElem p) =>
            paint.Fill(new OdfGraphics(styles, new OdfStyle { Name = s.Name, Family = "graphic", Element = XElem.Around("style:style", new XElem { Name = "style:graphic-properties", Attrs = p.Attrs, ChildList = p.ChildList }), Automatic = true, Scope = s.Scope }), part, 100, 30);

        string Fill()
        {
            // the first style that speaks of a fill
            foreach (var s in chain)
            {
                // graphic properties as the standard has them, as LibreOffice names them, and among those of the cell
                foreach (var name in new[] { "style:graphic-properties", "loext:graphic-properties", "style:table-cell-properties" })
                    if (s.Element.Child(name) is { } p && (p["draw:fill"] ?? p["draw:fill-color"]) is not null) return Painted(s, p);
                if (s.Element.Child("style:table-cell-properties") is not { } c) continue;
                if (c["fo:background-color"] is { } back) return OdfUnits.Color(back) is { } color ? paint.Solid(color, OdfUnits.Percent(c["draw:opacity"]) ?? 1) : "<a:noFill/>";
            }
            return styled ? "" : "<a:noFill/>";
        }
    }
}
