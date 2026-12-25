using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;

namespace BetterNotepad.OpenDocument.Sheets;

/// <content>What floats above the cells: pictures, shapes, charts; and comments.</content>
internal sealed partial class OdsSheetReader
{
    private const string DrawingType = "application/vnd.openxmlformats-officedocument.drawing+xml", ChartType = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml", ChartUri = "http://schemas.openxmlformats.org/drawingml/2006/chart";

    private string Drawing(string sheet)
    {
        var inCells = _table.Child(OdsRows.Shapes);
        var free = _table.Child("table:shapes");
        if (inCells is null && free is null) return "";
        var part = _book.Package.FreePartName("xl/drawings/drawing", ".xml");
        var shapes = new List<(OdfShape Shape, bool Stretches, bool IsFree)>();
        for (var i = 0; i < (inCells?.Children.Count ?? 0); i++)
        {
            if (_book.Shapes.Read(inCells!.Children[i], OdfScope.Content, part) is not { } s) continue;
            var (row, column) = _shapes.GetValueOrDefault(i);
            // places are counted from the cell
            Move(s, Grid.Start(false, column), Grid.Start(true, row));
            shapes.Add((s, s.Element["table:end-cell-address"] is not null, false));
        }
        foreach (var e in free?.Children ?? [])
            if (_book.Shapes.Read(e, OdfScope.Content, part) is { } s) shapes.Add((s, false, true));
        if (shapes.Count == 0) return "";
        var writer = new OdfShapeXml(OdfDialect.Sheet, part, _book.Pictures) { Graphic = s => Graphic(s, part), Text = Words, Click = s => Click(s, part) };
        var text = new StringBuilder();
        writer.Number(shapes.Select(static s => s.Shape), 2);
        // a higher number lies further up
        foreach (var (s, stretches, isFree) in shapes.OrderBy(static s => s.Shape.Element.Int("draw:z-index") ?? 0))
        {
            var xml = writer.Write([s]);
            if (xml.Length == 0) continue;
            text.Append($"<xdr:twoCellAnchor editAs=\"{(isFree ? "absolute" : stretches ? "twoCell" : "oneCell")}\">{Anchor(s.Box)}{xml}<xdr:clientData/></xdr:twoCellAnchor>");
        }
        if (text.Length == 0) return "";
        _book.Package.SetText(part, $"{Utf8Xml.Head}<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"{Namespaces.A}\" xmlns:r=\"{Namespaces.R}\">{text}</xdr:wsDr>", DrawingType);
        return $"<drawing r:id=\"{_book.Package.AddRel(sheet, "drawing", part)}\"/>";
    }

    private static void Move(OdfShape s, long x, long y)
    {
        s.Box = s.Box.Moved(x, y);
        foreach (var c in s.Children) Move(c, x, y);
    }

    private string Anchor(OdfBox b)
    {
        long left = b.X, top = b.Y, width = b.Width, height = b.Height;
        // a shape lying on its side is anchored by the box it would have standing: width and height change places around the middle
        if ((b.Rotation % 180 + 180) % 180 is >= 45 and < 135) (left, top, width, height) = (left + (width - height) / 2, top + (height - width) / 2, height, width);
        string Corner(string element, long x, long y)
        {
            var (column, across) = Grid.Find(false, x);
            var (row, down) = Grid.Find(true, y);
            return $"<xdr:{element}><xdr:col>{column}</xdr:col><xdr:colOff>{across}</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>{down}</xdr:rowOff></xdr:{element}>";
        }
        return Corner("from", left, top) + Corner("to", left + width, top + height);
    }

    private OdfShapeText? _words;

    private string? Words(OdfShape s)
    {
        if (s.Text is null) return null;
        _words ??= new OdfShapeText(_book.Document, _odf, _book.Shapes.Paint);
        var style = _odf.Find("graphic", s.Element["draw:style-name"], s.Scope);
        var size = _odf.FontSize(style) ?? 18;
        return "<a:lstStyle/>" + _words.Write(s.Text, new OdfShapeText.Setting { Scope = s.Scope, Paragraph = _odf.Find("paragraph", s.Element["draw:text-style-name"], s.Scope), Size = _ => size, LetterLook = s.LetterLook });
    }

    private string Click(OdfShape s, string part)
    {
        if (s.Link is not { Length: > 1 } link) return "";
        var id = link[0] == '#' ? _book.Package.AddRel(part, "hyperlink", "#" + Location(link[1..]), external: true) : _book.Package.AddRel(part, "hyperlink", link, external: true);
        return $"<a:hlinkClick r:id=\"{id}\"/>";
    }

    /// <summary>The chart in a frame; null when it is none, or one that can only be shown as a picture.</summary>
    private string? Graphic(OdfShape s, string part)
    {
        if (s.Object is null || s.ObjectKind != "chart")
        {
            _book.Losses.Add(s.ObjectKind == "formula" ? LossKind.Equations : LossKind.EmbeddedObjects);
            return null;
        }
        var chart = OdfChartReader.Read(s.Object, s.Box.WidthPt, s.Box.HeightPt, _book.ValuesOf);
        if (chart is null)
        {
            _book.Losses.Add(LossKind.Charts);
            return null;
        }
        var xml = chart.Workbook is null ? chart.Xml : WithValues(chart.Xml);
        var file = _book.Package.FreePartName("xl/charts/chart", ".xml");
        _book.Package.SetText(file, xml, ChartType);
        return $"<a:graphic><a:graphicData uri=\"{ChartUri}\"><c:chart xmlns:c=\"{ChartUri}\" r:id=\"{_book.Package.AddRel(part, "chart", file)}\"/></a:graphicData></a:graphic>";
    }

    /// <summary>A chart that carries its own table: in a workbook its references would point at some sheet, so the values themselves take their place.</summary>
    private static string WithValues(string xml)
    {
        xml = OwnTitle().Replace(xml, static m => $"<c:tx><c:v>{FirstValue().Match(m.Value).Groups[1].Value}</c:v></c:tx>");
        xml = OwnValues().Replace(xml, static m => $"<c:{m.Groups[1].Value}Lit>{m.Groups[2].Value}</c:{m.Groups[1].Value}Lit>");
        return Outside().Replace(xml, "");
    }

    [GeneratedRegex("<c:tx><c:strRef>.*?</c:strRef></c:tx>", RegexOptions.Singleline)]
    private static partial Regex OwnTitle();

    [GeneratedRegex("<c:v>(.*?)</c:v>", RegexOptions.Singleline)]
    private static partial Regex FirstValue();

    [GeneratedRegex("<c:(num|str)Ref><c:f>[^<]*</c:f><c:(?:num|str)Cache>(.*?)</c:(?:num|str)Cache></c:(?:num|str)Ref>", RegexOptions.Singleline)]
    private static partial Regex OwnValues();

    [GeneratedRegex("<c:externalData.*?</c:externalData>|<c:externalData[^>]*/>", RegexOptions.Singleline)]
    private static partial Regex Outside();

    // ───────────── comments ─────────────

    private string Notes(string sheet)
    {
        if (_notes.Count == 0) return "";
        var authors = new List<string>();
        StringBuilder list = new(), boxes = new();
        var taken = new HashSet<(int, int)>();
        var number = 1024 * (Index + 1);
        foreach (var (row, column, note) in _notes)
        {
            if (!taken.Add((row, column)) || note.Root.Children.FirstOrDefault() is not { } e) continue;
            var author = e.Child("dc:creator")?.Text ?? "";
            var at = authors.IndexOf(author);
            if (at < 0)
            {
                at = authors.Count;
                authors.Add(author);
            }
            var runs = new StringBuilder();
            var paragraphs = 0;
            foreach (var p in e.Descendants().Where(static d => d.Name is "text:p" or "text:h"))
            {
                if (paragraphs++ > 0) runs.Append("<r><t xml:space=\"preserve\">\n</t></r>");
                Pieces(note, p, null, runs, 0);
            }
            list.Append($"<comment ref=\"{OdsReference.Area(row, column, row, column)}\" authorId=\"{at}\"><text>{(runs.Length == 0 ? "<t/>" : runs.ToString())}</text></comment>");

            // the box: where the file says, or beside the cell
            long left, top, width = OdfUnits.Emu(e["svg:width"]) ?? 144 * 9525, height = OdfUnits.Emu(e["svg:height"]) ?? 79 * 9525;
            var shown = e["office:display"] == "true";
            if (OdfUnits.Emu(e["svg:x"]) is { } x && OdfUnits.Emu(e["svg:y"]) is { } y) (left, top) = (x, y);
            else (left, top) = (Grid.Start(false, column + 1) + 15 * 9525, Math.Max(0, Grid.Start(true, row) - 10 * 9525));
            var (c1, dx1) = Grid.Find(false, left);
            var (r1, dy1) = Grid.Find(true, top);
            var (c2, dx2) = Grid.Find(false, left + width);
            var (r2, dy2) = Grid.Find(true, top + height);
            boxes.Append($"<v:shape id=\"_x0000_s{++number}\" type=\"#_x0000_t202\" style='position:absolute;margin-left:{OdfUnits.Pt(left / 12700.0)};margin-top:{OdfUnits.Pt(top / 12700.0)};width:{OdfUnits.Pt(width / 12700.0)};height:{OdfUnits.Pt(height / 12700.0)};z-index:{boxes.Length % 1000 + 1};visibility:{(shown ? "visible" : "hidden")}' fillcolor=\"#ffffe1\" o:insetmode=\"auto\">"
                + "<v:fill color2=\"#ffffe1\"/><v:shadow on=\"t\" color=\"black\" obscured=\"t\"/><v:path o:connecttype=\"none\"/><v:textbox style='mso-direction-alt:auto'><div style='text-align:left'></div></v:textbox><x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/>"
                + string.Create(CultureInfo.InvariantCulture, $"<x:Anchor>{c1}, {dx1 / 9525}, {r1}, {dy1 / 9525}, {c2}, {dx2 / 9525}, {r2}, {dy2 / 9525}</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>{row}</x:Row><x:Column>{column}</x:Column>{(shown ? "<x:Visible/>" : "")}</x:ClientData></v:shape>"));
        }
        string comments = _book.Package.FreePartName("xl/comments", ".xml"), vml = _book.Package.FreePartName("xl/drawings/vmlDrawing", ".vml");
        _book.Package.SetText(comments, $"{Utf8Xml.Head}<comments xmlns=\"{Namespaces.X}\"><authors>{string.Concat(authors.Select(static a => $"<author>{XmlText.Content(a)}</author>"))}</authors><commentList>{list}</commentList></comments>", OdsReader.Main + "comments+xml");
        _book.Package.SetText(vml, "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">"
            + $"<o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"{Index + 1}\"/></o:shapelayout><v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\"><v:stroke joinstyle=\"miter\"/><v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>{boxes}</xml>",
            "application/vnd.openxmlformats-officedocument.vmlDrawing");
        _book.Package.AddRel(sheet, "comments", comments);
        return $"<legacyDrawing r:id=\"{_book.Package.AddRel(sheet, "vmlDrawing", vml)}\"/>";
    }

    private void Pieces(OdfXml source, XElem e, string? style, StringBuilder to, int depth)
    {
        if (depth > 60) return;
        foreach (var n in source.Nodes(e))
        {
            var words = n.Text is { } t ? OdfXml.Collapse(t, false) : n.Element!.Name switch { "text:s" => new string(' ', Math.Clamp(n.Element.Int("text:c") ?? 1, 1, 1000)), "text:tab" => "\t", "text:line-break" => "\n", _ => null };
            if (words is null) Pieces(source, n.Element!, n.Element!.Name == "text:span" ? n.Element["text:style-name"] ?? style : style, to, depth + 1);
            else if (words.Length > 0) to.Append(style is null ? "<r>" : $"<r><rPr>{_styles.NoteFont(style)}</rPr>").Append("<t xml:space=\"preserve\">").Append(Utf8Xml.CellText(words)).Append("</t></r>");
        }
    }
}
