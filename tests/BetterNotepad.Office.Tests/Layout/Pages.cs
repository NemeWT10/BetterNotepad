using System.Text;
using BetterNotepad.Office.Package;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Writing;

namespace BetterNotepad.Office.Tests.Layout;

/// <summary>Small documents from raw XML, laid out: A4, one inch margins, Calibri 11, no spacing, the rules of Word 2013 unless said otherwise.</summary>
internal static class Pages
{
    public const double Left = 72, Top = 72, TextWidth = (11906 - 2880) / 20.0, TextHeight = (16838 - 2880) / 20.0;

    /// <summary>Height of a line of Calibri 11.</summary>
    public const double LineHeight = 11 * 2500 / 2048.0;

    public static string Font(string name, double size) => $"<w:rFonts w:ascii=\"{name}\" w:hAnsi=\"{name}\" w:eastAsia=\"{name}\" w:cs=\"{name}\"/><w:sz w:val=\"{size * 2}\"/><w:szCs w:val=\"{size * 2}\"/>";

    public static string R(string text, string rpr = "")
    {
        var sb = new StringBuilder();
        foreach (var part in System.Text.RegularExpressions.Regex.Split(text, "([\t\n\f\v])"))
        {
            if (part.Length == 0) continue;
            sb.Append("<w:r>").Append(rpr.Length > 0 ? "<w:rPr>" + rpr + "</w:rPr>" : "").Append(part switch
            {
                "\t" => "<w:tab/>", "\n" => "<w:br/>", "\f" => "<w:br w:type=\"page\"/>", "\v" => "<w:br w:type=\"column\"/>", _ => $"<w:t xml:space=\"preserve\">{System.Security.SecurityElement.Escape(part)}</w:t>",
            }).Append("</w:r>");
        }
        return sb.ToString();
    }

    public static string P(string text = "", string ppr = "", string rpr = "") => $"<w:p><w:pPr>{ppr}{(rpr.Length > 0 ? "<w:rPr>" + rpr + "</w:rPr>" : "")}</w:pPr>{R(text, rpr)}</w:p>";

    /// <summary>A paragraph of ready runs.</summary>
    public static string Raw(string runs, string ppr = "") => $"<w:p><w:pPr>{ppr}</w:pPr>{runs}</w:p>";

    public static string Words(int count) => string.Join(' ', Enumerable.Range(0, count).Select(i => new[] { "alpha", "beta", "gamma", "delta", "epsilon", "zeta", "eta" }[i * 5 % 7]));

    /// <summary>A rectangle placed from its column and paragraph, in points.</summary>
    public static string Anchor(double width, double height, double x, double y, string wrap = "<wp:wrapSquare wrapText=\"bothSides\"/>", double above = 0)
    {
        static long E(double points) => (long)Math.Round(points * 12700);
        return $"<w:r><w:drawing xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
            + "xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">"
            + $"<wp:anchor distT=\"{E(above)}\" distB=\"{E(above)}\" distL=\"114300\" distR=\"114300\" simplePos=\"0\" relativeHeight=\"2\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\"><wp:simplePos x=\"0\" y=\"0\"/>"
            + $"<wp:positionH relativeFrom=\"column\"><wp:posOffset>{E(x)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>{E(y)}</wp:posOffset></wp:positionV>"
            + $"<wp:extent cx=\"{E(width)}\" cy=\"{E(height)}\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>{wrap}<wp:docPr id=\"1\" name=\"s\"/><wp:cNvGraphicFramePr/>"
            + "<a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp><wps:cNvSpPr/><wps:spPr>"
            + $"<a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{E(width)}\" cy=\"{E(height)}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>";
    }

    public static string Lines(int count, string ppr = "") => string.Concat(Enumerable.Range(0, count).Select(i => P("L" + i, ppr)));

    public static string Space(int before, int after, string more = "") => $"<w:spacing w:before=\"{before}\" w:after=\"{after}\"/>{more}";

    public static string Section(string more = "", string start = "") =>
        $"<w:sectPr>{start}<w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"708\" w:footer=\"708\" w:gutter=\"0\"/>{more}</w:sectPr>";

    public static string Table(string[][] rows, int[] grid, string pr = "", Func<int, string>? row = null, Func<int, int, string>? cell = null) =>
        "<w:tbl><w:tblPr>" + pr + "</w:tblPr><w:tblGrid>" + string.Concat(grid.Select(g => $"<w:gridCol w:w=\"{g}\"/>")) + "</w:tblGrid>" + string.Concat(rows.Select((r, i) => $"<w:tr><w:trPr>{row?.Invoke(i)}</w:trPr>"
            + string.Concat(r.Select((c, j) => $"<w:tc><w:tcPr><w:tcW w:w=\"{grid[j]}\" w:type=\"dxa\"/>{cell?.Invoke(i, j)}</w:tcPr>{(c.StartsWith("<w:", StringComparison.Ordinal) ? c : P(c))}</w:tc>")) + "</w:tr>")) + "</w:tbl>";

    public const string Borders = "<w:tblBorders><w:top w:val=\"single\" w:sz=\"4\"/><w:left w:val=\"single\" w:sz=\"4\"/><w:bottom w:val=\"single\" w:sz=\"4\"/><w:right w:val=\"single\" w:sz=\"4\"/><w:insideH w:val=\"single\" w:sz=\"4\"/><w:insideV w:val=\"single\" w:sz=\"4\"/></w:tblBorders>";

    /// <param name="parts">Further parts: name in word/ and content of the root element; headers get the relation id "r_header1".</param>
    public static OfficePackage Pack(string body, string? section = null, int compatibility = 15, string settings = "", string styles = "", string numbering = "", string flags = "", params (string Name, string Content)[] parts)
    {
        using var p = NewDocument.Create("en-US");
        const string w = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
        p.SetText("word/document.xml", $"<w:document {w}><w:body>{body}{section ?? Section()}</w:body></w:document>");
        p.SetText("word/styles.xml", $"<w:styles {w}><w:docDefaults><w:rPrDefault><w:rPr>{Font("Calibri", 11)}</w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
            + "<w:style w:type=\"table\" w:default=\"1\" w:styleId=\"TableNormal\"><w:name w:val=\"Normal Table\"/><w:tblPr><w:tblInd w:w=\"0\" w:type=\"dxa\"/><w:tblCellMar><w:top w:w=\"0\" w:type=\"dxa\"/><w:left w:w=\"108\" w:type=\"dxa\"/><w:bottom w:w=\"0\" w:type=\"dxa\"/><w:right w:w=\"108\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr></w:style>"
            + styles + "</w:styles>");
        p.SetText("word/settings.xml", $"<w:settings {w}><w:defaultTabStop w:val=\"720\"/>{settings}<w:compat>{flags}<w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"{compatibility}\"/></w:compat></w:settings>");
        var more = new List<(string Name, string Content)>(parts);
        if (numbering.Length > 0) more.Add(("numbering", numbering));
        const string rels = "word/_rels/document.xml.rels", types = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
        foreach (var (name, content) in more)
        {
            var kind = name.TrimEnd('1', '2', '3', '4');
            var root = kind switch { "header" => "w:hdr", "footer" => "w:ftr", _ => "w:" + kind };
            p.SetText($"word/{name}.xml", $"<{root} {w}>{content}</{root}>", types + kind + "+xml");
            var text = p.ReadText(rels);
            p.SetText(rels, text.Insert(text.LastIndexOf("</", StringComparison.Ordinal), $"<Relationship Id=\"r_{name}\" Type=\"{OfficePackage.DocRels}{kind}\" Target=\"{name}.xml\"/>"));
        }
        return OfficePackage.Open(p.ToBytes());
    }

    public static DocumentLayout Of(OfficePackage package) => new LayoutEngine(package).Layout(WordReader.Read(package));

    public static DocumentLayout Of(string body, string? section = null, int compatibility = 15, string settings = "", string styles = "", string numbering = "", string flags = "", params (string Name, string Content)[] parts)
    {
        using var p = Pack(body, section, compatibility, settings, styles, numbering, flags, parts);
        return Of(p);
    }

    public static string[] Texts(this DocumentLayout l, int page = 0) => [.. l.Pages[page].Lines.Select(x => x.ToString().TrimEnd(' ', '\n', '\f', '\v'))];

    public static LineBox Line_(this DocumentLayout l, string text) => l.Pages.SelectMany(p => p.Lines).First(x => x.ToString().StartsWith(text, StringComparison.Ordinal));
}
