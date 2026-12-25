using System.Globalization;
using System.Text;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Tests.Drawing;

/// <summary>
/// Whole files with new charts, rare charts, fills and all preset shapes. They stay in the output folder: printed by Word and Excel
/// they show how Office draws the same things (one drawing per line of the page, all in the theme of <see cref="Theme.Default"/>).
/// </summary>
public class NewDocumentTests
{
    private const string Wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";

    private static readonly (ChartKind Kind, ChartGrouping Grouping, bool Markers)[] Kinds =
    [
        (ChartKind.Column, ChartGrouping.Clustered, false), (ChartKind.Column, ChartGrouping.Stacked, false), (ChartKind.Bar, ChartGrouping.PercentStacked, false), (ChartKind.Line, ChartGrouping.Clustered, true),
        (ChartKind.Area, ChartGrouping.Stacked, false), (ChartKind.Pie, ChartGrouping.Clustered, false), (ChartKind.Doughnut, ChartGrouping.Clustered, false), (ChartKind.Scatter, ChartGrouping.Clustered, true),
        (ChartKind.Bubble, ChartGrouping.Clustered, false), (ChartKind.Radar, ChartGrouping.Clustered, true), (ChartKind.Bar, ChartGrouping.Clustered, false), (ChartKind.Column, ChartGrouping.Clustered, false),
    ];

    private static readonly object?[,] Numbers = { { "x", "A", "B" }, { 1.0, 12.0, 3.0 }, { 2.0, 18.0, 5.0 }, { 3.0, 9.0, 2.0 }, { 4.0, 22.0, 6.0 } };

    /// <summary>The Office 2013–2022 theme, whole: Office insists on every part of it.</summary>
    private static string ThemeXml()
    {
        static string Color(string name) => $"<a:{name}><a:srgbClr val=\"{Theme.Default.Color(name)!.Value.Hex}\"/></a:{name}>";
        const string solid = "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>";
        static string Gradient(int from, int to) => $"<a:gradFill rotWithShape=\"1\"><a:gsLst><a:gs pos=\"0\"><a:schemeClr val=\"phClr\"><a:tint val=\"{from}\"/></a:schemeClr></a:gs><a:gs pos=\"100000\"><a:schemeClr val=\"phClr\"><a:shade val=\"{to}\"/></a:schemeClr></a:gs></a:gsLst><a:lin ang=\"5400000\" scaled=\"0\"/></a:gradFill>";
        static string Line(int w) => $"<a:ln w=\"{w}\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\">{solid}<a:prstDash val=\"solid\"/><a:miter lim=\"800000\"/></a:ln>";
        static string Font(string name, string face) => $"<a:{name}><a:latin typeface=\"{face}\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:{name}>";
        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><a:theme xmlns:a=\"{Namespaces.A}\" name=\"Office\"><a:themeElements><a:clrScheme name=\"Office\">{string.Concat(new[] { "dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink" }.Select(Color))}</a:clrScheme>"
            + $"<a:fontScheme name=\"Office\">{Font("majorFont", "Calibri Light")}{Font("minorFont", "Calibri")}</a:fontScheme><a:fmtScheme name=\"Office\"><a:fillStyleLst>{solid}{Gradient(60000, 100000)}{Gradient(90000, 80000)}</a:fillStyleLst><a:lnStyleLst>{Line(6350)}{Line(12700)}{Line(19050)}</a:lnStyleLst>"
            + $"<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst>{solid}{solid}{solid}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>";
    }

    private static string Chart(int i)
    {
        var (kind, grouping, markers) = Kinds[i];
        var numeric = kind is ChartKind.Scatter or ChartKind.Bubble;
        var data = ChartBuilder.FromTable("Dane", 0, numeric ? 5 : 0, numeric ? Numbers : ChartTests.Table, kind);
        var editor = new ChartEditor(ChartBuilder.Build(new ChartSpec
        {
            Kind = kind, Grouping = grouping, Markers = markers, Series = kind == ChartKind.Doughnut ? [data[0]] : data, Title = i == 11 ? null : kind.ToString(), Labels = i is 0 or 2 or 4 or 5 or 6 or 8 or 10,
            CategoryTitle = i is 0 or 10 ? "miesiąc" : null, ValueTitle = i is 0 or 10 ? "tys. zł" : null, HasTitle = i != 11,
        }));
        // one of them edited in every way
        return i == 0 ? editor.SetTitle("Edytowany").SetSeriesColor(1, new Rgba(0xFFC00000)).SetPointColor(0, 2, new Rgba(0xFF00B050)).SetScale("500000002", 0, 200, 50).SetLegend("r").Xml : editor.Xml;
    }

    private static OfficePackage New(string main, string type)
    {
        var p = OfficePackage.CreateEmpty();
        p.SetText(main, "<x/>", type);
        p.AddRel("", "officeDocument", main);
        var theme = main[..main.IndexOf('/')] + "/theme/theme1.xml";
        p.SetText(theme, ThemeXml(), "application/vnd.openxmlformats-officedocument.theme+xml");
        p.AddRel(main, "theme", theme);
        return p;
    }

    // ───────────── files ─────────────

    /// <param name="charts">Chart parts, each on a line of its own.</param>
    /// <param name="more">Further paragraphs.</param>
    private static void Word(string name, IReadOnlyList<string> charts, string more, int drawings)
    {
        const string main = "word/document.xml", type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
        using var p = New(main, type);
        var body = new StringBuilder();
        for (var i = 0; i < charts.Count; i++) body.Append($"<w:p><w:r>{ChartBuilder.WordInline(ChartBuilder.AddTo(p, main, charts[i]), i + 1, "Wykres " + (i + 1), 432, 200)}</w:r></w:p>");
        p.SetText(main, $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:document xmlns:w=\"{Namespaces.W}\"><w:body>{body}{more}<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"720\" w:right=\"720\" w:bottom=\"720\" w:left=\"720\" w:header=\"360\" w:footer=\"360\" w:gutter=\"0\"/></w:sectPr></w:body></w:document>", type);
        Check(p, name, drawings);
    }

    private static void Excel(string name, IReadOnlyList<string> charts, IReadOnlyList<string> shapes)
    {
        const string ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", sheet = "xl/worksheets/sheet1.xml", drawing = "xl/drawings/drawing1.xml";
        const string bookType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml", sheetType = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml", drawingType = "application/vnd.openxmlformats-officedocument.drawing+xml";
        using var p = New("xl/workbook.xml", bookType);
        p.SetText(sheet, "<x/>", sheetType);
        p.SetText(drawing, "<x/>", drawingType);
        p.SetText("xl/workbook.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><workbook xmlns=\"{ns}\" xmlns:r=\"{Namespaces.R}\"><sheets><sheet name=\"Dane\" sheetId=\"1\" r:id=\"{p.AddRel("xl/workbook.xml", "worksheet", sheet)}\"/></sheets></workbook>", bookType);
        var rows = new StringBuilder();
        for (var r = 0; r < 5; r++)
        {
            rows.Append(CultureInfo.InvariantCulture, $"<row r=\"{r + 1}\">");
            foreach (var (table, first) in new[] { (ChartTests.Table, 0), (Numbers, 5) })
                for (var c = 0; c < table.GetLength(1); c++)
                    rows.Append(table[r, c] switch
                    {
                        double d => string.Create(CultureInfo.InvariantCulture, $"<c r=\"{(char)('A' + first + c)}{r + 1}\"><v>{d}</v></c>"),
                        string t => $"<c r=\"{(char)('A' + first + c)}{r + 1}\" t=\"inlineStr\"><is><t>{t}</t></is></c>", _ => "",
                    });
            rows.Append("</row>");
        }
        p.SetText(sheet, $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><worksheet xmlns=\"{ns}\" xmlns:r=\"{Namespaces.R}\"><sheetData>{rows}</sheetData><drawing r:id=\"{p.AddRel(sheet, "drawing", drawing)}\"/></worksheet>", sheetType);

        // three charts on a page
        var anchors = new StringBuilder();
        string At(double top, string item, long cx, long cy) => string.Create(CultureInfo.InvariantCulture, $"<xdr:absoluteAnchor><xdr:pos x=\"127000\" y=\"{Units.PtToEmu(top)}\"/><xdr:ext cx=\"{cx}\" cy=\"{cy}\"/>{item}<xdr:clientData/></xdr:absoluteAnchor>");
        for (var i = 0; i < charts.Count; i++) anchors.Append(At(90 + i * 225, ChartBuilder.SheetFrame(ChartBuilder.AddTo(p, drawing, charts[i]), i + 2, "Wykres " + (i + 1)), Units.PtToEmu(360), Units.PtToEmu(200)));
        for (var i = 0; i < shapes.Count; i++) anchors.Append(At(90 + charts.Count * 225 + i * 75, shapes[i], 2032000, 762000));
        p.SetText(drawing, $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><xdr:wsDr xmlns:xdr=\"{Namespaces.Xdr}\" xmlns:a=\"{Namespaces.A}\">{anchors}</xdr:wsDr>", drawingType);
        Check(p, name, charts.Count + shapes.Count);
    }

    /// <summary>Saves, opens again and draws everything.</summary>
    private static void Check(OfficePackage p, string name, int drawings)
    {
        var file = Path.GetFullPath(Path.Combine(Samples.OutputDir, "..", name));
        File.WriteAllBytes(file, p.ToBytes());
        using var again = OfficePackage.Open(file);
        Assert.Equal(drawings, Samples.Find(again).Count());
        foreach (var part in again.PartNames.Where(n => n.Contains("/charts/chart", StringComparison.Ordinal))) Assert.Equal(ChartBuilder.ContentType, again.ContentTypeOf(part));
        Assert.Equal(drawings, Samples.RenderAll(file).Count);
    }

    private static readonly NewShape[] Shapes = Enum.GetValues<NewShape>();

    [Fact]
    public void Word_charts_and_shapes() => Word("new-drawings.docx", [.. Kinds.Select((_, i) => Chart(i))],
        string.Concat(Shapes.Select(s => $"<w:p><w:r>{ShapeBuilder.WordInline(s, 160, 60, 100 + (int)s, "Kształt " + (int)s, s == NewShape.TextBox ? "<w:p><w:r><w:t>Pole tekstowe</w:t></w:r></w:p>" : null)}</w:r></w:p>")), Kinds.Length + Shapes.Length);

    [Fact]
    public void Excel_charts_and_shapes() => Excel("new-drawings.xlsx", [.. Kinds.Select((_, i) => Chart(i))], [.. Shapes.Select(s => ShapeBuilder.SheetShape(s, 0, 0, 2032000, 762000, 100 + (int)s, "Kształt " + (int)s, "Tekst"))]);

    // only for Word: Excel stops working on these hand-written charts, whose ranges do not exist in the workbook
    [Fact]
    public void Rare_charts() => Word("rare-charts.docx", [.. LookTests.Rare.Select(r => r.Xml)], "", LookTests.Rare.Length);

    [Fact]
    public void Crowded_axes() => Word("crowded-axes.docx", [.. LookTests.Crowded.Select(r => r.Xml)], "", LookTests.Crowded.Length);

    /// <summary>A page of small shapes in a grid; every cell is 56 × 70 points, every shape 44 × 33, the first at (24, 24).</summary>
    private static string Grid(IReadOnlyList<(string Geometry, string Look)> shapes, int firstId)
    {
        var sb = new StringBuilder();
        const int perPage = 90, columns = 9;
        for (var i = 0; i < shapes.Count; i++)
        {
            // the page of a shape is the one its paragraph begins on
            if (i % perPage == 0) sb.Append(i > 0 ? "</w:p><w:p><w:pPr><w:pageBreakBefore/></w:pPr>" : "<w:p>");
            long x = Units.PtToEmu(24 + i % columns * 60), y = Units.PtToEmu(24 + i % perPage / columns * 72), cx = Units.PtToEmu(44), cy = Units.PtToEmu(33);
            sb.Append(CultureInfo.InvariantCulture, $"<w:r><w:drawing><wp:anchor xmlns:wp=\"{Namespaces.Wp}\" distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"{firstId + i}\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\"><wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"page\"><wp:posOffset>{x}</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"page\"><wp:posOffset>{y}</wp:posOffset></wp:positionV><wp:extent cx=\"{cx}\" cy=\"{cy}\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/><wp:wrapNone/><wp:docPr id=\"{firstId + i}\" name=\"s{i}\"/><wp:cNvGraphicFramePr/>")
                .Append(CultureInfo.InvariantCulture, $"<a:graphic xmlns:a=\"{Namespaces.A}\"><a:graphicData uri=\"{Wps}\"><wps:wsp xmlns:wps=\"{Wps}\"><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{cx}\" cy=\"{cy}\"/></a:xfrm>{shapes[i].Geometry}{shapes[i].Look}</wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>");
        }
        return sb.Append("</w:p>").ToString();
    }

    private static string Preset(string name) => $"<a:prstGeom prst=\"{name}\"><a:avLst/></a:prstGeom>";

    [Fact]
    public void All_presets()
    {
        const string look = "<a:solidFill><a:srgbClr val=\"4472C4\"/></a:solidFill><a:ln w=\"6350\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill><a:miter lim=\"800000\"/></a:ln>";
        Word("presets.docx", [], Grid([.. GeometryTests.AllPresets.Select(n => (Preset(n), look))], 1), GeometryTests.AllPresets.Length);
    }

    internal static readonly string[] PatternNames =
        "pct5 pct10 pct20 pct25 pct30 pct40 pct50 pct60 pct70 pct75 pct80 pct90 horz vert ltHorz ltVert dkHorz dkVert narHorz narVert dashHorz dashVert cross dnDiag upDiag ltDnDiag ltUpDiag dkDnDiag dkUpDiag wdDnDiag wdUpDiag dashDnDiag dashUpDiag diagCross smCheck lgCheck smGrid lgGrid dotGrid smConfetti lgConfetti horzBrick diagBrick solidDmnd openDmnd dotDmnd plaid sphere weave divot shingle wave trellis zigZag".Split(' ');

    [Fact]
    public void Fills_lines_and_shadows()
    {
        const string noLine = "<a:ln><a:noFill/></a:ln>", stops = "<a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"C00000\"/></a:gs><a:gs pos=\"50000\"><a:srgbClr val=\"FFC000\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"4472C4\"/></a:gs></a:gsLst>", solid = "<a:solidFill><a:srgbClr val=\"4472C4\"/></a:solidFill>";
        static string Focus(string path, int l, int t, int r, int b) => $"<a:path path=\"{path}\"><a:fillToRect l=\"{l}\" t=\"{t}\" r=\"{r}\" b=\"{b}\"/></a:path>";
        var gradients = new[]
        {
            "<a:lin ang=\"0\" scaled=\"0\"/>", "<a:lin ang=\"2700000\" scaled=\"0\"/>", "<a:lin ang=\"2700000\" scaled=\"1\"/>", "<a:lin ang=\"5400000\" scaled=\"0\"/>", "<a:lin ang=\"13500000\" scaled=\"0\"/>", Focus("circle", 50000, 50000, 50000, 50000), Focus("circle", 0, 0, 100000, 100000),
            Focus("rect", 50000, 50000, 50000, 50000), Focus("rect", 100000, 100000, 0, 0),
        };
        List<(string, string)> items = [.. gradients.Select(g => (Preset("rect"), $"<a:gradFill rotWithShape=\"1\">{stops}{g}</a:gradFill>{noLine}"))];
        items.AddRange(PatternNames.Select(n => (Preset("rect"), $"<a:pattFill prst=\"{n}\"><a:fgClr><a:srgbClr val=\"000000\"/></a:fgClr><a:bgClr><a:srgbClr val=\"FFFFFF\"/></a:bgClr></a:pattFill>{noLine}")));
        items.AddRange(new[] { "solid", "dot", "dash", "lgDash", "dashDot", "lgDashDot", "lgDashDotDot", "sysDash", "sysDot", "sysDashDot" }.Select(d => (Preset("line"), $"<a:ln w=\"25400\">{solid}<a:prstDash val=\"{d}\"/></a:ln>")));
        items.AddRange(from kind in new[] { "triangle", "stealth", "diamond", "oval", "arrow" } from size in new[] { "sm", "med", "lg" } select (Preset("line"), $"<a:ln w=\"25400\">{solid}<a:tailEnd type=\"{kind}\" w=\"{size}\" len=\"{size}\"/></a:ln>"));
        items.AddRange(new[] { (50800, 38100, 2700000, 40000), (127000, 50800, 5400000, 63000), (0, 63500, 0, 50000) }.Select(s => (Preset("roundRect"), $"<a:solidFill><a:srgbClr val=\"FFC000\"/></a:solidFill>{noLine}<a:effectLst><a:outerShdw blurRad=\"{s.Item1}\" dist=\"{s.Item2}\" dir=\"{s.Item3}\" algn=\"tl\" rotWithShape=\"0\"><a:srgbClr val=\"000000\"><a:alpha val=\"{s.Item4}\"/></a:srgbClr></a:outerShdw></a:effectLst>")));
        items.AddRange(new[] { "dbl", "thickThin", "tri" }.Select(c => (Preset("rect"), $"<a:noFill/><a:ln w=\"76200\" cmpd=\"{c}\">{solid}<a:miter lim=\"800000\"/></a:ln>")));
        Word("fills.docx", [], Grid(items, 1), items.Count);
    }
}
