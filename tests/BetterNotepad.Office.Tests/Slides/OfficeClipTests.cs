using System.Text;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>
/// Charts and shapes from Office's clipboard package. The packages are made here after what is known of the format; no real copy of Excel
/// has been read yet.
/// </summary>
public sealed class OfficeClipTests : IDisposable
{
    private const string A = "http://schemas.openxmlformats.org/drawingml/2006/main", R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", C = "http://schemas.openxmlformats.org/drawingml/2006/chart",
        Head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n", Lc = "http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas", Folder = @"C:\Users\someone\Documents";

    private readonly OfficePackage _package = NewPresentation.Create();
    private readonly PresentationEditor _editor;

    public OfficeClipTests() => _editor = new PresentationEditor(PresentationReader.Read(_package), _package);

    public void Dispose() => _package.Dispose();

    private static string Frame(string id, long x = 90000000, long y = 40000000) =>
        $"<a:graphicFrame><a:nvGraphicFramePr><a:cNvPr id=\"2\" name=\"Chart 1\"/><a:cNvGraphicFramePr/></a:nvGraphicFramePr><a:graphic><a:graphicData uri=\"{C}\"><c:chart xmlns:c=\"{C}\" r:id=\"{id}\"/></a:graphicData></a:graphic><a:xfrm><a:off x=\"{x}\" y=\"{y}\"/><a:ext cx=\"4572000\" cy=\"2743200\"/></a:xfrm></a:graphicFrame>";

    /// <summary>The package of a clipboard.</summary>
    /// <param name="fill">Adds parts to the drawing and gives its shapes.</param>
    private static byte[] Clip(Func<OfficePackage, string, string> fill, string root = "clipboard/", string prefix = "lc", bool theme = true)
    {
        using var p = OfficePackage.CreateEmpty();
        var drawing = root + "drawings/drawing1.xml";
        p.SetText(drawing, "<a:graphic/>", "application/vnd.openxmlformats-officedocument.drawing+xml");
        p.AddRel("", R + "/graphicFrameDoc", drawing);
        if (theme)
        {
            p.SetText(root + "theme/theme1.xml", ThemeGallery.All[3].ToXml(), "application/vnd.openxmlformats-officedocument.theme+xml");
            p.AddRel(drawing, "theme", root + "theme/theme1.xml");
        }
        var shapes = fill(p, drawing);
        p.SetText(drawing, $"{Head}<a:graphic xmlns:a=\"{A}\"><a:graphicData uri=\"{Lc}\"><{prefix}:lockedCanvas xmlns:{prefix}=\"{Lc}\" xmlns:r=\"{R}\"><a:nvGrpSpPr><a:cNvPr id=\"0\" name=\"\"/><a:cNvGrpSpPr/></a:nvGrpSpPr>"
            + $"<a:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"4572000\" cy=\"2743200\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"4572000\" cy=\"2743200\"/></a:xfrm></a:grpSpPr>{shapes}</{prefix}:lockedCanvas></a:graphicData></a:graphic>", "application/vnd.openxmlformats-officedocument.drawing+xml");
        return p.ToBytes();
    }

    private static string ChartXml(Func<string, string>? formula = null)
    {
        static string Ref(string at) => $"'{Folder}\\[Budget 2024.xlsx]Year plan'!{at}";
        var xml = ChartBuilder.Build(new ChartSpec
        {
            Kind = ChartKind.Column,
            Series = [Series("Plan", "C", [10.5, 20, 30]), Series("Real", "D", [11, 19, null])],
        });
        return formula is null ? xml : System.Text.RegularExpressions.Regex.Replace(xml, "(?<=<c:f>)[^<]*(?=</c:f>)", m => XmlText.Content(formula(XmlText.Decode(m.Value))));

        static ChartSeriesData Series(string name, string column, double?[] values) => new()
        {
            Name = name, NameFormula = Ref($"${column}$4"), Categories = ["Q1", "Q2", "Q3"], CategoriesFormula = Ref("$B$5:$B$7"), Values = values, ValuesFormula = Ref($"${column}$5:${column}$7"),
        };
    }

    /// <summary>A chart as from Excel: its numbers in a file somewhere, or a whole workbook beside it with things nobody meant to give away.</summary>
    internal static byte[] FromExcel(bool embedded, Func<string, string>? formula = null, string root = "clipboard/", string prefix = "lc") => Clip((p, drawing) =>
    {
        var chart = root + "charts/chart1.xml";
        p.SetText(chart, ChartXml(formula), "application/vnd.openxmlformats-officedocument.drawingml.chart+xml");
        string id;
        if (embedded)
        {
            var book = root + "embeddings/Microsoft_Excel_Sheet1.xlsx";
            p.SetPart(book, ChartWorkbook.Create("Secret salaries", new object?[,] { { "Nobody should see this", 123456.0 } }), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
            id = p.AddRel(chart, "package", book);
        }
        else id = p.AddRel(chart, "oleObject", "file:///" + Folder + "\\Budget%202024.xlsx", external: true);
        p.SetText(chart, p.ReadText(chart).Replace("</c:chartSpace>", $"<c:externalData xmlns:r=\"{R}\" r:id=\"{id}\"><c:autoUpdate val=\"0\"/></c:externalData></c:chartSpace>", StringComparison.Ordinal));
        return Frame(p.AddRel(drawing, "chart", chart));
    }, root, prefix);

    /// <summary>All text of a file, also of the workbooks in it.</summary>
    private static string Everything(byte[] file)
    {
        var sb = new StringBuilder();
        using var p = OfficePackage.Open(file);
        foreach (var n in p.PartNames)
            if (n.EndsWith(".xlsx", StringComparison.Ordinal)) sb.Append(Everything(p.ReadBytes(n)));
            else if (n.EndsWith(".xml", StringComparison.Ordinal) || n.EndsWith(".rels", StringComparison.Ordinal))
            {
                sb.Append(p.ReadText(n));
                foreach (var r in p.RelsOf(n)) sb.Append(r.Target).Append('\n');
            }
        return sb.ToString();
    }

    [Theory, InlineData(false), InlineData(true)]
    public void AChartOfExcelStaysAChartWithItsNumbersOnly(bool embedded)
    {
        var f = SlideFragment.FromOffice(FromExcel(embedded))!;
        Assert.True(f.HasCharts);
        _editor.Paste(f);
        var chart = Assert.IsType<ChartShape>(Assert.Single(_editor.SelectedShapes));
        var box = chart.OwnBox!.Value;
        Assert.Equal((4572000, 2743200, 6096000.0, 3429000.0), (box.Width, box.Height, box.CenterX, box.CenterY));
        Assert.Equal(new object?[,] { { null, "Plan", "Real" }, { "Q1", 10.5, 11.0 }, { "Q2", 20.0, 19.0 }, { "Q3", 30.0, null } }, _editor.ChartCells(chart.Id));
        var file = SlideDump.RoundTrip(_editor);
        Handout.Give($"clip-excel-{(embedded ? "embedded" : "linked")}", file);
        var all = Everything(file);
        foreach (var secret in new[] { "someone", "Budget", "Secret", "Nobody", "123456", ".xlsx]" }) Assert.DoesNotContain(secret, all);
        // the workbook has the numbers where the chart looks for them
        using var saved = OfficePackage.Open(file);
        using var book = OfficePackage.Open(saved.ReadBytes(Assert.Single(saved.PartNames, static n => n.StartsWith("ppt/embeddings/", StringComparison.Ordinal))));
        Assert.Equal("Year plan", book.ReadXml("xl/workbook.xml")!.Child("x:sheets")!.Children.Single()["name"]);
        string? At(string cell) => book.ReadXml("xl/worksheets/sheet1.xml")!.Descendants().Single(c => c.Name == "x:c" && c["r"] == cell) is var c ? c.Child("x:v")?.Text ?? c.Descendant("x:t")?.Text : null;
        Assert.Equal(("Plan", "Q1", "10.5", "19"), (At("C4"), At("B5"), At("C5"), At("D6")));
        // and stays the place where they are changed
        var cells = _editor.ChartCells(chart.Id);
        cells[1, 1] = 77.0;
        _editor.SetChartCells(chart.Id, cells);
        file = SlideDump.RoundTrip(_editor);
        Assert.Contains("'Year plan'!$C$5:$C$7", Everything(file));
        Assert.Equal(77.0, _editor.ChartCells(chart.Id)[1, 1]);
        _editor.Undo();
        _editor.Undo();
        Assert.DoesNotContain(_editor.Presentation.Slides[0].Shapes, static s => s is ChartShape);
    }

    /// <summary>With our look it follows the presentation, with its own it keeps the colors and fonts of the workbook's theme.</summary>
    [Fact]
    public void ItsColorsStayWhenWished()
    {
        var f = SlideFragment.FromOffice(FromExcel(false))!;
        _editor.Paste(f);
        Assert.Null(Override());
        _editor.Paste(f, new PasteOptions { Look = PasteLook.Source });
        Assert.Contains("D1495B", Override());
        var part = _editor.ChartPart(_editor.SelectedShapes[0].Id)!;
        Assert.Equal("lt1", XmlParser.Parse(_package.ReadText(part)).Child("c:clrMapOvr")!["bg1"]);
        Handout.Give("clip-excel-looks", SlideDump.RoundTrip(_editor));

        string? Override() => _package.PartByKind(_editor.ChartPart(_editor.SelectedShapes[0].Id)!, "themeOverride") is { } o ? _package.ReadText(o) : null;
    }

    [Fact]
    public void NamesInsteadOfPlacesBecomeATable()
    {
        _editor.Paste(SlideFragment.FromOffice(FromExcel(false, static f => $"'{Folder}\\Budget 2024.xlsx'!Name{f.Length}"))!);
        var id = _editor.SelectedShapes[0].Id;
        Assert.Equal(20.0, _editor.ChartCells(id)[2, 1]);
        var file = SlideDump.RoundTrip(_editor);
        Assert.DoesNotContain("Budget", Everything(file));
        Handout.Give("clip-excel-names", file);
    }

    /// <summary>Dates and percentages show as such where the numbers are edited; labels of two levels stand side by side.</summary>
    [Fact]
    public void FormatsOfNumbersAndLabelsOfTwoLevelsAreKept()
    {
        var book = ChartWorkbook.FromCaches(XmlParser.Parse($"<c:chartSpace xmlns:c=\"{C}\"><c:x><c:numRef><c:f>Data!$A$2:$A$3</c:f><c:numCache><c:formatCode>yyyy\\-mm\\-dd</c:formatCode><c:ptCount val=\"2\"/><c:pt idx=\"0\"><c:v>46014</c:v></c:pt><c:pt idx=\"1\"><c:v>46015</c:v></c:pt></c:numCache></c:numRef>"
            + "<c:numRef><c:f>Data!$B$2:$B$3</c:f><c:numCache><c:formatCode>0.0%</c:formatCode><c:pt idx=\"0\"><c:v>0.125</c:v></c:pt><c:pt idx=\"1\" formatCode=\"General\"><c:v>3</c:v></c:pt></c:numCache></c:numRef>"
            + "<c:multiLvlStrRef><c:f>'Two levels'!$A$1:$B$2</c:f><c:multiLvlStrCache><c:lvl><c:pt idx=\"0\"><c:v>inner 1</c:v></c:pt><c:pt idx=\"1\"><c:v>inner 2</c:v></c:pt></c:lvl><c:lvl><c:pt idx=\"0\"><c:v>outer</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:x></c:chartSpace>"))!;
        if (Environment.GetEnvironmentVariable("BN_SLIDES_OUT") is { Length: > 0 } folder) File.WriteAllBytes(Path.Combine(folder, "formats.xlsx"), book);
        using var p = OfficePackage.Open(book);
        Assert.Contains("formatCode=\"yyyy\\-mm\\-dd\"", p.ReadText("xl/styles.xml"));
        Assert.Contains("<c r=\"B1\" t=\"inlineStr\"><is><t xml:space=\"preserve\">inner 1</t></is></c>", p.ReadText("xl/worksheets/sheet2.xml"));
        Assert.Contains("<c r=\"A1\" t=\"inlineStr\"><is><t xml:space=\"preserve\">outer</t></is></c>", p.ReadText("xl/worksheets/sheet2.xml"));
    }

    /// <summary>Nothing depends on how parts and prefixes are called.</summary>
    [Fact]
    public void OtherNamesOfPartsAreFound()
    {
        Assert.True(SlideFragment.FromOffice(FromExcel(true, root: "anything/", prefix: "x9"))!.HasCharts);
        Assert.True(SlideFragment.FromOffice(FromExcel(true, root: ""))!.HasCharts);
    }

    [Fact]
    public void ShapesPicturesAndGroupsComeToo()
    {
        const string style = "<a:style><a:lnRef idx=\"2\"><a:schemeClr val=\"accent1\"/></a:lnRef><a:fillRef idx=\"1\"><a:schemeClr val=\"accent1\"/></a:fillRef><a:effectRef idx=\"0\"><a:schemeClr val=\"accent1\"/></a:effectRef><a:fontRef idx=\"minor\"><a:schemeClr val=\"lt1\"/></a:fontRef></a:style>";
        static string Sp(int id, long x, string text) => $"<a:sp><a:nvSpPr><a:cNvPr id=\"{id}\" name=\"Shape {id}\"/><a:cNvSpPr/></a:nvSpPr><a:spPr><a:xfrm><a:off x=\"{x}\" y=\"0\"/><a:ext cx=\"1000000\" cy=\"1000000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></a:spPr><a:txSp><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang=\"pl-PL\"/><a:t>{text}</a:t></a:r></a:p></a:txBody><a:useSpRect/></a:txSp>{style}</a:sp>";
        var clip = Clip((p, drawing) =>
        {
            p.SetPart("clipboard/media/image1.png", TestPicture.Png(20, 10).Bytes, "image/png");
            var picture = p.AddRel(drawing, "image", "clipboard/media/image1.png");
            return Sp(2, 0, "One") + $"<a:pic><a:nvPicPr><a:cNvPr id=\"3\" name=\"Picture\"/><a:cNvPicPr/></a:nvPicPr><a:blipFill><a:blip r:embed=\"{picture}\"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:spPr><a:xfrm><a:off x=\"1500000\" y=\"0\"/><a:ext cx=\"2000000\" cy=\"1000000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></a:spPr></a:pic>"
                + $"<a:grpSp><a:nvGrpSpPr><a:cNvPr id=\"4\" name=\"Group\"/><a:cNvGrpSpPr/></a:nvGrpSpPr><a:grpSpPr><a:xfrm><a:off x=\"4000000\" y=\"0\"/><a:ext cx=\"2000000\" cy=\"1000000\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"2000000\" cy=\"1000000\"/></a:xfrm></a:grpSpPr>{Sp(5, 0, "In")}{Sp(6, 1000000, "side")}</a:grpSp>";
        });
        var f = SlideFragment.FromOffice(clip)!;
        Assert.False(f.HasCharts);
        Assert.Equal("One\nIn\nside", f.PlainText);
        _editor.Paste(f, new PasteOptions { At = (1000000, 1000000) });
        Assert.Equal([typeof(AutoShape), typeof(PictureShape), typeof(GroupShape)], _editor.SelectedShapes.Select(static s => s.GetType()));
        Assert.Equal((1000000, 1000000), (_editor.SelectedShapes[0].OwnBox!.Value.X, _editor.SelectedShapes[0].OwnBox!.Value.Y));
        var look = PageResolver.Of(_editor.Presentation, _editor.Page!);
        Assert.Equal("156082", ((SolidFill)look.LookOf(_editor.SelectedShapes[0]).Fill).Color.Hex);
        Handout.Give("clip-shapes", SlideDump.RoundTrip(_editor));
    }

    /// <summary>Whatever is there instead: nothing, so that the picture beside it is taken, and never an error.</summary>
    [Fact]
    public void WhatItDoesNotUnderstandIsLeftToThePicture()
    {
        Assert.Null(SlideFragment.FromOffice([]));
        Assert.Null(SlideFragment.FromOffice("no package"u8.ToArray()));
        Assert.Null(SlideFragment.FromOffice(Clip(static (_, _) => "")));
        Assert.Null(SlideFragment.FromOffice(Clip(static (_, _) => "<a:contentPart/>")));
        Assert.Null(SlideFragment.FromOffice(Clip(static (p, d) =>
        {
            p.SetText("clipboard/charts/chartEx1.xml", "<cx:chartSpace xmlns:cx=\"http://schemas.microsoft.com/office/drawing/2014/chartex\"/>", "application/vnd.ms-office.chartex+xml");
            return $"<a:graphicFrame><a:nvGraphicFramePr><a:cNvPr id=\"2\" name=\"x\"/><a:cNvGraphicFramePr/></a:nvGraphicFramePr><a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/drawing/2014/chartex\"><cx:chart xmlns:cx=\"http://schemas.microsoft.com/office/drawing/2014/chartex\" r:id=\"{p.AddRel(d, "chart", "clipboard/charts/chartEx1.xml")}\"/></a:graphicData></a:graphic></a:graphicFrame>";
        })));
        // a whole package cut off or stirred at any place
        var good = FromExcel(true);
        var random = new Random(5);
        for (var i = 0; i < 300; i++)
        {
            var bad = i % 2 == 0 ? good[..random.Next(good.Length)] : (byte[])good.Clone();
            if (i % 2 == 1) for (var k = 0; k < 20; k++) bad[random.Next(bad.Length)] = (byte)random.Next(256);
            if (SlideFragment.FromOffice(bad) is { } f)
            {
                _editor.Paste(f);
                _editor.Undo();
            }
        }
        SlideDump.RoundTrip(_editor);
    }

    [Fact]
    public void NamesOfFilesAreTakenOutOfFormulas()
    {
        static string Clean(string f) => XmlText.Decode(System.Text.RegularExpressions.Regex.Match(ChartWorkbook.WithoutBooks($"<c:f>{XmlText.Content(f)}</c:f>"), "<c:f>(.*)</c:f>").Groups[1].Value);
        Assert.Equal("'Year plan'!$A$1:$A$3", Clean(@"'C:\a b\[Book.xlsx]Year plan'!$A$1:$A$3"));
        Assert.Equal("Sheet1!$A$1", Clean("[Book.xlsx]Sheet1!$A$1"));
        Assert.Equal("('It''s'!$A$1,Sheet2!$B$2)", Clean(@"('C:\x\[B.xlsx]It''s'!$A$1,[B.xlsx]Sheet2!$B$2)"));
        Assert.Equal("Sheet1!$A$1", Clean("Sheet1!$A$1"));
    }
}
