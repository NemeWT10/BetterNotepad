using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Tests.Sheet;
using BetterNotepad.OpenDocument;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.OpenDocument.Sheets;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;

namespace BetterNotepad.Office.Tests.OpenDocument;

/// <summary>Spreadsheets as LibreOffice writes them, turned into workbooks.</summary>
public class SheetReadingTests
{
    private static OfficePackage Package(string name, params LossKind[] losses)
    {
        var r = SheetCorpusTests.Convert(LibreSheets.All[name]().ToBytes());
        Assert.Equal(losses, r.Losses.Select(static l => l.Kind));
        return OfficePackage.Open(r.Bytes);
    }

    private static Worksheet First(Workbook w)
    {
        w.Sheets[0].EnsureLoaded();
        return w.Sheets[0];
    }

    [Fact]
    public void Values_of_every_type()
    {
        using var w = SheetCorpus.Open(Package("lo-01-values"));
        var s = First(w);
        string[][] shown =
        [
            ["Zażółć gęślą jaźń", "1234,5", "99,90 zł", "25,60%", "14.03.2026"], ["13:45:30", "PRAWDA", "14.03.26 18:30", "49:30", "-0,000125"], ["#DZIEL/0!", "#N/D", "#ARG!", "  dwie spacje  i tab\tx", "pierwszy\ndrugi & <trzeci>"],
            ["31.12.1999", "50,00%", "0.01.1900", "1850-05-01", "05.01.1900"],
        ];
        for (var r = 0; r < shown.Length; r++)
            for (var c = 0; c < shown[r].Length; c++) Assert.Equal(shown[r][c], s.Text(r, c).Text.Replace('\u00A0', ' '));
        Assert.Equal("1/0", s.Formula(2, 0));
    }

    [Fact]
    public void Rows_columns_and_a_million_of_nothing()
    {
        using var package = Package("lo-02-rows");
        var xml = package.ReadText("xl/worksheets/sheet1.xml");
        Assert.True(xml.Length < 6000, xml.Length.ToString());
        using var w = SheetCorpus.Open(package);
        var s = First(w);
        Assert.Equal(new CellRange(0, 0, 100010, 4), s.UsedRange);
        Assert.Equal("daleko", s.Value(100010, 0).Text);
        Assert.Equal((7, 7), (s.Value(1, 0).Number, s.Value(3, 0).Number));
        Assert.Equal(189, s.ColumnPixels(0));
        Assert.Equal((0, 0, 85), (s.ColumnPixels(1), s.ColumnPixels(2), s.ColumnPixels(3)));
        Assert.Equal(28.35, s.RowHeight(2), 0.01);
        Assert.Equal(12.81, s.RowHeight(5000), 0.01);
        Assert.True(s.IsRowHidden(4) && !s.IsRowHidden(5) && s.IsRowHidden(6));
        Assert.Contains("<mergeCell ref=\"A8:B9\"/>", xml);
        Assert.Contains("outlineLevel=\"2\"", xml);
        var green = Rgba.Parse("#CCFFCC");
        Rgba? Fill(int r, int c) => w.Palette.Resolve(s.Style(r, c).Fill.Foreground);
        // the color of the column, where the row does not say otherwise
        Assert.Equal(green, Fill(4000, 1));
        Assert.Equal(green, Fill(7, 3));
        Assert.Equal(Rgba.Parse("#FFCCCC"), Fill(9, 200));
        Assert.True(s.Style(9, 0).Fill.IsNone);
    }

    [Theory]
    [InlineData("D1", "SUM(A1:C1)")]
    [InlineData("E1", "SUM('Drugi arkusz'!A1:C1)")]
    [InlineData("D2", "A2&\";\"&$B$1")]
    [InlineData("E2", "SUM(A1:A2,C1)")]
    [InlineData("A3", "SUM(A1:B2 B1:C2)")]
    [InlineData("B3", "YEAR(TODAY())")]
    [InlineData("C3", "_xlfn.CEILING.MATH(7,5)")]
    [InlineData("D3", "NORMSDIST(0)")]
    [InlineData("E3", "DAY(EOMONTH(DATE(2026,2,1),0))")]
    [InlineData("A4", "{1,2;3,4}*2")]
    [InlineData("C4", "SUM(Dane:'Drugi arkusz'!A1)", "SUM('Dane:Drugi arkusz'!A1)")]
    [InlineData("D4", null)]
    [InlineData("E4", "SUM(1:2)")]
    [InlineData("C5", "SUM([1]Arkusz1!A1:B2)")]
    [InlineData("D5", "Stawka*2")]
    [InlineData("E5", "_xlfn.BETA.DIST(0.8,2,3,TRUE(),0,1)")]
    [InlineData("A6", "IF(A1<>1,\"a\"\"b\",3)")]
    [InlineData("B6", "_xlfn.XLOOKUP(5,A2:C2,A1:C1)")]
    [InlineData("C6", "SUM(#REF!,1)")]
    [InlineData("D6", null)]
    [InlineData("E6", "ROUND(5.2,0)")]
    public void Formulas(string cell, string? formula, string? other = null)
    {
        using var w = SheetCorpus.Open(Package("lo-03-formulas", LossKind.Formulas));
        var at = CellRef.Parse(cell)!.Value;
        Assert.Equal(other ?? formula, First(w).Formula(at.Row, at.Column));
        // what cannot be kept stays as a value
        if (formula is null) Assert.True(First(w).Value(at.Row, at.Column).Number > 0);
    }

    [Fact]
    public void Names_and_links_to_other_files()
    {
        using var package = Package("lo-03-formulas", LossKind.Formulas);
        var book = package.ReadText("xl/workbook.xml");
        Assert.Contains("<definedName name=\"Stawka\">6</definedName>", book);
        // one to the left: written for C3, wanted for A1
        Assert.Contains("<definedName name=\"Obok\">Dane!XFD1</definedName>", book);
        Assert.Contains("<definedName name=\"Blok\">'Drugi arkusz'!$A$1:$C$1</definedName>", book);
        Assert.Equal(2, book.Split("<sheet ").Length - 1);
        var link = package.ReadText("xl/externalLinks/externalLink1.xml");
        Assert.Contains("<sheetName val=\"Arkusz1\"/>", link);
        Assert.Contains("<row r=\"2\"><cell r=\"A2\"><v>3</v></cell><cell r=\"B2\" t=\"str\"><v>a</v></cell></row>", link);
    }

    [Fact]
    public void Looks_rich_text_and_links()
    {
        using var package = Package("lo-04-looks");
        using var w = SheetCorpus.Open(package);
        var s = First(w);
        var bold = s.Style(0, 0).Font;
        Assert.True(bold is { Bold: true, Italic: true, Size: 14, Name: "Liberation Serif", Underline: UnderlineKind.Single });
        var border = s.Style(0, 1).Border;
        Assert.Equal((LineKind.Thick, LineKind.Hair, LineKind.None, LineKind.Double), (border.Bottom.Kind, border.Left.Kind, border.Right.Kind, border.Top.Kind));
        Assert.Equal((-45, true, VerticalAlign.Center), (s.Style(0, 2).Alignment.Rotation, s.Style(0, 2).Alignment.Wrap, s.Style(0, 2).Alignment.Vertical));
        Assert.Equal((HorizontalAlign.Left, 2), (s.Style(0, 3).Alignment.Horizontal, s.Style(0, 3).Alignment.Indent));
        Assert.Contains("<cellStyle name=\"Mój styl\"", package.ReadText("xl/styles.xml"));
        var rich = s.RichText(1, 0)!;
        Assert.Equal(["zwykły ", "czerwony", " i ", "m", "ał", "y"], rich.Runs.Select(static r => r.Text));
        Assert.Equal((12.0, 12.0, 8.0), (rich.Runs[0].Font!.Size, rich.Runs[1].Font!.Size, rich.Runs[3].Font!.Size));
        Assert.True(rich.Runs[1].Font!.Bold && rich.Runs[3].Font!.Script == ScriptPosition.Superscript);
        Assert.Equal("https://www.example.com/a?b=1&c=2", s.HyperlinkAt(1, 1)!.Target);
        Assert.Equal("'Inny arkusz'!B3", s.HyperlinkAt(1, 2)!.Location);
        Assert.True(s.Style(1, 3).Border is { DiagonalUp: true, DiagonalDown: false });
    }

    [Fact]
    public void Conditional_formats()
    {
        using var package = Package("lo-05-conditions");
        var xml = package.ReadText("xl/worksheets/sheet1.xml");
        foreach (var part in new[]
                 {
                     "<conditionalFormatting sqref=\"A1:A10\"><cfRule type=\"cellIs\" dxfId=\"0\" priority=\"1\" operator=\"greaterThan\"><formula>5</formula></cfRule><cfRule type=\"cellIs\" dxfId=\"1\" priority=\"2\" operator=\"between\"><formula>1</formula><formula>3</formula></cfRule>",
                     // written for A1, wanted for B1
                     "<cfRule type=\"expression\" dxfId=\"2\" priority=\"3\"><formula>$A1&gt;MAX(C$1:C$3,2)</formula></cfRule>", "<cfRule type=\"duplicateValues\" dxfId=\"1\"", "<cfRule type=\"top10\" dxfId=\"0\" priority=\"5\" rank=\"3\"/>", " percent=\"1\" bottom=\"1\" rank=\"20\"/>",
                     "text=\"1\"><formula>NOT(ISERROR(SEARCH(\"1\",D1)))</formula>", "<cfvo type=\"min\"/><cfvo type=\"percentile\" val=\"50\"/><cfvo type=\"max\"/><color rgb=\"FFFF0000\"/>", "<iconSet iconSet=\"3Arrows\"><cfvo type=\"percent\" val=\"0\"/><cfvo type=\"percent\" val=\"33\"/><cfvo type=\"num\" val=\"20\"/>",
                     "sqref=\"H1:H5 H7:H10\"><cfRule type=\"timePeriod\"", "timePeriod=\"lastMonth\"", "<formula>YEAR(H1)=YEAR(TODAY())+1</formula>", "<x14:cfvo type=\"autoMin\"/><x14:cfvo type=\"num\"><xm:f>40</xm:f></x14:cfvo>", "<x14:iconSet iconSet=\"3Stars\" showValue=\"0\">",
                 }) Assert.Contains(part, xml);
        using var w = SheetCorpus.Open(package);
        Assert.Equal(16, First(w).Rules.Count);
    }

    [Fact]
    public void Conditions_in_styles_of_old_files()
    {
        using var package = Package("lo-06-old-conditions");
        var xml = package.ReadText("xl/worksheets/sheet1.xml");
        Assert.Contains("<conditionalFormatting sqref=\"A1:B1 A2:A3\"><cfRule type=\"cellIs\" dxfId=\"0\" priority=\"1\" operator=\"greaterThan\"><formula>10</formula></cfRule><cfRule type=\"cellIs\" dxfId=\"1\" priority=\"2\" operator=\"between\"><formula>5</formula><formula>9</formula>", xml);
        Assert.Contains("<conditionalFormatting sqref=\"C1:C3\"><cfRule type=\"expression\" dxfId=\"0\" priority=\"3\"><formula>C1=MAX($C$1:$C$3)</formula>", xml);
    }

    [Fact]
    public void Validations()
    {
        using var package = Package("lo-07-checks");
        var xml = package.ReadText("xl/worksheets/sheet1.xml");
        foreach (var part in new[]
                 {
                     "<dataValidation type=\"list\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" errorTitle=\"Błąd\" error=\"Nie ma takiej&#10;odpowiedzi\" promptTitle=\"Podpowiedź\" prompt=\"Wybierz z listy\" sqref=\"B1\"><formula1>\"tak,nie,może\"</formula1>", "<formula1>Kontrola!$C$1:$C$7</formula1>",
                     "type=\"whole\" allowBlank=\"1\" showDropDown=\"1\" errorStyle=\"warning\" showErrorMessage=\"1\" sqref=\"B3\"><formula1>1</formula1><formula2>C3*2</formula2>", "type=\"decimal\" operator=\"greaterThanOrEqual\" allowBlank=\"1\" sqref=\"B4\"><formula1>0.5</formula1>", "type=\"textLength\" operator=\"notBetween\"",
                     "type=\"date\" operator=\"lessThan\" allowBlank=\"1\" sqref=\"B6\"><formula1>DATE(2030,1,1)</formula1>", "type=\"custom\" allowBlank=\"1\" sqref=\"B7\"><formula1>ISNUMBER(B7)</formula1>",
                 }) Assert.Contains(part, xml);
    }

    [Fact]
    public void Comments()
    {
        using var w = SheetCorpus.Open(Package("lo-08-notes"));
        var s = First(w);
        Assert.Equal(("Jan Przykład", "Pierwsza linia\ndruga"), (s.NoteAt(0, 0)!.Author, s.NoteAt(0, 0)!.Text.Text));
        Assert.False(s.NoteAt(0, 0)!.Visible);
        Assert.True(s.NoteAt(1, 1) is { Visible: true, Text.Text: "zawsze widać" });
        Assert.Equal(5, s.Value(0, 0).Number);
    }

    [Fact]
    public void Filters_and_tables()
    {
        using var package = Package("lo-09-ranges");
        Assert.Contains("<autoFilter ref=\"A1:C5\"><filterColumn colId=\"0\"><filters><filter val=\"Gdańsk\"/><filter val=\"Kraków\"/></filters></filterColumn><filterColumn colId=\"1\"><customFilters><customFilter operator=\"greaterThanOrEqual\" val=\"4\"/></customFilters></filterColumn></autoFilter>", package.ReadText("xl/worksheets/sheet1.xml"));
        var table = package.ReadText("xl/tables/table1.xml");
        Assert.Contains("displayName=\"Tabelka\" ref=\"A1:B3\"", table);
        Assert.Contains("<sortState ref=\"A2:B3\"><sortCondition descending=\"1\" ref=\"B2:B3\"/></sortState><tableColumns count=\"2\"><tableColumn id=\"1\" name=\"A\"/>", table);
        Assert.Contains("<definedName name=\"BezPrzyciskow\">Inna!$A$1:$A$3</definedName>", package.ReadText("xl/workbook.xml"));
        using var w = SheetCorpus.Open(package);
        Assert.True(First(w).IsRowHidden(3));
        Assert.Equal("Tabelka", w.Sheets[1].Tables[0].Name);
    }

    [Fact]
    public void Charts_read_the_cells_of_the_sheet()
    {
        using var package = Package("lo-10-chart");
        var chart = package.ReadText("xl/charts/chart1.xml");
        Assert.Contains("<c:f>Wykres!$B$2:$B$4</c:f>", chart);
        Assert.Contains("<c:v>25</c:v>", chart);
        Assert.Contains("<c:v>III</c:v>", chart);
        Assert.Contains("Sprzedaż", chart);
        using var w = SheetCorpus.Open(package);
        Assert.Equal(1, First(w).Drawings.Count);
    }

    [Fact]
    public void Shapes_and_pictures_lie_where_they_lay()
    {
        using var package = Package("lo-11-shapes");
        var xml = package.ReadText("xl/drawings/drawing1.xml");
        // 1 cm and 5 cm from the corner of the sheet, a column being 85 pixels wide
        Assert.Contains("<xdr:twoCellAnchor editAs=\"absolute\"><xdr:from><xdr:col>0</xdr:col><xdr:colOff>360000</xdr:colOff><xdr:row>11</xdr:row>", xml);
        // half a centimetre inside of B1
        Assert.Contains("<xdr:twoCellAnchor editAs=\"twoCell\"><xdr:from><xdr:col>1</xdr:col><xdr:colOff>180000</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>72000</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col>", xml);
        Assert.Contains("Tekst w środku", xml);
        Assert.Single(package.PartNames, static p => p.StartsWith("xl/media/", StringComparison.Ordinal));
        Assert.True(xml.IndexOf("Obraz 1", StringComparison.Ordinal) < xml.IndexOf("Prostokąt", StringComparison.Ordinal));
    }

    [Fact]
    public void Views()
    {
        using var package = Package("lo-12-views");
        Assert.Contains("<sheetView showZeros=\"0\" zoomScale=\"120\" zoomScaleNormal=\"120\" workbookViewId=\"0\"><pane xSplit=\"1\" ySplit=\"2\" topLeftCell=\"B6\" activePane=\"bottomRight\" state=\"frozen\"/><selection pane=\"bottomRight\" activeCell=\"D8\" sqref=\"D8\"/>", package.ReadText("xl/worksheets/sheet1.xml"));
        Assert.Contains("<sheetView showGridLines=\"0\" showZeros=\"0\" tabSelected=\"1\" workbookViewId=\"0\"><pane ySplit=\"3000\" topLeftCell=\"A10\" activePane=\"bottomLeft\"/>", package.ReadText("xl/worksheets/sheet2.xml"));
        Assert.Contains("topLeftCell=\"C21\"", package.ReadText("xl/worksheets/sheet3.xml"));
        Assert.Contains("<tabColor rgb=\"FFFF8000\"/>", package.ReadText("xl/worksheets/sheet4.xml"));
        var book = package.ReadText("xl/workbook.xml");
        Assert.Contains("activeTab=\"1\"", book);
        Assert.Contains("name=\"Ukryty\" sheetId=\"4\" state=\"hidden\"", book);
        // the settings of LibreOffice wait for the way back
        Assert.Contains(package.PartNames, static p => p.StartsWith(ForeignFormats.KeepFolder, StringComparison.Ordinal));
    }

    [Fact]
    public void Printing()
    {
        using var package = Package("lo-13-print");
        var xml = package.ReadText("xl/worksheets/sheet1.xml");
        foreach (var part in new[]
                 {
                     "<pageSetUpPr fitToPage=\"1\"/>", "<printOptions horizontalCentered=\"1\" verticalCentered=\"1\" headings=\"1\" gridLines=\"1\"/><pageMargins left=\"0.787402\" right=\"0.590551\" top=\"0.787402\" bottom=\"0.393701\" header=\"0.393701\"",
                     "<pageSetup paperSize=\"9\" firstPageNumber=\"3\" fitToWidth=\"1\" fitToHeight=\"0\" orientation=\"landscape\" useFirstPageNumber=\"1\"/>", "<oddHeader>&amp;LA &amp;&amp; B&amp;C&amp;\"-,Bold\"&amp;12Raport\n&amp;\"-,Regular\"&amp;10wiersz 2&amp;R&amp;D, &amp;T</oddHeader></headerFooter>",
                     "<rowBreaks count=\"1\" manualBreakCount=\"1\"><brk id=\"2\" max=\"16383\" man=\"1\"/></rowBreaks><colBreaks count=\"1\" manualBreakCount=\"1\"><brk id=\"3\" max=\"1048575\" man=\"1\"/></colBreaks>",
                 }) Assert.Contains(part, xml);
        var book = package.ReadText("xl/workbook.xml");
        Assert.Contains("<definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\">Druk!$A$1:$D$4,Druk!$F$1:$G$2</definedName>", book);
        Assert.Contains("<definedName name=\"_xlnm.Print_Titles\" localSheetId=\"0\">Druk!$A:$A,Druk!$1:$1</definedName>", book);
    }

    /// <summary>Excel writes headers that are on and empty: they keep their room. LibreOffice switches them off.</summary>
    [Theory]
    [InlineData("<style:header/>", "0.75", "0.3")]
    [InlineData("<style:header style:display=\"false\"/>", "0.3", "0.3")]
    public void An_empty_header_keeps_its_room(string header, string top, string edge)
    {
        var layout = "<office:automatic-styles><style:page-layout style:name=\"pm1\"><style:page-layout-properties fo:margin-top=\"0.3in\" fo:margin-bottom=\"1in\" fo:margin-left=\"0.7in\" fo:margin-right=\"0.7in\"/><style:header-style><style:header-footer-properties fo:min-height=\"0.45in\" fo:margin-bottom=\"0in\"/></style:header-style></style:page-layout></office:automatic-styles>"
            + $"<office:master-styles><style:master-page style:name=\"Default\" style:page-layout-name=\"pm1\">{header}</style:master-page></office:master-styles>";
        using var package = OfficePackage.Open(SheetCorpusTests.Convert(LibreSheets.Build(LibreSheets.Table("A", LibreSheets.Row(LibreSheets.N("1")), 1), layout: layout).ToBytes()).Bytes);
        Assert.Contains($"top=\"{top}\" bottom=\"1\" header=\"{edge}\"", package.ReadText("xl/worksheets/sheet1.xml"));
    }

    [Fact]
    public void Pivot_tables()
    {
        using var package = Package("lo-14-pivot");
        using var w = SheetCorpus.Open(package);
        w.Sheets[1].EnsureLoaded();
        var t = Assert.Single(w.PivotTables).Table;
        Assert.Equal(("DataPilot1", 0, 1), (t.Name, t.RowFields[0], t.ColumnFields[0]));
        Assert.Equal(["Południe", "Północ", "Wschód-"], ((IEnumerable<PivotItem>)t.Fields[0].Items).Select(i => t.ItemText(0, i.Item) + (i.Hidden ? "-" : "")));
        Assert.Equal("A3:D7", w.Sheets[1].Pivots[0].Range.ToString());
        Assert.Equal(60, w.Sheets[1].Value(6, 3).Number);
        Assert.Equal("Sum of Kwota", w.Sheets[1].Value(2, 0).Text);
    }

    [Fact]
    public void Sparklines()
    {
        using var w = SheetCorpus.Open(Package("lo-15-sparklines"));
        var g = Assert.Single(First(w).Sparklines);
        Assert.Equal(2, g.Items.Count);
    }

    [Fact]
    public void Protection_and_the_years_since_1904()
    {
        using var package = Package("lo-16-protected");
        Assert.Contains("<sheetProtection algorithmName=\"SHA-1\" hashValue=\"W6ph5Mm5Pz8GgiULbPgzG37mj9g=\" spinCount=\"0\" sheet=\"1\" objects=\"1\" scenarios=\"1\" insertRows=\"0\"/>", package.ReadText("xl/worksheets/sheet1.xml"));
        var book = package.ReadText("xl/workbook.xml");
        Assert.Contains("date1904=\"1\"", book);
        Assert.Contains("iterate=\"1\" iterateCount=\"50\" iterateDelta=\"0.01\"", book);
        using var w = SheetCorpus.Open(package);
        Assert.False(First(w).Style(0, 1).Locked);
    }

    // ───────────── other shells ─────────────

    [Fact]
    public void Flat_files_templates_and_other_encodings_say_the_same()
    {
        var file = LibreSheets.Values();
        var expected = OfficePackage.Open(SheetCorpusTests.Convert(file.ToBytes()).Bytes).ReadText("xl/worksheets/sheet1.xml");
        var flat = file.ToFlat();
        var text = Encoding.UTF8.GetString(flat);
        foreach (var bytes in new[] { flat, [0xEF, 0xBB, 0xBF, .. flat], [0xFF, 0xFE, .. Encoding.Unicode.GetBytes(text.Replace("UTF-8", "UTF-16"))],
                     // prefixes nobody uses
                     Encoding.UTF8.GetBytes(text.Replace("xmlns:table=", "xmlns:t=").Replace("<table:", "<t:").Replace("</table:", "</t:").Replace(" table:", " t:")) })
            Assert.Equal(expected, OfficePackage.Open(SheetCorpusTests.Convert(bytes, ForeignFormat.Fods).Bytes).ReadText("xl/worksheets/sheet1.xml"));
    }

    [Fact]
    public void Files_are_written_for_Excel_to_read()
    {
        // the same files as a reference of what Excel makes of them
        if (SheetCorpus.Root is not { } root || !Directory.Exists(Path.Combine(root, "odf"))) return;
        var folder = Directory.CreateDirectory(Path.Combine(root, "odf-libre")).FullName;
        foreach (var (name, make) in LibreSheets.All)
            if (!File.Exists(Path.Combine(folder, name + ".ods"))) File.WriteAllBytes(Path.Combine(folder, name + ".ods"), make().ToBytes());
    }

    // ───────────── damaged and hostile ─────────────

    [Fact]
    public void A_small_file_cannot_ask_for_terabytes()
    {
        string Bomb(string rows) => $"<table:table table:name=\"A\"><table:table-column table:number-columns-repeated=\"2000000000\"/>{rows}</table:table>";
        var all = $"<table:table-row table:number-rows-repeated=\"1048576\"><table:table-cell table:number-columns-repeated=\"16384\" office:value-type=\"float\" office:value=\"1\"/></table:table-row>";
        Assert.ThrowsAny<InvalidDataException>(() => SheetCorpusTests.Convert(LibreSheets.Build(Bomb(all)).ToBytes()));
        // blank ones cost nothing
        var blank = string.Concat(Enumerable.Repeat("<table:table-row table:number-rows-repeated=\"2147483647\"><table:table-cell table:number-columns-repeated=\"2147483647\"/></table:table-row>", 50));
        SheetCorpusTests.Convert(LibreSheets.Build(Bomb(blank)).ToBytes());
        SheetCorpusTests.Convert(LibreSheets.Build(Bomb("<table:table-row><table:table-cell table:number-columns-spanned=\"2147483647\" table:number-rows-spanned=\"-5\" table:number-matrix-columns-spanned=\"-1\" table:formula=\"of:=1\"/></table:table-row>")).ToBytes());
        var deep = "of:=" + new string('(', 30000) + "1" + new string(')', 30000);
        Assert.Contains(SheetCorpusTests.Convert(LibreSheets.Build(LibreSheets.Table("A", LibreSheets.Row(LibreSheets.N("1", formula: deep)), 1)).ToBytes()).Losses, static l => l.Kind == LossKind.Formulas);
    }

    private static readonly int Rounds = int.TryParse(Environment.GetEnvironmentVariable("DAMAGE_ROUNDS"), out var n) ? n : 40;

    [Fact]
    public void Damaged_files_end_in_a_workbook_or_a_word_about_it()
    {
        var random = new Random(83);
        foreach (var (name, make) in LibreSheets.All)
        {
            var text = make().ToFlat();
            for (var i = 0; i < Rounds; i++)
            {
                var bytes = (byte[])text.Clone();
                for (var k = 0; k <= random.Next(6); k++)
                {
                    var at = random.Next(200, bytes.Length);
                    switch (random.Next(4))
                    {
                        case 0: bytes[at] = (byte)random.Next(32, 127); break;
                        case 1: Array.Resize(ref bytes, at); break;
                        case 2: bytes = [.. bytes[..at], .. bytes[random.Next(200, bytes.Length)..]]; break;
                        default: bytes.AsSpan(at, Math.Min(40, bytes.Length - at)).CopyTo(bytes.AsSpan(random.Next(200, Math.Max(201, bytes.Length - 40)))); break;
                    }
                    if (bytes.Length < 400) break;
                }
                try
                {
                    using var w = SheetCorpus.Open(OfficePackage.Open(SheetCorpusTests.Convert(bytes, ForeignFormat.Fods).Bytes));
                    foreach (var s in w.Sheets) s.EnsureLoaded();
                }
                catch (Exception e) when (e is ForeignException or InvalidDataException) { }
                catch (Exception e)
                {
                    File.WriteAllBytes(SheetCorpus.Output($"{name}-{i}.fods"), bytes);
                    Assert.Fail($"{name} {i}: {e}");
                }
            }
        }
    }
}
