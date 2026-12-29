using System.Text;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Tests.Grid;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Pdf;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.Printing;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Office.Tests.Printing;

/// <summary>How sheets are divided into pages, what is on them, and what the print view says about it. Everything is made here: no files.</summary>
public sealed class SheetPrintTests
{
    private static CellRange R(string s) => CellRange.Parse(s)!.Value;

    /// <summary>A sheet with a header row and rows of numbers.</summary>
    private static Workbook Book(int rows, int columns, SheetCulture? culture = null)
    {
        var book = Workbook.New(culture ?? SheetCulture.Polish);
        var values = new CellValue[rows, columns];
        for (var r = 0; r < rows; r++)
        for (var c = 0; c < columns; c++) values[r, c] = r == 0 ? CellValue.Of("K" + (c + 1)) : CellValue.Of(r * 10 + c);
        book.Editor.SetValues(book.Active, new CellRef(0, 0), values);
        return book;
    }

    private static PrintPlan Plan(Workbook book, Func<PrintSetup, PrintSetup>? change = null, params CellRange[] only)
    {
        var setup = PrintSetup.Of(book.Active);
        return new PrintPlan(new PrintSource(book.Active), change?.Invoke(setup) ?? setup, only);
    }

    private static PrintSetup P(PrintSetup s, Func<PageSetup, PageSetup> change) => s with { Page = change(s.Page) };

    private static PrintFinding? Finding(PrintPlan plan, PrintProblem problem) => plan.Findings.FirstOrDefault(f => f.Problem == problem);

    /// <summary>The words of every page, read back from the PDF.</summary>
    private static List<string> Texts(Workbook book, SheetPrintOptions? options = null)
    {
        var texts = new List<string>();
        PdfCheck.Sta(() =>
        {
            Directory.CreateDirectory(PdfCheck.Folder);
            var path = Path.Combine(PdfCheck.Folder, $"sheet-{Guid.NewGuid():N}.pdf");
            var pages = SheetPrinting.Pages(book, options);
            PdfWriter.Write(pages, path);
            var doc = PdfDocumentHandle.OpenAsync(path).GetAwaiter().GetResult();
            for (var i = 0; i < pages.Count; i++) texts.Add(string.Join(' ', doc.GetPageTextAsync(i).GetAwaiter().GetResult().Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)));
            doc.DisposeAsync().AsTask().GetAwaiter().GetResult();
            File.Delete(path);
        });
        return texts;
    }

    // ───────────── pages ─────────────

    /// <summary>A table heading of two rows: blocks with other merged blocks above and to the left are printed too.</summary>
    [Fact]
    public void MergedHeadingsArePrintedWhole()
    {
        using var book = Workbook.New(SheetCulture.Polish);
        foreach (var (range, text) in new[] { ("A1:A3", "Kod"), ("B1:C1", "Przedmiot"), ("B2:B3", "Nazwa"), ("C2:C3", "Kurs"), ("D1:F1", "Wymiar"), ("D2:D3", "Razem"), ("E2:F2", "Semestr"), ("E3", "W"), ("F3", "L") })
        {
            var r = R(range);
            book.Editor.SetValue(book.Active, r.Top, r.Left, CellValue.Of(text));
            if (!r.IsSingle) book.Editor.Merge(book.Active, r);
        }
        Assert.Equal(["Kod", "Kurs", "L", "Nazwa", "Przedmiot", "Razem", "Semestr", "W", "Wymiar"], Assert.Single(Texts(book)).Split(' ').Order(StringComparer.Ordinal));
    }

    [Fact]
    public void RowsAndColumnsFallOnPagesAsInExcel()
    {
        // Excel prints Calibri 11 with rows of 14.52 pt and default columns of 51.6 pt: 50 rows and 9 columns on an A4 page
        using var book = Book(101, 10);
        var plan = Plan(book);
        var area = Assert.Single(plan.Areas);
        Assert.Equal([(0, 8), (9, 9)], area.Columns.Select(p => (p.First, p.Last)));
        Assert.Equal([(0, 49), (50, 99), (100, 100)], area.Rows.Select(p => (p.First, p.Last)));
        Assert.Equal(6, plan.PageCount);
        // down first, then over
        Assert.Equal(R("A51:I100"), plan.CellsOf(1));
        Assert.Equal(R("J1:J50"), plan.CellsOf(3));
        Assert.Equal(R("J1:J50"), Plan(book, s => P(s, p => p with { OverThenDown = true })).CellsOf(1));
        Assert.Equal(9, plan.Paper);
    }

    [Fact]
    public void ThePaperOfTheCountryIsUsedWhenNoneIsSet()
    {
        using var book = Book(3, 3, SheetCulture.English);
        Assert.Equal(1, Plan(book).Paper);
        Assert.Equal(8, Plan(book, s => P(s, p => p with { Paper = 8 })).Paper);
        Assert.Equal(612, SheetPrinting.Pages(book)[0].Width, 0.1);
    }

    [Fact]
    public void BreaksByHandStartPagesAndAreIgnoredWhenPagesAreFitted()
    {
        using var book = Book(40, 4);
        var plan = Plan(book, s => P(s, p => p with { RowBreaks = new[] { 10, 20 }, ColumnBreaks = new[] { 2 } }));
        Assert.Equal([(0, 9, false), (10, 19, true), (20, 39, true)], plan.Areas[0].Rows.Select(p => (p.First, p.Last, p.ByHand)));
        Assert.Equal([(0, 1, false), (2, 3, true)], plan.Areas[0].Columns.Select(p => (p.First, p.Last, p.ByHand)));
        Assert.Equal(1, new PrintPlan(new PrintSource(book.Active), plan.Setup.OnOnePage()).PageCount);
    }

    [Fact]
    public void FittingFindsTheLargestScaleThatIsEnough()
    {
        using var book = Book(200, 14);
        var wide = Plan(book, s => s.FitWidth());
        Assert.Single(wide.Areas[0].Columns);
        Assert.InRange(wide.Percent, 60, 70);
        var next = new PrintPlan(new PrintSource(book.Active), wide.Setup.Scaled(wide.Percent + 1));
        Assert.Equal(2, next.Areas[0].Columns.Count);
        var one = Plan(book, s => s.OnOnePage());
        Assert.Equal(1, one.PageCount);
        Assert.True(one.Percent < wide.Percent);
        // small sheets are never blown up
        using var small = Book(3, 3);
        Assert.Equal(100, Plan(small, s => s.OnOnePage()).Percent);
    }

    [Fact]
    public void PrintAreasStartPagesAndTitlesComeBack()
    {
        using var book = Book(120, 5);
        book.Editor.SetPrintArea(book.Active, new[] { R("A1:B120"), R("D1:E5") });
        book.Editor.SetPrintTitles(book.Active, (0, 0), null);
        var plan = Plan(book);
        Assert.Equal([R("A1:B120"), R("D1:E5")], plan.Areas.Select(a => a.Range));
        Assert.Equal(3 + 1, plan.PageCount);
        // the repeated row takes a row's room
        Assert.Equal([(0, 49), (50, 98), (99, 119)], plan.Areas[0].Rows.Select(p => (p.First, p.Last)));
        var texts = Texts(book);
        Assert.StartsWith("K1 K2 500 501", texts[1]);
        Assert.DoesNotContain("K3", string.Join(' ', texts));
        Assert.StartsWith("K4 K5", texts[3]);
    }

    [Fact]
    public void ALineTallerThanAPageGoesOnOnTheNext()
    {
        using var book = Book(2, 2);
        book.Editor.SetColumnPixels(book.Active, 1, 1, 1500);
        var plan = Plan(book);
        Assert.True(plan.PageCount is 3 or 4, plan.PageCount.ToString());
        Assert.All(plan.Areas[0].Columns.Skip(1), p => Assert.Equal((1, 1), (p.First, p.Last)));
    }

    [Fact]
    public void HiddenAndLeftOutOnesAreNotPrinted()
    {
        using var book = Book(5, 4);
        book.Editor.SetColumnsHidden(book.Active, 1, 1, true);
        Assert.StartsWith("K1 K3 K4", Texts(book)[0]);
        var setup = PrintSetup.Of(book.Active).Skip(true, new Band(2, 2), true).Skip(false, new Band(1, 3), true);
        Assert.Equal("K1 K4 40 43", Texts(book, new SheetPrintOptions { Setups = _ => setup })[0]);
        Assert.Equal("K1 K2 K4 40 41 43", Texts(book, new SheetPrintOptions { Setups = _ => setup with { ShowsHidden = true } })[0]);
    }

    [Fact]
    public void TextRunningOverIsPrintedAndBlankPagesAtTheEndAreNot()
    {
        using var book = Workbook.New(SheetCulture.Polish);
        var s = book.Active;
        book.Editor.SetValue(s, 0, 8, CellValue.Of(new string('x', 60)));
        book.Editor.SetValue(s, 60, 0, CellValue.Of(1));
        var plan = Plan(book);
        // two pages down for column A, one page over for the rest of the text; the page below that one is blank
        Assert.Equal(3, plan.PageCount);
        Assert.Equal(PrintProblem.TextRunsOver, plan.Findings[0].Problem);
        Assert.Equal(-1, plan.Areas[0].PageAt(1, 1));
    }

    [Fact]
    public void HeadersKnowTheirCodes()
    {
        using var book = Book(60, 2);
        book.Editor.SetPageSetup(book.Active, book.Active.Page with
        {
            OddHeader = "&L&\"Arial,Pogrubiony\"&14Lista&C&A&R&D", OddFooter = "&LStrona &P z &N&C&F&R&P+10 && &T", FirstFooter = "&Cpierwsza", DifferentFirst = true, FirstHeader = "", FirstPage = 7,
        });
        var texts = Texts(book, new SheetPrintOptions { FileName = "plik.xlsx", Now = new DateTime(2026, 12, 23, 9, 5, 0) });
        Assert.Contains("pierwsza", texts[0]);
        Assert.DoesNotContain("Lista", texts[0]);
        Assert.Contains("Lista", texts[1]);
        Assert.Contains("Arkusz1", texts[1]);
        Assert.Contains("23.12.2026", texts[1]);
        Assert.Contains("Strona 8 z 2", texts[1]);
        Assert.Contains("plik.xlsx", texts[1]);
        Assert.Contains("18 & 9:05", texts[1]);
    }

    [Fact]
    public void ErrorsGridAndHeadingsAsSet()
    {
        using var book = Book(3, 2);
        book.Editor.SetFormula(book.Active, 1, 1, "1/0");
        Assert.Contains("#DZIEL/0!", Texts(book)[0]);
        foreach (var (errors, shown) in new[] { (PrintedErrors.Dash, "--"), (PrintedErrors.NA, "#N/D"), (PrintedErrors.Blank, "K1 K2 10 20 21") })
            Assert.Contains(shown, Texts(book, new SheetPrintOptions { Setups = s => P(PrintSetup.Of(s), p => p with { Errors = errors }) })[0]);
        Assert.StartsWith("A B 1 2 3 K1 K2 10", Texts(book, new SheetPrintOptions { Setups = s => P(PrintSetup.Of(s), p => p with { Headings = true, GridLines = true }) })[0]);
    }

    [Fact]
    public void AnIndentIsThreeSpacesInPrinterDots()
    {
        // Excel's PDFs: Calibri 11 stands 63 dots (7.56 pt) further in for every step; on the screen it is 9 pixels (6.75 pt)
        var calibri = new CellFont { Name = "Calibri", Size = 11 };
        Assert.Equal(9, CellMetrics.IndentStep(calibri));
        Assert.Equal(63, CellMetrics.PrintedIndentStep(calibri, 600.0 / 96));
    }

    [Fact]
    public void PivotTablesArePrintedWithTheirStyle()
    {
        using var book = Book(4, 2);
        var s = book.Active;
        Assert.True(new SheetContent(s, 1).Look(0, 0)!.Style.Fill.IsNone);
        s.Pivots = new[] { new PivotArea("P", R("A1:B4")) { Layout = new PivotLayout { StyleName = "PivotStyleMedium2", ColumnHeaders = true, HeaderRows = 1, LabelColumns = 1, Rows = new PivotLookLine[3], Columns = new PivotLookLine[1] } } };
        var content = new SheetContent(s, 1);
        Assert.False(content.Look(0, 0)!.Style.Fill.IsNone);
        Assert.Equal(SheetColor.Theme(0), content.Look(0, 1)!.Style.Font.Color); // the heading of this style is white on the accent color, not bold
    }

    [Fact]
    public void ScreenMarksStayOnTheScreen() => PdfCheck.Sta(() =>
    {
        using var book = Book(4, 2);
        byte[] Draw() => PdfCheck.Pixels(PdfCheck.Draw(SheetPrinting.Pages(book)[0])).Data;
        var plain = Draw();
        book.Editor.SetNote(book.Active, new CellRef(1, 1), "note");
        book.Editor.ToggleFilter(book.Active, R("A1:B4"));
        Assert.Equal(plain, Draw());
    });

    [Fact]
    public void AllSheetsLinksAndOutline()
    {
        using var book = Book(60, 2);
        var second = book.Editor.AddSheet(1, "Drugi");
        book.Editor.SetValue(second, 0, 0, CellValue.Of("tekst"));
        book.Editor.SetHyperlink(second, new Hyperlink(R("A1")) { Location = "Arkusz1!A55" });
        book.Editor.SetHyperlink(book.Sheets[0], new Hyperlink(R("B2")) { Target = "https://example.org/" });
        var pages = SheetPrinting.Pages(book, new SheetPrintOptions { What = PrintWhat.Workbook });
        Assert.Equal(3, pages.Count);
        Assert.Equal(["Arkusz1", "Drugi"], pages.SelectMany(p => p.Bookmarks).Select(b => b.Title));
        Assert.Equal("https://example.org/", Assert.Single(pages[0].Links).Url);
        var link = Assert.Single(pages[2].Links);
        Assert.Equal(1, link.TargetPage);
        Assert.InRange(link.TargetTop, 54 + 4 * 14.5, 54 + 4 * 14.6 + 2);
        Assert.Equal(["1", "2", "3"], pages.Select(p => p.Label));
    }

    [Fact]
    public void AnEmptySheetHasNoPages()
    {
        using var book = Workbook.New(SheetCulture.Polish);
        Assert.Empty(SheetPrinting.Pages(book));
        Assert.Equal("Nie ma nic do wydrukowania", PrintWords.Summary(Plan(book), PrintLabels.Polish));
    }

    // ───────────── findings ─────────────

    [Fact]
    public void AColumnAloneOnAPage()
    {
        using var book = Book(30, 10);
        var plan = Plan(book);
        var f = Finding(plan, PrintProblem.LonelyColumns)!;
        Assert.Equal(new Band(9, 9), f.Items);
        var note = PrintWords.Note(f, PrintLabels.Polish, _ => { });
        Assert.Equal(("Kolumna J trafia na osobną kartkę", "Zmieść szerokość"), (note.Title, note.Button));
        var after = new PrintPlan(new PrintSource(book.Active), f.Fix);
        Assert.Equal((1, f.FixedPages), (after.PageCount, after.PageCount));
        Assert.Empty(after.Findings);
    }

    [Fact]
    public void AFewRowsAloneOnAPage()
    {
        using var book = Book(52, 3);
        var f = Finding(Plan(book), PrintProblem.LonelyRows)!;
        Assert.Equal(new Band(50, 51), f.Items);
        Assert.Equal("Ostatnie 2 wiersze trafiają na osobną stronę", PrintWords.Note(f, PrintLabels.Polish, _ => { }).Title);
        Assert.Equal(1, new PrintPlan(new PrintSource(book.Active), f.Fix).PageCount);
    }

    [Fact]
    public void EmptyPagesAndWhatMakesThem()
    {
        using var book = Book(20, 3);
        var s = book.Active;
        var e = book.Editor;
        e.SetValue(s, 299, 1, CellValue.Of(" "));
        var f = Finding(Plan(book), PrintProblem.EmptyPages)!;
        Assert.Equal((5, EmptyCause.Spaces, R("B300")), (f.Count, f.Cause, f.Cells!.Value));
        Assert.Equal(1, f.FixedPages);
        Assert.Equal([R("A1:C20")], f.Fix.Areas);
        Assert.Equal(("5 stron będzie pustych", "W komórce B300 są same spacje."), PrintWords.Note(f, PrintLabels.Polish, _ => { }) is var n ? (n.Title, n.Detail) : default);

        e.SetValue(s, 299, 1, CellValue.Of(5));
        f = Finding(Plan(book), PrintProblem.EmptyPages)!;
        Assert.Equal((4, EmptyCause.Value), (f.Count, f.Cause));

        e.SetValue(s, 299, 1, default);
        e.SetBorders(s, new[] { R("A21:C300") }, BorderEdges.All, new BorderLine(LineKind.Thin, SheetColor.Auto));
        f = Finding(Plan(book), PrintProblem.EmptyPages)!;
        Assert.Equal(EmptyCause.Format, f.Cause);
        Assert.Contains("obramowanie", PrintWords.Note(f, PrintLabels.Polish, _ => { }).Detail);
    }

    [Fact]
    public void LettersTooSmallToRead()
    {
        using var book = Book(20, 26);
        var f = Finding(Plan(book, s => s.OnOnePage()), PrintProblem.SmallText)!;
        Assert.True(f.Size < 4, f.Size.ToString());
        Assert.True(f.Turns && f.Fix.Page.Landscape && f.FixedSize > f.Size);
        Assert.Null(Finding(Plan(book), PrintProblem.SmallText));
    }

    [Fact]
    public void AHeaderThatIsNotRepeated()
    {
        using var book = Book(120, 3);
        var f = Finding(Plan(book), PrintProblem.HeaderNotRepeated)!;
        Assert.Equal((new Band(0, 0), 3), (f.Items, f.Count));
        Assert.Null(Finding(new PrintPlan(new PrintSource(book.Active), f.Fix), PrintProblem.HeaderNotRepeated));
        // numbers without a header: nothing to say
        book.Editor.SetValues(book.Active, default, new[,] { { CellValue.Of(1), CellValue.Of(2), CellValue.Of(3) } });
        Assert.Null(Finding(Plan(book), PrintProblem.HeaderNotRepeated));
        book.Editor.Freeze(book.Active, 2, 0);
        Assert.Equal(new Band(0, 1), Finding(Plan(book), PrintProblem.HeaderNotRepeated)!.Items);
    }

    [Fact]
    public void APrintAreaThatCutsDataAndHiddenRows()
    {
        using var book = Book(30, 4);
        book.Editor.SetPrintArea(book.Active, new[] { R("A1:D20") });
        var f = Finding(Plan(book), PrintProblem.AreaCutsData)!;
        Assert.Equal((R("A21:D30"), R("A1:D30")), (f.Cells!.Value, f.Fix.Areas[0]));
        using var wide = Book(42, 200);
        for (var c = 0; c < 200; c++) wide.Editor.SetValue(wide.Active, 40, c, default); // an empty row at the edge does not hide it
        wide.Editor.SetPrintArea(wide.Active, new[] { R("A1:L41") });
        Assert.Equal(new CellRange(0, 0, 40, 199), Finding(Plan(wide), PrintProblem.AreaCutsData)!.Fix.Areas[0]);
        book.Editor.SetRowsHidden(book.Active, 4, 6, true);
        book.Editor.SetColumnsHidden(book.Active, 1, 1, true);
        f = Finding(Plan(book), PrintProblem.HiddenLeftOut)!;
        Assert.Equal((3, 1), (f.Count, f.Columns));
        Assert.Equal("Ukryte na arkuszu: 3 wiersze i 1 kolumna.", PrintWords.Note(f, PrintLabels.Polish, _ => { }).Detail);
    }

    [Fact]
    public void TheSentence()
    {
        using var book = Book(48, 8);
        Assert.Equal("A1:H48, 1 strona, A4 pionowo", PrintWords.Summary(Plan(book), PrintLabels.Polish));
        Assert.Equal("A1:H48, 2 pages, A4 landscape, without 1 column", PrintWords.Summary(Plan(book, s => P(s, p => p with { Landscape = true }).Toggle(true, 2)), PrintLabels.English));
        Assert.Equal("A1:H48, 1 strona, A4 pionowo, skala 80%", PrintWords.Summary(Plan(book, s => s.Scaled(80)), PrintLabels.Polish));
    }

    [Fact]
    public void AllTextsAreThereInBothLanguages()
    {
        foreach (var (key, (pl, en)) in PrintTexts.All)
        {
            Assert.False(string.IsNullOrWhiteSpace(pl) || string.IsNullOrWhiteSpace(en), key);
            for (var i = 0; i < 3; i++) Assert.True(pl.Contains($"{{{i}}}") == en.Contains($"{{{i}}}"), key);
        }
        Assert.Equal(["1 strona", "2 strony", "5 stron", "12 stron", "22 strony", "101 stron"], new[] { 1, 2, 5, 12, 22, 101 }.Select(n => PrintLabels.Polish.Count("pages", n)));
    }

    // ───────────── settings ─────────────

    [Fact]
    public void SettingsAreSavedAsOneStepAndReadBackFromTheFile()
    {
        using var book = Book(20, 4);
        var s = book.Active;
        var before = PrintSetup.Of(s);
        var setup = (before with { Areas = new[] { R("A1:C20") }, TitleRows = new Band(0, 1) }).FitWidth().Skip(true, new Band(1, 1), true);
        setup = P(setup, p => p with { Landscape = true, Errors = PrintedErrors.Dash, HeaderScales = false, RowBreaks = new[] { 5 } });
        Assert.True(setup.Save(s));
        Assert.False(setup.Save(s)); // nothing new
        Assert.True((setup with { Page = setup.Page with { Paper = 9 } }).SavesLike(PrintSetup.Of(s)));
        var file = new MemoryStream();
        book.SaveTo(file);
        using var again = Workbook.Open(BetterNotepad.Office.Package.OfficePackage.Open(file.ToArray()), SheetCulture.Polish);
        again.LoadAllAsync().GetAwaiter().GetResult();
        var read = PrintSetup.Of(again.Active);
        Assert.Equal(setup.Page with { Paper = 9 }, read.Page);
        Assert.Equal((setup.Areas, setup.TitleRows), (read.Areas, read.TitleRows));
        Assert.Empty(read.SkippedColumns);
        book.Editor.Undo();
        Assert.True(PrintSetup.Of(s).SavesLike(before));
    }

    [Fact]
    public void LeavingOutAndTakingBack()
    {
        var s = new PrintSetup().Skip(true, new Band(2, 5), true).Toggle(true, 3).Skip(true, new Band(6, 6), true);
        Assert.Equal([new Band(2, 2), new Band(4, 6)], s.SkippedColumns);
        Assert.Equal([new Band(2, 6)], s.Toggle(true, 3).SkippedColumns);
    }

    // ───────────── the print view ─────────────

    /// <summary>The frame of the print is blue in every theme, also where "info" is orange, and can be seen on white and on dark paper.</summary>
    [Theory]
    [InlineData("#60A5FA")]
    [InlineData("#93C5FD")]
    [InlineData("#2563EB")]
    [InlineData("#7ADDE6")]
    [InlineData("#FDBA74")]
    public void The_frame_is_blue_in_every_theme(string info) => GridHarness.OnUi(() =>
    {
        var look = new System.Windows.Controls.Border();
        look.Resources["Brush.Info"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString(info));
        BetterNotepad.Office.Wpf.Controls.Skin.Follow(look);
        var skin = BetterNotepad.Office.Wpf.Controls.Skin.Of(look);
        foreach (var (dark, paper) in new[] { (false, Colors.White), (true, Color.FromRgb(0x17, 0x12, 0x0F)) })
        {
            var c = PrintOverlay.Blue(skin, dark);
            Assert.True(c.B > c.R + 30, $"{info}: {c}");
            Assert.True(BetterNotepad.Office.Wpf.Controls.TextLook.Contrast(c, paper) >= 3, $"{info}: {c} on {paper}");
        }
    });

    private static void View(Workbook book, Action<ViewHarness, SheetPrintSession, FakePrinters> test) => GridHarness.OnUi(() =>
    {
        PagePainter.Immediate = true;
        using var h = new ViewHarness(book);
        var printers = new FakePrinters();
        using var session = new SheetPrintSession(h.View, printers, PrintLabels.Polish, "test.xlsx");
        GridHarness.Arrange(session.Panel, PrintPanel.PanelWidth, 800);
        _session = session;
        Wait(h);
        test(h, session, printers);
    });

    [ThreadStatic] private static SheetPrintSession? _session;

    private static void Wait(ViewHarness h)
    {
        GridHarness.Pump();
        for (var i = 0; i < 2000 && !_session!.Model.IsSettled; i++)
        {
            Thread.Sleep(5);
            GridHarness.Pump();
        }
        GridHarness.Draw(h.View, 1000, 640); // the overlay remembers where its lines are drawn
    }

    private static OverlayPoint At(ViewHarness h, string cell, double dx = 0.5, double dy = 0.5, OverlayPlace place = OverlayPlace.Cells)
    {
        var c = R(cell);
        var o = ((PrintOverlay)h.View.Overlay!).Panes[0];
        double x = o.X(c.Left), y = o.Y(c.Top);
        return new OverlayPoint(place == OverlayPlace.ColumnHeading ? new Point(x + 5, 5) : new Point(x + dx * (o.X(c.Left + 1) - x), y + dy * (o.Y(c.Top + 1) - y)), place, c.Top, c.Left);
    }

    [Fact]
    public void DraggingAPageLineSetsABreakOrMakesThePrintSmaller() => View(Book(60, 12), (h, s, _) =>
    {
        var o = (PrintOverlay)h.View.Overlay!;
        // the page line stands before J: pulled to before G it becomes a break set by hand
        Assert.True(o.Down(At(h, "J5", 0), MouseButton.Left, ModifierKeys.None));
        o.Move(At(h, "G5", 0.1));
        o.Up(At(h, "G5", 0.1));
        Assert.Equal([6], s.Model.Setup.Page.ColumnBreaks);
        Assert.Equal(100, s.Model.Plan!.Percent);
        Wait(h);
        // pushed out to behind K: everything up to there goes on the first page
        o.Down(At(h, "G5", 0), MouseButton.Left, ModifierKeys.None);
        o.Move(At(h, "L5", 0.1));
        o.Up(At(h, "L5", 0.1));
        Assert.Equal((0, 10), s.Model.Plan!.Areas[0].Columns[0] is var p ? (p.First, p.Last) : default);
        Assert.InRange(s.Model.Plan.Percent, 80, 90);
        Wait(h);
        // a double click takes the break away
        o.Down(At(h, "L5", 0), MouseButton.Left, ModifierKeys.None);
        o.Up(At(h, "L5", 0));
        o.Down(At(h, "L5", 0), MouseButton.Left, ModifierKeys.None);
        Assert.Empty(s.Model.Setup.Page.ColumnBreaks);
    });

    [Fact]
    public void DraggingAnEdgeSetsThePrintArea() => View(Book(20, 6), (h, s, _) =>
    {
        var o = (PrintOverlay)h.View.Overlay!;
        o.Down(At(h, "G5", 0), MouseButton.Left, ModifierKeys.None);
        o.Move(At(h, "E5", 0.1));
        o.Up(At(h, "E5", 0.1));
        Assert.Equal([R("A1:D20")], s.Model.Setup.Areas);
        Assert.Empty(PrintSetup.Of(h.Sheet).Areas); // the workbook does not know yet
        s.Model.Keep();
        Assert.Equal([R("A1:D20")], PrintSetup.Of(h.Sheet).Areas);
    });

    [Fact]
    public void HeadingsLeaveColumnsOutOfThePrintOnly()
    {
        var book = Book(20, 6);
        View(book, (h, s, _) =>
        {
            var o = (PrintOverlay)h.View.Overlay!;
            o.Down(At(h, "B1", place: OverlayPlace.ColumnHeading), MouseButton.Left, ModifierKeys.None);
            o.Move(At(h, "D1", place: OverlayPlace.ColumnHeading));
            o.Up(At(h, "D1", place: OverlayPlace.ColumnHeading));
            Assert.Equal([new Band(1, 3)], s.Model.Setup.SkippedColumns);
            Assert.EndsWith("bez 3 kolumn", s.Model.Summary);
            s.Model.Keep();
            Assert.False(h.Book.Editor.CanUndo && PrintSetup.Of(h.Sheet).SkippedColumns.Count > 0);
        });
    }

    [Fact]
    public void ThePanelPrintsWhatItShows() => View(Book(100, 12), (h, s, printers) =>
    {
        Assert.Equal("A1:L100, 4 strony, A4 pionowo", s.Model.Summary);
        var note = Assert.Single(s.Model.Notes, n => n.Title.StartsWith("Kolumny J–L"));
        note.Fix!();
        Wait(h);
        Assert.Equal(2, s.Model.Pages.Count);
        s.Model.Job = s.Model.Job with { Copies = 2, Pages = [1] };
        s.Panel.PrintAsync().GetAwaiter().GetResult();
        var (pages, job) = Assert.Single(printers.Printed);
        Assert.Equal((1, 2, "test.xlsx"), (pages, job.Copies, job.Name));
        // the settings are in the workbook now, as one step
        Assert.Equal((true, 1, 0), h.Sheet.Page is var p ? (p.FitToPage, p.FitWidth, p.FitHeight) : default);
        h.Book.Editor.Undo();
        Assert.False(h.Sheet.Page.FitToPage);
    });

    [Fact]
    public void PrintingCanBeCancelledAtOnce() => View(Book(5000, 6), (_, s, printers) =>
    {
        printers.OnPage = i =>
        {
            if (i == 3) s.Panel.Cancel();
        };
        s.Panel.PrintAsync().GetAwaiter().GetResult();
        Assert.Empty(printers.Printed);
        Assert.False(s.Panel.IsBusy);
    });

    [Fact]
    public void TheOtherSheetHasItsOwnSettings()
    {
        var book = Book(20, 3);
        var second = book.Editor.AddSheet(1, "Drugi");
        book.Editor.SetValue(second, 0, 0, CellValue.Of(1));
        View(book, (h, s, _) =>
        {
            s.Model.Setup = s.Model.Setup.FitWidth();
            var first = s.Model.Sheet;
            h.View.ShowSheet(first == second ? book.Sheets[0] : second);
            Wait(h);
            Assert.NotSame(first, s.Model.Sheet);
            Assert.False(s.Model.Setup.Page.FitToPage);
            s.Model.What = "book";
            Wait(h);
            Assert.Equal("2 arkusze, 2 strony", s.Model.Summary);
        });
    }
}
