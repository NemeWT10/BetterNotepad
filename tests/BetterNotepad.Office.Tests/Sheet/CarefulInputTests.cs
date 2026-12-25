using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;

namespace BetterNotepad.Office.Tests.Sheet;

/// <summary>Where this program is kinder than Excel: typed data stays as typed, numbers in texts are found, merged cells do not block.</summary>
public class CarefulInputTests
{
    private static Workbook New(bool polish = true) => Workbook.New(polish ? SheetCulture.Polish : SheetCulture.English);

    private static CellRange R(string s) => CellRange.Parse(s)!.Value;

    private static string Shown(Workbook w, int row, int column) => w.Active.Text(row, column).Text.Replace('\u00A0', ' ');

    [Theory]
    [InlineData("00123", InputKind.Number)]
    [InlineData("0048123", InputKind.Number)]
    [InlineData("12345678901234567890", InputKind.Number)]
    [InlineData("61 1090 1014 0000 0712 1981 2874", InputKind.Text)]
    [InlineData("1-2", InputKind.Date)]
    [InlineData("2/2", InputKind.Date)]
    [InlineData("3.4", InputKind.Date)]
    [InlineData("12.03.26", InputKind.Date)]
    [InlineData("mar 2026", InputKind.Date)]
    [InlineData("1E5", InputKind.Scientific)]
    [InlineData("(5)", InputKind.Number)]
    public void Data_that_would_change_stays_text(string typed, InputKind excel)
    {
        using var w = New();
        var r = w.Editor.SetInput(w.Active, 0, 0, typed);
        Assert.Equal((InputKind.Text, excel, false), (r.Kind, r.KeptFrom, r.Changed));
        Assert.Equal((typed, ValueKind.Text), (Shown(w, 0, 0), w.Active.Value(0, 0).Kind));
        Assert.Equal(excel != InputKind.Text, w.Active.Style(0, 0).QuotePrefix); // so Excel leaves it alone as well
        using var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture);
        Assert.Equal(typed, Shown(again, 0, 0));
    }

    [Theory]
    [InlineData("12.03.2026", 46093, InputKind.Date)]
    [InlineData("2026-03-12", 46093, InputKind.Date)]
    [InlineData("12 marca 2026", 46093, InputKind.Date)]
    [InlineData("12/03/2026", 46093, InputKind.Date)]
    [InlineData("12.03.2026 7:30", 46093.3125, InputKind.Date)]
    [InlineData("12:30", 0.520833333333333, InputKind.Time)]
    [InlineData("12%", 0.12, InputKind.Percent)]
    [InlineData("12,50 zł", 12.5, InputKind.Currency)]
    [InlineData("1 234,5", 1234.5, InputKind.Number)]
    [InlineData("0,5", 0.5, InputKind.Number)]
    [InlineData("-7", -7, InputKind.Number)]
    [InlineData("123456789012345", 123456789012345, InputKind.Number)]
    public void Clear_values_are_converted_as_before(string typed, double value, InputKind kind)
    {
        using var w = New();
        var r = w.Editor.SetInput(w.Active, 0, 0, typed);
        Assert.Equal((kind, InputKind.Text), (r.Kind, r.KeptFrom));
        Assert.Equal(value, w.Active.Value(0, 0).Number, 9);
    }

    [Fact]
    public void A_dotted_date_is_one_in_English_too()
    {
        using var w = New(false);
        Assert.Equal(InputKind.Date, w.Editor.SetInput(w.Active, 0, 0, "12.03.2026").Kind);
        Assert.Equal("3/12/2026", Shown(w, 0, 0));
        Assert.Equal(InputKind.Number, w.Editor.SetInput(w.Active, 0, 0, "3.4").Kind);
    }

    [Fact]
    public void One_click_takes_a_conversion_back_or_makes_it()
    {
        using var w = New();
        var (e, s) = (w.Editor, w.Active);
        var r = e.SetInput(s, 0, 0, "12 marca 2026");
        Assert.True(r.Changed);
        Assert.Equal("12.03.2026", Shown(w, 0, 0));
        e.KeepAsTyped(r);
        Assert.Equal(("12 marca 2026", "General"), (Shown(w, 0, 0), s.Style(0, 0).NumberFormat));
        e.Undo();
        Assert.Equal("12.03.2026", Shown(w, 0, 0));
        r = e.TakeLikeExcel(e.SetInput(s, 1, 0, "2/2"));
        Assert.Equal((InputKind.Date, ValueKind.Number), (r.Kind, s.Value(1, 0).Kind));
        e.Undo();
        Assert.Equal("2/2", Shown(w, 1, 0));
        // a cell that already has a number or date format asks for one
        e.SetNumberFormat(s, [R("C1")], 14);
        Assert.Equal(InputKind.Date, e.SetInput(s, 0, 2, "2/2").Kind);
        e.ExcelLikeInput = true;
        Assert.Equal(123, e.SetInput(s, 5, 5, "00123").Kind == InputKind.Number ? s.Value(5, 5).Number : 0);
    }

    [Fact]
    public void Numbers_in_texts_are_found_with_the_style_of_their_column()
    {
        using var w = New();
        var (e, s) = (w.Editor, w.Active);
        void Column(int c, params string[] texts)
        {
            for (var i = 0; i < texts.Length; i++) e.SetValue(s, i, c, CellValue.Of(texts[i]));
        }
        Column(0, "Kwota", "1 234,50 zł", "12,5-", "1\u00A0000", "2,125", "00123", "abc");
        Column(1, "Amount", "1,234", "1,234.50", "$7", "15%", "(3)");
        Column(2, "1,234", "1.5", "1,5", "x");
        Column(3, "03/04/2026", "25/04/2026", "2026-01-02");
        Column(4, "1,234", "5");
        var found = e.NumbersInText(s, R("A1:E20")).ToDictionary(n => n.Cell.ToString());
        Assert.Equal((1234.5, InputKind.Currency, NumberCertainty.Certain), (found["A2"].Value.Number, found["A2"].Kind, found["A2"].Certainty));
        Assert.Equal(-12.5, found["A3"].Value.Number);
        Assert.Equal(1000, found["A4"].Value.Number);
        Assert.Equal((2.125, NumberCertainty.ByColumn), (found["A5"].Value.Number, found["A5"].Certainty));
        Assert.False(found.ContainsKey("A6") || found.ContainsKey("A7") || found.ContainsKey("A1"));
        Assert.Equal((1234, NumberCertainty.ByColumn), (found["B2"].Value.Number, found["B2"].Certainty));
        Assert.Equal((0.15, InputKind.Percent), (found["B5"].Value.Number, found["B5"].Kind));
        Assert.Equal(-3, found["B6"].Value.Number);
        Assert.Equal(NumberCertainty.Unclear, found["C1"].Certainty);
        Assert.Equal((new DateTime(2026, 4, 3), NumberCertainty.ByColumn), (SheetDates.FromSerial(found["D1"].Value.Number), found["D1"].Certainty));
        Assert.Equal((1.234, NumberCertainty.ByRegion), (found["E1"].Value.Number, found["E1"].Certainty));

        var result = e.ConvertToNumbers(s, R("A1:E20"));
        Assert.Equal(["C1"], result.Unclear.Select(n => n.Cell.ToString()));
        Assert.Equal(["1 234,50 zł", "-12,5", "1 000", "2,125", "00123"], Enumerable.Range(1, 5).Select(r => Shown(w, r, 0)));
        Assert.Equal(["1 234", "1 234,50", "$7", "15%", "-3"], Enumerable.Range(1, 5).Select(r => Shown(w, r, 1)));
        Assert.Equal("3.04.2026", Shown(w, 0, 3));
        Assert.Equal(("1,234", ValueKind.Text), (Shown(w, 0, 2), s.Value(0, 2).Kind));
        e.Undo();
        Assert.Equal(ValueKind.Text, s.Value(1, 0).Kind);
    }

    [Theory]
    [InlineData("a;b;c\r\n1;\"x;y\";3\r\n4;5;6\r\n", ';', "a|b|c|1|x;y|3|4|5|6")]
    [InlineData("a,b,c\n1,2,3\n4,\"5 \"\"q\"\"\",6", ',', "a|b|c|1|2|3|4|5 \"q\"|6")]
    [InlineData("a\tb\n00123\t1-2\n", '\t', "a|b|00123|1-2")]
    [InlineData("one line, with a comma", null, "one line, with a comma")]
    [InlineData("first\nsecond", null, "first|second")]
    public void Pasted_text_is_cut_by_itself(string text, char? separator, string expected)
    {
        using var w = New();
        var r = w.Editor.PasteText(w.Active, new CellRef(1, 1), text);
        Assert.Equal(separator, r.Separator);
        Assert.Equal(expected, string.Join('|', Enumerable.Range(r.Range.Top, r.Range.Rows).SelectMany(y => Enumerable.Range(r.Range.Left, r.Range.Columns).Select(x => Shown(w, y, x)))));
        w.Editor.Undo();
        Assert.Null(w.Active.UsedRange);
    }

    /// <summary>Seven pixels for every character.</summary>
    private sealed class SimpleMeasurer : ISheetMeasurer
    {
        public double RowHeight(Worksheet sheet, int row) => 15;
        public double ColumnWidth(Worksheet sheet, int column, int fromRow, int toRow) => Enumerable.Range(fromRow, toRow - fromRow + 1).Max(r => sheet.Text(r, column).Text.Length * 7);
    }

    [Fact]
    public void Columns_widen_for_numbers_unless_sized_by_hand()
    {
        using var w = New();
        w.Measurer = new SimpleMeasurer();
        var (e, s) = (w.Editor, w.Active);
        e.SetInput(s, 0, 0, "1 234 567,89 zł");
        Assert.Equal(15 * 7 + 5, s.ColumnPixels(0));
        e.SetColumnPixels(s, 1, 1, 40);
        e.SetInput(s, 0, 1, "1 234 567,89 zł");
        Assert.Equal(40, s.ColumnPixels(1));
        e.SetInput(s, 0, 2, "a long text does not need it");
        Assert.Equal(64, s.ColumnPixels(2));
        e.Undo();
        e.Undo();
        e.Undo();
        e.Undo();
        Assert.Equal(64, s.ColumnPixels(0)); // typing and widening are one step
    }

    [Fact]
    public void Merged_cells_are_named_unmerged_and_filled()
    {
        using var w = New();
        var (e, s) = (w.Editor, w.Active);
        for (var r = 0; r < 4; r++) e.SetInput(s, r, 1, (4 - r).ToString(System.Globalization.CultureInfo.InvariantCulture));
        e.SetInput(s, 0, 0, "x");
        e.SetInput(s, 2, 0, "=B1+1");
        e.Merge(s, R("A1:A2"));
        e.Merge(s, R("A3:A4"));
        var result = e.Sort(s, R("A1:B4"), [new SortKey(1)], hasHeader: false);
        Assert.Equal((false, 2), (result.Done, result.Merged.Count));
        Assert.Equal("4", Shown(w, 0, 1));
        e.UnmergeAndFill(s, R("A1:B4"));
        Assert.Equal(["x", "x", "5", "5"], Enumerable.Range(0, 4).Select(r => Shown(w, r, 0)));
        Assert.True(e.Sort(s, R("A1:B4"), [new SortKey(1)], hasHeader: false).Done);
        Assert.Equal("1", Shown(w, 0, 1));
        e.Undo();
        e.Undo();
        Assert.Equal((2, ""), (s.Merges.Count, Shown(w, 1, 0)));
        e.CenterAcross(s, R("A1:D1"));
        Assert.True(s.Style(0, 3).Alignment.Horizontal == HorizontalAlign.CenterContinuous && s.Merges.Count == 1);
    }

    [Fact]
    public void Print_settings_can_be_read_changed_and_undone()
    {
        using var w = New();
        var (e, s) = (w.Editor, w.Active);
        e.SetInput(s, 0, 0, "x");
        e.SetPrintArea(s, [R("A1:H48"), R("J1:K5")]);
        e.SetPrintTitles(s, (0, 1), (0, 0));
        e.SetPageBreaks(s, [20, 40, 20], [3]);
        e.SetPageSetup(s, s.Page with { FitToPage = true, FitHeight = 0, Landscape = true, Left = 0.5, OddHeader = "&CTytuł", GridLines = true });
        void Check(Worksheet x)
        {
            Assert.Equal([R("A1:H48"), R("J1:K5")], (IEnumerable<CellRange>)x.PrintArea);
            Assert.Equal(((0, 1), (0, 0)), (x.PrintTitleRows, x.PrintTitleColumns));
            Assert.Equal([20, 40], (IEnumerable<int>)x.Page.RowBreaks);
            Assert.True(x.Page is { FitToPage: true, FitWidth: 1, FitHeight: 0, Landscape: true, Left: 0.5, OddHeader: "&CTytuł", GridLines: true });
        }
        Check(s);
        using var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture);
        again.Active.EnsureLoaded();
        Check(again.Active);
        e.InsertRows(s, 5, 2);
        Assert.Equal((R("A1:H50"), 22), (s.PrintArea[0], s.Page.RowBreaks[0]));
        for (var i = 0; i < 5; i++) e.Undo();
        Assert.True(s.PrintArea.Count == 0 && s.PrintTitleRows is null && s.Page is { FitToPage: false, RowBreaks.Count: 0 });
    }
}
