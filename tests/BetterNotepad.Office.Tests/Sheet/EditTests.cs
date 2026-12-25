using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;

namespace BetterNotepad.Office.Tests.Sheet;

/// <summary>Editing: typing, formats, structure, sort, filter, fill, tables — each checked against what Excel does.</summary>
public class EditTests
{
    private static Workbook New(bool polish = false) => Workbook.New(polish ? SheetCulture.Polish : SheetCulture.English);

    private static void Type(Workbook w, string at, string text, Worksheet? s = null)
    {
        var c = CellRef.Parse(at)!.Value;
        w.Editor.SetInput(s ?? w.Active, c.Row, c.Column, text);
    }

    private static void Column(Workbook w, string at, params string[] texts)
    {
        var c = CellRef.Parse(at)!.Value;
        for (var i = 0; i < texts.Length; i++) w.Editor.SetInput(w.Active, c.Row + i, c.Column, texts[i]);
    }

    private static string Shown(Workbook w, string at, Worksheet? s = null) => CellRef.Parse(at) is { } c ? (s ?? w.Active).Text(c.Row, c.Column).Text.Replace('\u00A0', ' ') : "";

    private static string? Formula(Workbook w, string at, Worksheet? s = null) => CellRef.Parse(at) is { } c ? (s ?? w.Active).Formula(c.Row, c.Column) : null;

    private static CellRange R(string s) => CellRange.Parse(s)!.Value;

    private static string Texts(Workbook w, string range)
    {
        var r = R(range);
        return string.Join('|', Enumerable.Range(r.Top, r.Rows).SelectMany(y => Enumerable.Range(r.Left, r.Columns).Select(x => w.Active.Text(y, x).Text.Trim())));
    }

    /// <summary>The state after undoing everything is the first one, after redoing the last one; saved and opened it is the same.</summary>
    private static void UndoRedo(Workbook w)
    {
        var after = string.Join('\n', w.Sheets.Select(SheetState.Of));
        var n = 0;
        while (w.Editor.CanUndo)
        {
            w.Editor.Undo();
            n++;
        }
        Assert.Null(w.Sheets[0].UsedRange);
        for (var i = 0; i < n; i++) w.Editor.Redo();
        Assert.Equal(after, string.Join('\n', w.Sheets.Select(SheetState.Of)));
        using var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture);
        SheetState.AssertSame(w, again);
    }

    [Theory]
    [InlineData("12.5", 12.5, "General", "12.5")]
    [InlineData("1,234", 1234, "#,##0", "1,234")]
    [InlineData("1,234.50", 1234.5, "#,##0.00", "1,234.50")]
    [InlineData("12%", 0.12, "0%", "12%")]
    [InlineData("12.5%", 0.125, "0.00%", "12.50%")]
    [InlineData("$12", 12, "\"$\"#,##0_);[Red]\\(\"$\"#,##0\\)", "$12 ")]
    [InlineData("(5)", -5, "General", "-5")]
    [InlineData("1e3", 1000, "0.00E+00", "1.00E+03")]
    [InlineData("1 1/2", 1.5, "# ?/?", "1 1/2")]
    [InlineData("1/31/2024", 45322, "m/d/yyyy", "1/31/2024")]
    [InlineData("2024-01-31", 45322, "m/d/yyyy", "1/31/2024")]
    [InlineData("31-Jan-24", 45322, "d-mmm-yy", "31-Jan-24")]
    [InlineData("12:30", 0.520833333333333, "h:mm", "12:30")]
    [InlineData("1:30 PM", 0.5625, "h:mm AM/PM", "1:30 PM")]
    [InlineData("25:30:00", 1.0625, "[h]:mm:ss", "25:30:00")]
    [InlineData("1/31/2024 12:00", 45322.5, "m/d/yyyy h:mm", "1/31/2024 12:00")]
    public void Typed_numbers_get_value_and_format_in_English(string typed, double value, string format, string shown)
    {
        using var w = New();
        w.Editor.ExcelLikeInput = true;
        Type(w, "A1", typed);
        Assert.Equal(value, w.Active.Value(0, 0).Number, 9);
        Assert.Equal(format, w.Active.Style(0, 0).NumberFormat);
        Assert.Equal(shown, Shown(w, "A1"));
    }

    [Theory]
    [InlineData("12,5", 12.5, "12,5")]
    [InlineData("1 234,5", 1234.5, "1 234,50")]
    [InlineData("12 zł", 12, "12 zł")]
    [InlineData("12,50 zł", 12.5, "12,50 zł")]
    [InlineData("31.12.2024", 45657, "31.12.2024")]
    [InlineData("31-12-2024", 45657, "31.12.2024")]
    [InlineData("2024-12-31", 45657, "31.12.2024")]
    [InlineData("31 gru 2024", 45657, "31.gru.24")]
    [InlineData("7:05", 0.295138888888889, "07:05")]
    [InlineData("50%", 0.5, "50%")]
    [InlineData("PRAWDA", 1, "PRAWDA")]
    public void Typed_values_in_Polish(string typed, double value, string shown)
    {
        using var w = New(true);
        w.Editor.ExcelLikeInput = true;
        Type(w, "A1", typed);
        Assert.Equal(value, w.Active.Value(0, 0).Number, 9);
        Assert.Equal(shown, Shown(w, "A1"));
    }

    [Theory]
    [InlineData("Ala ma kota")]
    [InlineData("1.2.3.4")]
    [InlineData("12 34")]
    [InlineData("31/02/2024")]
    [InlineData("a@b.c")]
    [InlineData("-")]
    [InlineData("3-4-5-6")]
    public void Other_input_stays_text(string typed)
    {
        using var w = New(true);
        Type(w, "A1", typed);
        Assert.Equal(ValueKind.Text, w.Active.Value(0, 0).Kind);
        Assert.Equal(typed, w.Active.EditText(0, 0));
    }

    [Fact]
    public void Leading_apostrophe_and_text_format_keep_text()
    {
        using var w = New();
        Type(w, "A1", "'007");
        Assert.Equal("007", Shown(w, "A1"));
        Assert.Equal("'007", w.Active.EditText(0, 0));
        w.Editor.SetNumberFormat(w.Active, new[] { R("B1") }, "@");
        Type(w, "B1", "1/2");
        Assert.Equal("1/2", Shown(w, "B1"));
        UndoRedo(w);
    }

    [Fact]
    public void Formulas_follow_inserted_and_deleted_rows_and_columns()
    {
        using var w = New();
        Column(w, "A1", "1", "2", "3", "4", "5");
        Type(w, "B1", "=SUM(A1:A5)");
        Type(w, "B2", "=A2*$A$5");
        Type(w, "B3", "=SUM(A:A)");
        w.Editor.InsertRows(w.Active, 2, 2);
        Assert.Equal("SUM(A1:A7)", Formula(w, "B1"));
        Assert.Equal("A2*$A$7", Formula(w, "B2"));
        Assert.Equal("SUM(A:A)", Formula(w, "B5"));
        Type(w, "A3", "10");
        Assert.Equal("25", Shown(w, "B1"));
        w.Editor.InsertColumns(w.Active, 0);
        Assert.Equal("SUM(B1:B7)", Formula(w, "C1"));
        w.Editor.DeleteRows(w.Active, 6, 1); // the row $B$7 points at
        Assert.Equal("B2*#REF!", Formula(w, "C2"));
        Assert.Equal("#REF!", Shown(w, "C2"));
        Assert.Equal("SUM(B1:B6)", Formula(w, "C1"));
        Assert.Equal("20", Shown(w, "C1"));
        w.Editor.Undo();
        Assert.Equal("B2*$B$7", Formula(w, "C2"));
        Assert.Equal("10", Shown(w, "C2"));
        Assert.Equal("25", Shown(w, "C1"));
        UndoRedo(w);
    }

    [Fact]
    public void Everything_else_follows_inserted_rows()
    {
        using var w = New();
        var (e, s) = (w.Editor, w.Active);
        Column(w, "A1", "1", "2", "3", "4");
        e.Merge(s, R("C3:D4"));
        e.SetHyperlink(s, new Hyperlink(R("A4")) { Target = "https://example.com/" });
        e.SetNote(s, new CellRef(3, 1), "note");
        e.SetValidation(s, new DataValidation(ValidationKind.Whole, new[] { R("B3:B9") }) { Formula1 = "A3", Formula2 = "10" });
        e.AddRule(s, new ConditionalFormat(RuleKind.Expression, new[] { R("A2:A9") }) { Formulas = new[] { "$A2>$A$4" }, Style = new DiffStyle { Bold = true } });
        e.SetName(new DefinedName("Data", "Sheet1!$A$3:$A$4"));
        e.InsertRows(s, 1, 1);
        Assert.Equal(R("C4:D5"), s.Merges[0]);
        Assert.Equal(R("A5"), s.Hyperlinks[0].Range);
        Assert.Equal(new CellRef(4, 1), s.Notes[0].Cell);
        Assert.Equal((R("B4:B10"), "A4"), (s.Validations[0].Ranges[0], s.Validations[0].Formula1));
        Assert.Equal((R("A3:A10"), "$A3>$A$5"), (s.Rules[0].Ranges[0], s.Rules[0].Formulas[0]));
        Assert.Equal("Sheet1!$A$4:$A$5", w.Names[0].Formula);
        e.DeleteRows(s, 2, 1); // the first row of the rule
        Assert.Equal((R("A3:A9"), "$A3>$A$4"), (s.Rules[0].Ranges[0], s.Rules[0].Formulas[0]));
        UndoRedo(w);
    }

    [Fact]
    public void Inserted_cells_push_only_their_columns()
    {
        using var w = New();
        Column(w, "A1", "1", "2", "3");
        Column(w, "B1", "10", "20", "30");
        Type(w, "D1", "=SUM(A1:A3)+B2");
        w.Editor.InsertCells(w.Active, R("A2"), down: true);
        Assert.Equal("1||2|3", Texts(w, "A1:A4"));
        Assert.Equal("10|20|30|", Texts(w, "B1:B4"));
        Assert.Equal("SUM(A1:A4)+B2", Formula(w, "D1"));
        w.Editor.DeleteCells(w.Active, R("A1:A2"), up: true);
        Assert.Equal("2|3|", Texts(w, "A1:A3"));
        Assert.Equal("SUM(A1:A2)+B2", Formula(w, "D1"));
        Assert.Equal("25", Shown(w, "D1"));
        UndoRedo(w);
    }

    [Fact]
    public void Copy_moves_relative_references_and_cut_takes_them_along()
    {
        using var w = New();
        Column(w, "A1", "1", "2", "3");
        Type(w, "B1", "=A1*2");
        w.Editor.Copy(w.Active, R("B1"), w.Active, R("B2:B3"));
        Assert.Equal("2|4|6", Texts(w, "B1:B3"));
        Assert.Equal("A3*2", Formula(w, "B3"));
        Type(w, "C1", "=SUM(A1:A3)");
        w.Editor.Move(w.Active, R("A1:A3"), w.Active, new CellRef(4, 4));
        Assert.Equal("SUM(E5:E7)", Formula(w, "C1"));
        Assert.Equal("E5*2", Formula(w, "B1"));
        Assert.Equal("6", Shown(w, "C1"));
        var other = w.Editor.AddSheet(1);
        w.Editor.Move(w.Sheets[0], R("E5:E7"), other, new CellRef(0, 0));
        Assert.Equal("SUM(Sheet2!A1:A3)", Formula(w, "C1", w.Sheets[0]));
        w.Editor.Move(w.Sheets[0], R("C1"), other, new CellRef(0, 2));
        Assert.Equal("SUM(Sheet2!A1:A3)", Formula(w, "C1", other));
        w.Editor.Copy(other, R("A1:A3"), other, R("E1:G1"), transpose: true);
        Assert.Equal("1|2|3", string.Join('|', Enumerable.Range(4, 3).Select(c => other.Text(0, c).Text)));
        UndoRedo(w);
    }

    [Fact]
    public void Sheets_are_renamed_deleted_and_copied_with_their_formulas()
    {
        using var w = New();
        var first = w.Active;
        var data = w.Editor.AddSheet(1, "Data");
        Type(w, "A1", "7", data);
        Type(w, "A1", "=Data!A1+1", first);
        w.Editor.RenameSheet(data, "My data");
        Assert.Equal("'My data'!A1+1", Formula(w, "A1", first));
        Assert.Throws<SheetEditException>(() => w.Editor.RenameSheet(data, "Sheet1"));
        Assert.Throws<SheetEditException>(() => w.Editor.RenameSheet(data, "a/b"));
        var copy = w.Editor.CopySheet(data, 2);
        Assert.Equal("My data (2)", copy.Name);
        Assert.Equal("7", Shown(w, "A1", copy));
        w.Editor.DeleteSheet(data);
        Assert.Equal("#REF!+1", Formula(w, "A1", first));
        Assert.Equal("#REF!", Shown(w, "A1", first));
        w.Editor.Undo();
        Assert.Equal("8", Shown(w, "A1", first));
        w.Editor.MoveSheet(copy, 0);
        w.Editor.SetTabColor(copy, SheetColor.Rgb(0xFF0000));
        w.Editor.SetVisibility(data, SheetVisibility.Hidden);
        Assert.Equal("My data (2)", w.Sheets[0].Name);
        using var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture);
        SheetState.AssertSame(w, again);
        Assert.Equal(w.Active.Name, again.Active.Name);
    }

    [Fact]
    public void Sort_is_stable_with_Excels_order_of_kinds()
    {
        using var w = New();
        Column(w, "A1", "Name", "b", "3", "TRUE", "", "a", "1", "#N/A", "B");
        Column(w, "B1", "Row", "1", "2", "3", "4", "5", "6", "7", "8");
        w.Editor.Sort(w.Active, R("A1:B9"), [new SortKey(0)], hasHeader: true);
        Assert.Equal("Name|1|3|a|b|B|TRUE|#N/A|", Texts(w, "A1:A9"));
        Assert.Equal("Row|6|2|5|1|8|3|7|4", Texts(w, "B1:B9"));
        w.Editor.Sort(w.Active, R("A1:B9"), [new SortKey(0, true)], hasHeader: true);
        Assert.Equal("Name|#N/A|TRUE|b|B|a|3|1|", Texts(w, "A1:A9"));
        UndoRedo(w);
    }

    [Fact]
    public void Sorted_formulas_read_as_copied()
    {
        using var w = New();
        Column(w, "A1", "3", "1", "2");
        for (var i = 1; i <= 3; i++) Type(w, $"B{i}", $"=A{i}*10");
        w.Editor.Sort(w.Active, R("A1:B3"), [new SortKey(0)], hasHeader: false);
        Assert.Equal("1|10|2|20|3|30", Texts(w, "A1:B3"));
        Assert.Equal("A1*10", Formula(w, "B1"));
        UndoRedo(w);
    }

    [Fact]
    public void Filters_hide_rows_and_subtotals_follow()
    {
        using var w = New();
        Column(w, "A1", "City", "Lublin", "Warsaw", "Lublin", "Gdynia", "");
        Column(w, "B1", "Sum", "10", "20", "30", "40");
        Type(w, "D1", "=SUBTOTAL(9,B2:B5)");
        w.Editor.ToggleFilter(w.Active, R("A1"));
        Assert.Equal(R("A1:B5"), w.Active.Filter!.Range);
        Assert.Equal(["Gdynia", "Lublin", "Warsaw"], w.Editor.FilterValues(w.Active, null, 0).Select(v => v.Text));
        w.Editor.SetFilterCriteria(w.Active, null, 0, new ValueFilter(new[] { "Lublin" }, false));
        Assert.Equal([false, false, true, false, true], Enumerable.Range(0, 5).Select(w.Active.IsRowHidden));
        Assert.Equal("40", Shown(w, "D1"));
        w.Editor.SetFilterCriteria(w.Active, null, 1, new CustomFilter(CompareOp.Greater, "15"));
        Assert.Equal("30", Shown(w, "D1"));
        w.Editor.ClearFilter(w.Active);
        Assert.Equal("100", Shown(w, "D1"));
        w.Editor.SetFilterCriteria(w.Active, null, 1, new Top10Filter(2, false, false));
        Assert.Equal("70", Shown(w, "D1"));
        w.Editor.SetFilterCriteria(w.Active, null, 1, new CustomFilter(CompareOp.Equal, "*0"));
        Assert.Equal("100", Shown(w, "D1"));
        UndoRedo(w);
    }

    [Theory]
    [InlineData("1", null, "1|1|1")]
    [InlineData("1", "3", "5|7|9")]
    [InlineData("1/31/2024", null, "2/1/2024|2/2/2024|2/3/2024")]
    [InlineData("1/31/2024", "2/29/2024", "3/31/2024|4/30/2024|5/31/2024")]
    [InlineData("Item 9", null, "Item 10|Item 11|Item 12")]
    [InlineData("Item 01", "Item 03", "Item 05|Item 07|Item 09")]
    [InlineData("Q3", null, "Q4|Q1|Q2")]
    [InlineData("Mon", null, "Tue|Wed|Thu")]
    [InlineData("November", null, "December|January|February")]
    [InlineData("PIĄTEK", null, "SOBOTA|NIEDZIELA|PONIEDZIAŁEK")]
    [InlineData("sty", "mar", "maj|lip|wrz")]
    [InlineData("8:00", null, "9:00|10:00|11:00")]
    [InlineData("text", null, "text|text|text")]
    [InlineData("a", "b", "a|b|a")]
    public void Fill_goes_on_with_series(string first, string? second, string expected)
    {
        using var w = New();
        Type(w, "A1", first);
        if (second is not null) Type(w, "A2", second);
        var n = second is null ? 1 : 2;
        w.Editor.Fill(w.Active, new CellRange(0, 0, n - 1, 0), new CellRange(0, 0, n + 2, 0));
        Assert.Equal(expected, Texts(w, $"A{n + 1}:A{n + 3}"));
        UndoRedo(w);
    }

    [Fact]
    public void Fill_works_backwards_and_with_formulas()
    {
        using var w = New();
        Type(w, "D1", "10");
        Type(w, "E1", "20");
        w.Editor.Fill(w.Active, R("D1:E1"), R("B1:E1"));
        Assert.Equal("-10|0|10|20", Texts(w, "B1:E1"));
        Type(w, "B2", "=B1*2");
        w.Editor.FillRight(w.Active, R("B2:E2"));
        Assert.Equal("-20|0|20|40", Texts(w, "B2:E2"));
        Assert.Equal("E1*2", Formula(w, "E2"));
        w.Editor.FillDown(w.Active, R("B2:B4"));
        Assert.Equal("B3*2", Formula(w, "B4"));
        UndoRedo(w);
    }

    [Fact]
    public void Tables_grow_total_and_turn_back()
    {
        using var w = New();
        Column(w, "A1", "City", "Lublin", "Warsaw");
        Column(w, "B1", "Sum", "10", "20");
        var t = w.Editor.CreateTable(w.Active, R("A1"), hasHeader: true);
        Assert.Equal(("Table1", R("A1:B3")), (t.Name, t.Range));
        Type(w, "A4", "Gdynia");
        Assert.Equal(R("A1:B4"), w.Active.Tables[0].Range);
        Type(w, "B4", "5");
        Type(w, "C1", "Double");
        Type(w, "C2", "=Table1[[#This Row],[Sum]]*2");
        Assert.Equal("20|40|10", Texts(w, "C2:C4"));
        w.Editor.SetTotalsRow(w.Active, w.Active.Tables[0], true);
        Assert.Equal("70", Shown(w, "C5"));
        Assert.Equal("Total", Shown(w, "A5"));
        TableColumn Total(int i) => w.Active.Tables[0].Columns[i];
        Assert.Equal((TotalsFunction.Sum, "Total"), (Total(2).Totals, Total(0).TotalsLabel));
        Type(w, "B5", "=MAX(B2:B4)*2");
        Assert.Equal((TotalsFunction.Custom, "MAX(B2:B4)*2"), (Total(1).Totals, Total(1).TotalsFormula));
        Type(w, "B5", "=SUBTOTAL(101,Table1[Sum])");
        Assert.Equal((TotalsFunction.Average, null), (Total(1).Totals, Total(1).TotalsFormula));
        Type(w, "B5", "7");
        Assert.Equal((TotalsFunction.None, "7", ValueKind.Text), (Total(1).Totals, Total(1).TotalsLabel, w.Active.Value(4, 1).Kind));
        w.Editor.Clear(w.Active, [R("B5")]);
        Assert.Null(Total(1).TotalsLabel);
        Type(w, "E1", "=SUM(Table1[Sum])");
        Assert.Equal("35", Shown(w, "E1"));
        w.Editor.RenameTable(w.Active, w.Active.Tables[0], "Cities");
        Assert.Equal("SUM(Cities[Sum])", Formula(w, "E1"));
        Type(w, "B1", "Amount");
        Assert.Equal("SUM(Cities[Amount])", Formula(w, "E1"));
        w.Editor.Clear(w.Active, [R("C1")]);
        Assert.Equal("Column1", Shown(w, "C1")); // a header is never empty
        w.Editor.Undo();
        w.Editor.InsertColumns(w.Active, 1);
        Assert.Equal(["City", "Column1", "Amount", "Double"], ((IEnumerable<TableColumn>)w.Active.Tables[0].Columns).Select(c => c.Name));
        using (var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture)) SheetState.AssertSame(w, again);
        w.Editor.TableToRange(w.Active, w.Active.Tables[0]);
        Assert.Equal("SUM(Sheet1!$C$2:$C$4)", Formula(w, "F1"));
        Assert.Equal("35", Shown(w, "F1"));
        UndoRedo(w);
    }

    [Fact]
    public void Dynamic_arrays_spill_and_make_room()
    {
        using var w = New();
        Column(w, "A1", "3", "1", "2");
        Type(w, "C1", "=SORT(A1:A3)");
        Assert.Equal("1|2|3", Texts(w, "C1:C3"));
        Assert.Equal(R("C1:C3"), w.Active.ArrayAt(1, 2));
        Type(w, "C2", "x");
        Assert.Equal("#SPILL!|x|", Texts(w, "C1:C3"));
        w.Editor.Undo();
        Assert.Equal("1|2|3", Texts(w, "C1:C3"));
        w.Editor.InsertRows(w.Active, 0);
        Assert.Equal("1|2|3", Texts(w, "C2:C4"));
        Assert.Equal("_xlfn._xlws.SORT(A2:A4)", Formula(w, "C2"));
        using var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture);
        SheetState.AssertSame(w, again);
        UndoRedo(w);
    }

    [Fact]
    public void Every_workbook_has_its_own_undo()
    {
        using var a = New();
        using var b = New();
        Type(a, "A1", "1");
        Type(b, "A1", "2");
        Type(a, "A2", "3");
        a.Editor.Undo();
        Assert.Equal(("1", ""), (Shown(a, "A1"), Shown(a, "A2")));
        Assert.Equal("2", Shown(b, "A1"));
        a.Editor.Undo();
        Assert.True(!a.Editor.CanUndo && b.Editor.CanUndo && b.Editor.IsModified && !a.Editor.IsModified);
        b.Editor.Undo();
        Assert.Equal(("", ""), (Shown(a, "A1"), Shown(b, "A1")));
    }

    [Fact]
    public void A_file_written_while_typing_goes_on_counts_as_saved_at_its_moment()
    {
        using var w = New();
        var e = w.Editor;
        Type(w, "A1", "1");
        var point = e.SavePoint;
        w.UpdateParts();
        Type(w, "A2", "2"); // before the writing is done
        e.MarkSaved(point);
        Assert.True(e.IsModified);
        e.Undo();
        Assert.False(e.IsModified);
        e.Undo();
        Assert.True(e.IsModified);
        e.Redo();
        Assert.False(e.IsModified);
        // another way on from before the saved state: it cannot be reached any more
        e.Undo();
        Type(w, "A3", "3");
        Assert.True(e.IsModified);
        e.Undo();
        Assert.True(e.IsModified);
        // the state at the opening is one as well
        e.MarkSaved(e.SavePoint);
        Assert.False(e.IsModified);
        e.MarkModified();
        Assert.True(e.IsModified);
        // steps forgotten for their size: undo ends at the saved state all the same
        Type(w, "B1", "1");
        e.MarkSaved();
        e.HistoryBytes = 0;
        Type(w, "B2", "2");
        Assert.True(e.IsModified);
        e.Undo();
        Assert.True(!e.CanUndo && !e.IsModified);
    }

    [Fact]
    public void Formulas_know_the_region_and_the_file()
    {
        using var w = New(true);
        w.FileName = "Budżet.xlsx";
        Type(w, "A1", "=ZNAK(185)");
        Type(w, "A2", "=KOMÓRKA(\"filename\";A1)");
        Type(w, "A3", "=PRAWDA&\"\"");
        Assert.Equal(("ą", "PRAWDA"), (Shown(w, "A1"), Shown(w, "A3")));
        Assert.Contains("[Budżet.xlsx]", Shown(w, "A2"));
        w.FileName = "Nowy.xlsx";
        w.Editor.RecalculateAll();
        Assert.Contains("[Nowy.xlsx]", Shown(w, "A2"));
        using var english = New();
        Type(english, "A1", "=CHAR(185)");
        Assert.Equal("¹", Shown(english, "A1"));
    }

    [Fact]
    public void The_change_event_tells_where_cells_went()
    {
        using var w = New();
        var (e, s) = (w.Editor, w.Active);
        for (var i = 1; i <= 9; i++) Type(w, "C" + i, i.ToString(System.Globalization.CultureInfo.InvariantCulture));
        CellRange? copied = R("C5:C6");
        w.Changed += (_, a) =>
        {
            foreach (var (sheet, shift) in a.Shifts)
                if (sheet == s && copied is { } r) copied = shift.Map(r);
        };
        e.InsertRows(s, 1, 2);
        Assert.Equal(R("C7:C8"), copied);
        e.InsertColumns(s, 0);
        Assert.Equal(R("D7:D8"), copied);
        e.InsertCells(s, R("D2:D4"), down: true);
        Assert.Equal(R("D10:D11"), copied);
        e.DeleteCells(s, R("A2:C2"), up: true); // another column
        Type(w, "A1", "x");
        Assert.Equal(R("D10:D11"), copied);
        for (var i = 0; i < 5; i++) e.Undo();
        Assert.Equal(R("C5:C6"), copied);
        for (var i = 0; i < 5; i++) e.Redo();
        Assert.Equal(R("D10:D11"), copied);
        // several in one step go back in the other order
        using (e.Group("Edit.InsertRows"))
        {
            e.DeleteRows(s, 0, 3);
            e.InsertRows(s, 7);
        }
        Assert.Equal(R("D7:D9"), copied);
        e.Undo();
        Assert.Equal(R("D10:D11"), copied);
        // what is refused moves nothing
        e.CreateTable(s, R("F1:G5"), hasHeader: true);
        Assert.Throws<SheetEditException>(() => e.InsertCells(s, R("F2:F2"), down: true));
        Assert.Equal(R("D10:D11"), copied);
        e.DeleteRows(s, 8, 5);
        Assert.Null(copied);
    }

    [Fact]
    public void Named_styles_are_made_changed_renamed_and_deleted()
    {
        using var w = New();
        var (e, s) = (w.Editor, w.Active);
        CellStyle At(string cell) => s.Style(CellRef.Parse(cell)!.Value.Row, CellRef.Parse(cell)!.Value.Column);
        CellFill red = CellFill.Solid(SheetColor.Rgb(0xFF0000)), blue = CellFill.Solid(SheetColor.Rgb(0x0000FF));
        Type(w, "A1", "1");
        e.SetFormat(s, [R("A1")], x => x with { Fill = red, Font = x.Font with { Bold = true }, NumberFormat = "0.00", BuiltInFormat = 2 });
        var look = At("A1");
        var i = e.CreateStyle("  Mine ", look);
        Assert.Equal((1, "Mine", 0), (i, w.Styles.Named[i].Name, At("A1").Named));
        Assert.Equal(EditError.NameTaken, Assert.Throws<SheetEditException>(() => e.CreateStyle("MINE", look)).Error);
        Assert.Equal(EditError.NameTaken, Assert.Throws<SheetEditException>(() => e.CreateStyle("Dobry", look)).Error);
        Assert.Equal(EditError.InvalidName, Assert.Throws<SheetEditException>(() => e.CreateStyle(" ", look)).Error);
        e.ApplyNamedStyle(s, [R("B1:C2")], i);
        e.ToggleItalic(s, [R("C1:C2")], R("C1").TopLeft); // C has a font of its own now
        var second = e.CreateStyle("Second", CellStyle.Default with { Fill = blue }, StyleParts.Fill);
        e.ApplyNamedStyle(s, [R("D1")], second);
        void Reopened(Action<Workbook, Worksheet> check)
        {
            using var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture);
            again.Active.EnsureLoaded();
            check(again, again.Active);
        }
        Reopened((b, x) =>
        {
            Assert.Equal(["Normal", "Mine", "Second"], ((IEnumerable<NamedStyle>)b.Styles.Named).Select(n => n.Name));
            Assert.Equal((1, red, true), (x.Style(1, 1).Named, x.Style(1, 1).Fill, x.Style(1, 1).Font.Bold));
            Assert.Equal((2, blue, StyleParts.Fill), (x.Style(0, 3).Named, x.Style(0, 3).Fill, b.Styles.Named[2].Applies));
            // Excel is told what a cell has of its own
            var xml = b.Package.ReadXml("xl/styles.xml")!;
            var xfs = xml.Child("x:cellXfs")!.Children;
            Assert.True(xfs[x.StyleId(0, 1)]["applyFont"] is null && xfs[x.StyleId(0, 2)]["applyFont"] == "1" && xfs[x.StyleId(0, 2)]["applyFill"] is null);
            Assert.Equal("0", xml.Child("x:cellStyleXfs")!.Children[2]["applyFont"]);
        });

        // the saved sheet needs no writing for a change of the style
        var part = w.Package.ReadText(s.Part!);
        e.ChangeStyle(i, look with { Fill = blue, Font = look.Font with { Bold = false, Size = 20 } });
        Assert.Equal((blue, 20.0, false), (At("B1").Fill, At("B1").Font.Size, At("B1").Font.Bold));
        Assert.Equal((blue, true, true), (At("C1").Fill, At("C1").Font.Bold, At("C1").Font.Italic));
        Assert.Equal((red, true), (At("A1").Fill, At("A1").Font.Bold)); // only looks the same
        Reopened((_, x) => Assert.Equal((blue, 20.0, 1), (x.Style(0, 1).Fill, x.Style(0, 1).Font.Size, x.Style(0, 1).Named)));
        Assert.Equal(part, w.Package.ReadText(s.Part!));

        e.RenameStyle(i, "Other");
        e.DeleteStyle(i);
        Assert.Equal((1, "Second", 1), (w.Styles.Named.Count - 1, w.Styles.Named[1].Name, At("D1").Named));
        Assert.Equal((0, CellFill.None, w.Styles.NormalFont), (At("B1").Named, At("B1").Fill, At("B1").Font));
        Assert.Equal((0, CellFill.None, true), (At("C1").Named, At("C1").Fill, At("C1").Font.Italic));
        Reopened((b, x) => Assert.Equal((2, 1, blue), (b.Styles.Named.Count, x.Style(0, 3).Named, x.Style(0, 3).Fill)));
        e.Undo();
        e.Undo();
        e.Undo();
        Assert.Equal((red, "Mine", 1, 2), (At("B1").Fill, w.Styles.Named[1].Name, At("B1").Named, At("D1").Named));
        Reopened((b, x) => Assert.Equal((red, "Mine", 1, 2), (x.Style(0, 1).Fill, b.Styles.Named[1].Name, x.Style(0, 1).Named, x.Style(0, 3).Named)));
        for (var n = 0; n < 3; n++) e.Redo();
        Reopened((b, x) => Assert.Equal((2, 1, blue), (b.Styles.Named.Count, x.Style(0, 3).Named, x.Style(0, 3).Fill)));
        Assert.Equal(EditError.InvalidName, Assert.Throws<SheetEditException>(() => e.DeleteStyle(0)).Error);
        Assert.Equal(EditError.InvalidName, Assert.Throws<SheetEditException>(() => e.RenameStyle(0, "x")).Error);
    }

    [Fact]
    public void Sorting_keeps_the_heading_of_a_table()
    {
        using var w = New();
        var (e, s) = (w.Editor, w.Active);
        string[] cells = ["b", "2", "3", "1"];
        for (var i = 0; i < 4; i++) Type(w, "B" + (i + 2), cells[i]);
        e.CreateTable(s, R("B2:B5"), hasHeader: true);
        e.Sort(s, R("B2:B5"), [new SortKey(1)], hasHeader: false);
        Assert.Equal(["b", "1", "2", "3"], Enumerable.Range(2, 4).Select(i => Shown(w, "B" + i)));
        e.Sort(s, R("B3:B4"), [new SortKey(1, true)], hasHeader: false);
        Assert.Equal(["b", "2", "1", "3"], Enumerable.Range(2, 4).Select(i => Shown(w, "B" + i)));
        foreach (var range in (string[])["A1:B4", "B1:B5", "A3:C4"]) Assert.Equal(EditError.Table, Assert.Throws<SheetEditException>(() => e.Sort(s, R(range), [new SortKey(1)], hasHeader: false)).Error);
    }

    [Fact]
    public void Calculation_waits_when_it_is_manual()
    {
        using var w = New();
        var e = w.Editor;
        Type(w, "A1", "1");
        Type(w, "B1", "=A1*10");
        e.SetManualCalculation(true);
        Type(w, "A1", "2");
        Assert.Equal(("10", true), (Shown(w, "B1"), e.IsWaiting));
        Type(w, "C1", "=A1+B1"); // the typed one itself, with what is there
        Assert.Equal("12", Shown(w, "C1"));
        Type(w, "B1", "=A1*100");
        Type(w, "A1", "3");
        e.RecalculateAll();
        Assert.Equal(("300", "303", false), (Shown(w, "B1"), Shown(w, "C1"), e.IsWaiting));
        Type(w, "A1", "4");
        e.SetManualCalculation(false);
        Assert.Equal(("400", "404"), (Shown(w, "B1"), Shown(w, "C1")));
        Type(w, "A1", "5");
        Assert.Equal("505", Shown(w, "C1"));
        e.Undo();
        e.Undo();
        Assert.True(w.ManualCalculation);
        Type(w, "A1", "6");
        // Excel computes before it saves
        using (var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture))
        {
            again.Active.EnsureLoaded();
            Assert.True(again.ManualCalculation);
            Assert.Equal("606", again.Active.Text(0, 2).Text);
        }
        e.SetManualCalculation(false);
        using (var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture)) Assert.False(again.ManualCalculation);
        Assert.DoesNotContain("calcMode", w.Package.ReadText("xl/workbook.xml"));
    }

    [Fact]
    public void The_heading_of_a_table_goes_and_comes_back()
    {
        using var w = New();
        var (e, s) = (w.Editor, w.Active);
        string[] cells = ["Sum", "3", "4", "5"];
        for (var i = 0; i < 4; i++) Type(w, "B" + (i + 2), cells[i]);
        e.CreateTable(s, R("B2:B5"), hasHeader: true);
        Type(w, "D1", "=SUM(Table1[Sum])");
        e.SetFilterCriteria(s, s.Tables[0], 0, new CustomFilter(CompareOp.Greater, "4"));
        e.SetHeaderRow(s, s.Tables[0], false);
        Assert.Equal((R("B3:B5"), false, true, "", "12"), (s.Tables[0].Range, s.Tables[0].HasHeader, s.Tables[0].Filter is null, Shown(w, "B2"), Shown(w, "D1")));
        Assert.False(s.IsRowHidden(2));
        using (var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture))
        {
            again.Active.EnsureLoaded();
            Assert.Equal((R("B3:B5"), false, "Sum"), (again.Active.Tables[0].Range, again.Active.Tables[0].HasHeader, again.Active.Tables[0].Columns[0].Name));
        }
        e.SetHeaderRow(s, s.Tables[0], true);
        Assert.Equal((R("B2:B5"), R("B2:B5"), "Sum"), (s.Tables[0].Range, s.Tables[0].Filter!.Range, Shown(w, "B2")));
        // filter buttons need the heading
        e.SetHeaderRow(s, s.Tables[0], false);
        e.ToggleFilter(s, R("B3"));
        Assert.Equal((true, R("B2:B5")), (s.Tables[0].HasHeader, s.Tables[0].Filter!.Range));
        e.Undo();
        e.Undo();
        // something in the way
        e.SetHeaderRow(s, s.Tables[0], false);
        Type(w, "B2", "note");
        e.SetHeaderRow(s, s.Tables[0], true);
        Assert.Equal((R("B3:B6"), "note", "Sum", "3", "12"), (s.Tables[0].Range, Shown(w, "B2"), Shown(w, "B3"), Shown(w, "B4"), Shown(w, "D1")));
        for (var i = 0; i < 5; i++) e.Undo();
        Assert.Equal((R("B2:B5"), "Sum", true), (s.Tables[0].Range, Shown(w, "B2"), s.IsRowHidden(2)));
    }

    [Fact]
    public void A_copied_sheet_computes_with_its_own_tables()
    {
        using var w = New();
        var (e, s) = (w.Editor, w.Active);
        string[] cells = ["Sum", "3", "4"];
        for (var i = 0; i < 3; i++)
        {
            Type(w, "A" + (i + 1), cells[i]);
            Type(w, "C" + (i + 1), cells[i]);
        }
        e.CreateTable(s, R("A1:A3"), hasHeader: true);
        e.CreateTable(s, R("C1:C3"), hasHeader: true);
        e.SetTotalsRow(s, s.Tables[0], true);
        Type(w, "E1", "=SUM(Table1[Sum])+SUM(Table2[Sum])");
        var copy = e.CopySheet(s, 1);
        Assert.Equal(["Table3", "Table4"], ((IEnumerable<SheetTable>)copy.Tables).Select(t => t.Name));
        Assert.Equal(("SUM(Table3[Sum])+SUM(Table4[Sum])", "SUBTOTAL(109,Table3[Sum])"), (copy.Formula(0, 4), copy.Formula(3, 0)));
        e.SetInput(copy, 1, 0, "10");
        Assert.Equal(("21", "14"), (copy.Text(0, 4).Text, s.Text(0, 4).Text));
    }

    [Fact]
    public void A_sheet_filter_and_a_table_never_share_cells()
    {
        using var w = New();
        var (e, s) = (w.Editor, w.Active);
        for (var i = 1; i <= 4; i++) Type(w, "C" + i, "x" + i);
        for (var i = 1; i <= 4; i++) Type(w, "E" + i, "y" + i);
        e.CreateTable(s, R("C1:C4"), hasHeader: true);
        Assert.Equal(EditError.Table, Assert.Throws<SheetEditException>(() => e.ToggleFilter(s, R("B1:C4"))).Error);
        e.ToggleFilter(s, R("E1:F4"));
        e.SetFilterCriteria(s, null, 0, new ValueFilter(new[] { "y2" }, false));
        Assert.True(s.IsRowHidden(2));
        e.Move(s, R("C1:C4"), s, R("F2").TopLeft);
        Assert.True(s.Filter is null && !s.IsRowHidden(2) && s.Tables[0].Range == R("F2:F5"));
        e.Undo();
        Assert.True(s.Filter is not null && s.IsRowHidden(2) && s.Tables[0].Range == R("C1:C4"));
    }

    [Fact]
    public void Filters_remember_how_their_rows_were_sorted()
    {
        using var w = New();
        var (e, s) = (w.Editor, w.Active);
        string[] cells = ["A;B;C", "3;x;1", "1;y;2", "2;x;3"];
        for (var i = 0; i < 4; i++)
            for (var c = 0; c < 3; c++)
            {
                e.SetInput(s, i + 1, c + 1, cells[i].Split(';')[c]);
                e.SetInput(s, i + 1, c + 6, cells[i].Split(';')[c]);
            }
        e.CreateTable(s, R("B2:D5"), hasHeader: true);
        e.ToggleFilter(s, R("G2:I5"));
        SortMark[] Table() => [.. (IEnumerable<SortMark>)s.Tables[0].Filter!.Sorted];
        SortMark[] Sheet() => [.. (IEnumerable<SortMark>)s.Filter!.Sorted];
        e.Sort(s, R("B2:D5"), [new SortKey(2), new SortKey(1, true)], hasHeader: true);
        e.Sort(s, R("G2:I5"), [new SortKey(8, true)], hasHeader: true, matchCase: true);
        Assert.Equal([new SortMark(1, false), new SortMark(0, true)], Table());
        Assert.Equal([new SortMark(2, true)], Sheet());
        using (var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture))
        {
            again.Active.EnsureLoaded();
            SheetState.AssertSame(w, again);
            Assert.Contains("<autoFilter ref=\"B2:D5\"/><sortState ref=\"B3:D5\"><sortCondition ref=\"C3:C5\"/><sortCondition descending=\"1\" ref=\"B3:B5\"/></sortState><tableColumns", again.Package.ReadText("xl/tables/table1.xml"));
            Assert.Contains("<autoFilter ref=\"G2:I5\"><sortState caseSensitive=\"1\" ref=\"G3:I5\"><sortCondition descending=\"1\" ref=\"I3:I5\"/></sortState></autoFilter>", again.Package.ReadText(again.Active.Part!));
        }
        // columns move, or go with their mark
        e.InsertColumns(s, 2);
        Assert.Equal([new SortMark(2, false), new SortMark(0, true)], Table());
        e.DeleteColumns(s, 3);
        Assert.Equal([new SortMark(0, true)], Table());
        e.Undo();
        e.Undo();
        // another sorting of the same rows
        e.Sort(s, R("B3:D4"), [new SortKey(1)], hasHeader: false);
        Assert.Empty(Table());
        e.Undo();
        Assert.Equal(2, Table().Length);
        e.SetHeaderRow(s, s.Tables[0], false);
        e.SetHeaderRow(s, s.Tables[0], true);
        Assert.Empty(Table());
    }

    /// <summary>A table sorted by Excel keeps its order marks when something else of it changes.</summary>
    [Fact]
    public void Order_marks_of_a_file_are_read_and_kept()
    {
        if (SheetCorpus.Files.FirstOrDefault(f => f.EndsWith("06-filter-table.xlsx", StringComparison.Ordinal)) is not { } file) return;
        using var w = SheetCorpus.Open(file);
        var s = w.Sheets[1];
        s.EnsureLoaded();
        Assert.Equal([new SortMark(1, false), new SortMark(3, true)], (IEnumerable<SortMark>)s.Tables[0].Filter!.Sorted);
        w.Editor.RenameTable(s, s.Tables[0], "Other");
        w.UpdateParts();
        Assert.Contains("<sortState ref=\"B3:G27\"><sortCondition ref=\"C3:C27\"/><sortCondition descending=\"1\" ref=\"E3:E27\"/></sortState>", w.Package.ReadText(s.Tables[0].Part!));
    }

    /// <summary>Asks for the look of the first cell as a view does when it measures.</summary>
    private sealed class LookingMeasurer : ISheetMeasurer
    {
        public double RowHeight(Worksheet sheet, int row) => sheet.Look(row, 0).Style.Font.Size * 2;
        public double ColumnWidth(Worksheet sheet, int column, int fromRow, int toRow) => 1;
    }

    [Fact]
    public void Looks_in_a_table_are_never_out_of_date()
    {
        using var w = New();
        w.Measurer = new LookingMeasurer();
        var (e, s) = (w.Editor, w.Active);
        Type(w, "A1", "x");
        var style = e.CreateStyle("Mine", CellStyle.Default);
        e.CreateTable(s, R("A1:B3"), hasHeader: true);
        e.ApplyNamedStyle(s, [R("A2")], style);
        double Size() => s.Look(1, 0).Style.Font.Size;
        var normal = Size();
        e.SetFormat(s, [R("A2")], x => x with { Font = x.Font with { Size = 20 } });
        Assert.Equal((20.0, 40.0), (Size(), s.RowHeight(1)));
        e.Undo();
        Assert.Equal(normal, Size());
        e.ChangeStyle(style, CellStyle.Default with { Font = CellFont.Default with { Size = 30 } });
        Assert.Equal((30.0, 60.0), (Size(), s.RowHeight(1)));
        e.Undo();
        Assert.Equal(normal, Size());
        e.Redo();
        Assert.Equal(30, Size());
    }

    [Fact]
    public void Merging_keeps_the_first_content()
    {
        using var w = New();
        Type(w, "B2", "x");
        Type(w, "C1", "y");
        w.Editor.ToggleMergeCenter(w.Active, R("A1:C2"));
        Assert.Equal("y", Shown(w, "A1"));
        Assert.Equal(HorizontalAlign.Center, w.Active.Style(0, 0).Alignment.Horizontal);
        Assert.True(w.Active.Value(1, 1).IsEmpty);
        w.Editor.ToggleMergeCenter(w.Active, R("B1"));
        Assert.Equal(0, w.Active.Merges.Count);
        UndoRedo(w);
    }

    [Fact]
    public void Borders_formats_and_whole_columns()
    {
        using var w = New();
        var (e, s) = (w.Editor, w.Active);
        var thin = new BorderLine(LineKind.Thin, SheetColor.Auto);
        e.SetBorders(s, new[] { R("B2:C3") }, BorderEdges.Outline, thin);
        Assert.True(s.Style(1, 1).Border is { Left.IsSet: true, Top.IsSet: true, Right.IsSet: false, Bottom.IsSet: false });
        e.SetBorders(s, new[] { R("D2:D3") }, BorderEdges.Left, new BorderLine(LineKind.Thick, SheetColor.Auto));
        Assert.False(s.Style(1, 2).Border.Right.IsSet); // the new line replaces the neighbour's
        e.ToggleBold(s, new[] { R("F:F") }, new CellRef(0, 5));
        Assert.True(s.Style(500, 5).Font.Bold);
        Type(w, "F7", "x");
        Assert.True(s.Style(6, 5).Font.Bold);
        e.SetFormat(s, new[] { R("3:3") }, x => x with { Fill = CellFill.Solid(SheetColor.Rgb(0xFFFF00)) });
        Assert.True(s.Style(2, 5) is { Font.Bold: true, Fill.Pattern: FillPattern.Solid });
        Assert.True(s.Style(2, 9) is { Font.Bold: false, Fill.Pattern: FillPattern.Solid });
        e.Clear(s, new[] { R("A1:Z20") }, ClearParts.All);
        Assert.False(s.Style(2, 5).Font.Bold);
        Assert.True(s.Style(30, 5).Font.Bold);
        UndoRedo(w);
    }

    [Fact]
    public void Decimals_named_styles_and_sizes()
    {
        using var w = New();
        var (e, s) = (w.Editor, w.Active);
        Type(w, "A1", "1.25");
        e.ChangeDecimals(s, new[] { R("A1") }, default, 1);
        Assert.Equal("1.250", Shown(w, "A1"));
        e.ChangeDecimals(s, new[] { R("A1") }, default, -2);
        Assert.Equal("1.3", Shown(w, "A1"));
        e.SetColumnWidth(s, 1, 2, 20);
        Assert.Equal(145, s.ColumnPixels(1));
        Assert.Equal(64 + 145 + 145, s.ColumnLeft(3));
        Assert.Equal(2, s.ColumnAt(64 + 145));
        e.SetRowHeight(s, 4, 5, 30);
        Assert.Equal(4 * 20 + 40, s.RowTop(5));
        Assert.Equal(5, s.RowAt(4 * 20 + 40));
        e.SetRowsHidden(s, 0, 1, true);
        Assert.Equal(2, s.RowAt(0));
        e.SetColumnsHidden(s, 0, 0, true);
        Assert.Equal(0, s.ColumnPixels(0));
        e.GroupRows(s, 6, 8);
        e.SetRowsCollapsed(s, 6, 8, true);
        Assert.True(s.IsRowHidden(7) && s.IsRowCollapsed(9));
        UndoRedo(w);
    }

    [Fact]
    public void Duplicates_and_text_to_columns()
    {
        using var w = New();
        Column(w, "A1", "a", "b", "A", "c", "b");
        Assert.Equal(2, w.Editor.RemoveDuplicates(w.Active, R("A1:A5"), [0], hasHeader: false));
        Assert.Equal("a|b|c||", Texts(w, "A1:A5"));
        Column(w, "C1", "1;x;\"a;b\"", "2;;z");
        w.Editor.TextToColumns(w.Active, R("C1:C2"), ";");
        Assert.Equal("1|x|a;b|2||z", Texts(w, "C1:E2"));
        UndoRedo(w);
    }

    [Fact]
    public void Validation_and_list_values()
    {
        using var w = New();
        var (e, s) = (w.Editor, w.Active);
        Column(w, "A1", "red", "green");
        e.SetValidation(s, new DataValidation(ValidationKind.List, new[] { R("B1:B5") }) { Formula1 = "$A$1:$A$2", ShowError = true });
        Assert.Equal(["red", "green"], e.ListValues(s, s.Validations[0], new CellRef(0, 1)).Select(v => v.Text));
        Assert.Null(e.BrokenValidation(s, 0, 1, CellValue.Of("green")));
        Assert.NotNull(e.BrokenValidation(s, 0, 1, CellValue.Of("blue")));
        e.SetValidation(s, new DataValidation(ValidationKind.Whole, new[] { R("C1") }) { Formula1 = "1", Formula2 = "10", ShowError = true });
        Assert.Null(e.BrokenValidation(s, 0, 2, CellValue.Of(5.0)));
        Assert.NotNull(e.BrokenValidation(s, 0, 2, CellValue.Of(5.5)));
        Assert.NotNull(e.BrokenValidation(s, 0, 2, CellValue.Of(11.0)));
        UndoRedo(w);
    }

    [Fact]
    public void Conditional_formats_combine_by_priority()
    {
        using var w = New();
        var (e, s) = (w.Editor, w.Active);
        Column(w, "A1", "1", "5", "9", "10");
        e.AddRule(s, new ConditionalFormat(RuleKind.CellIs, new[] { R("A1:A4") }) { Operator = CompareOp.Greater, Formulas = new[] { "4" }, Style = new DiffStyle { Bold = true, FontColor = SheetColor.Rgb(0x00FF00) } });
        e.AddRule(s, new ConditionalFormat(RuleKind.Expression, new[] { R("A1:A4") }) { Formulas = new[] { "A1=MAX($A$1:$A$4)" }, Style = new DiffStyle { FontColor = SheetColor.Rgb(0xFF0000) } });
        Assert.Equal((true, SheetColor.Rgb(0xFF0000)), (s.Look(3, 0).Style.Font.Bold, s.Look(3, 0).Style.Font.Color));
        Assert.Equal((true, SheetColor.Rgb(0x00FF00)), (s.Look(1, 0).Style.Font.Bold, s.Look(1, 0).Style.Font.Color));
        Assert.False(s.Look(0, 0).Style.Font.Bold);
        e.AddRule(s, new ConditionalFormat(RuleKind.ColorScale, new[] { R("A1:A4") })
        {
            ColorScale = new ColorScaleRule(new[] { new RuleThreshold(ThresholdKind.Min), new RuleThreshold(ThresholdKind.Max) }, new[] { SheetColor.Rgb(0xFFFFFF), SheetColor.Rgb(0x000000) }),
        });
        Assert.Equal(0xFFFFFFFF, s.Look(0, 0).Scale!.Value.Value);
        Assert.Equal(0xFF000000, s.Look(3, 0).Scale!.Value.Value);
        e.AddRule(s, new ConditionalFormat(RuleKind.DataBar, new[] { R("A1:A4") }) { DataBar = new DataBarRule(new RuleThreshold(ThresholdKind.AutoMin), new RuleThreshold(ThresholdKind.AutoMax), SheetColor.Rgb(0x638EC6)) });
        Assert.Equal(0.5, s.Look(1, 0).Bar!.To, 6);
        e.AddRule(s, new ConditionalFormat(RuleKind.IconSet, new[] { R("A1:A4") }) { IconSet = new IconSetRule("3Arrows", new[] { new RuleThreshold(ThresholdKind.Percent, "0"), new RuleThreshold(ThresholdKind.Percent, "33"), new RuleThreshold(ThresholdKind.Percent, "67") }) });
        Assert.Equal([0, 1, 2, 2], Enumerable.Range(0, 4).Select(r => s.Look(r, 0).Icon!.Value.Index));
        UndoRedo(w);
    }

    [Fact]
    public void Pictures_go_into_the_file_and_out_again()
    {
        using var w = New();
        var (e, s) = (w.Editor, w.Active);
        var png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");
        e.AddPicture(s, png, ".png", new AnchorPoint(1, 0, 1, 0), 914400, 914400, "a dot");
        using (var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture))
        {
            again.Active.EnsureLoaded();
            Assert.Equal(DrawingKind.Picture, again.Active.Drawings[0].Kind);
            Assert.Equal(png, again.Package.ReadBytes(again.Active.Drawings[0].Target!));
        }
        e.InsertRows(s, 0, 2);
        Assert.Equal(3, s.Drawings[0].Anchor.From.Row);
        e.DeleteDrawing(s, s.Drawings[0]);
        using (var without = OfficePackage.Open(w.ToBytes())) Assert.DoesNotContain(without.PartNames, p => p.Contains("media"));
        e.Undo();
        using var back = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture);
        back.Active.EnsureLoaded();
        Assert.Equal(png, back.Package.ReadBytes(back.Active.Drawings[0].Target!));
    }

    [Fact]
    public void Charts_and_shapes_can_be_read_before_and_after_saving()
    {
        using var w = New();
        var (e, s) = (w.Editor, w.Active);
        Column(w, "A1", "1", "2", "3");
        string Chart(ChartKind kind) => ChartBuilder.Build(new ChartSpec { Kind = kind, Series = [new ChartSeriesData { Name = "x", ValuesFormula = "Sheet1!$A$1:$A$3", Values = [1, 2, 3] }] });
        var anchor = new DrawingAnchor(AnchorKind.TwoCell, new AnchorPoint(2, 0, 1, 0), new AnchorPoint(8, 0, 15, 0), 0, 0);
        void Readable()
        {
            var d = s.Drawings[0];
            Assert.Equal(DrawingKind.Chart, d.Kind);
            Assert.NotNull(w.Package.ReadXml(d.Target!));
            Assert.Equal(d.Target, w.Package.RelById(d.Part!, d.Element!.Descendant("c:chart")!["r:id"])?.Target);
        }
        e.AddChart(s, Chart(ChartKind.Column), anchor, "Chart 1");
        Readable();
        e.AddShape(s, id => ShapeBuilder.SheetShape(NewShape.Ellipse, 0, 0, 914400, 914400, id, "Ellipse", "hi"), anchor with { To = new AnchorPoint(4, 0, 5, 0) });
        Assert.Equal(DrawingKind.Shape, s.Drawings[1].Kind);
        e.Undo();
        e.Undo();
        Assert.Equal(0, s.Drawings.Count);
        using (var none = OfficePackage.Open(w.ToBytes())) Assert.DoesNotContain(none.PartNames, p => p.Contains("chart") || p.Contains("drawing"));
        e.Redo();
        Readable(); // although a saving put the part aside
        e.Redo();
        using (var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture))
        {
            SheetState.AssertSame(w, again);
            Assert.Single(again.Package.PartNames, p => p.StartsWith("xl/charts/chart", StringComparison.Ordinal));
            Assert.Single(again.Package.PartNames, p => p.StartsWith("xl/drawings/drawing", StringComparison.Ordinal));
        }
        Readable();
        e.ReplaceChart(s, s.Drawings[0], Chart(ChartKind.Pie));
        Readable();
        Assert.NotNull(w.Package.ReadXml(s.Drawings[0].Target!)!.Descendant("c:pieChart"));
        w.ToBytes();
        e.Undo();
        Readable();
        Assert.NotNull(w.Package.ReadXml(s.Drawings[0].Target!)!.Descendant("c:barChart"));
        e.RenameSheet(s, "Data");
        e.InsertRows(s, 0, 2);
        Assert.Contains("Data!$A$3:$A$5", w.ChartXml(s.Drawings[0].Target!));
        var copy = e.CopySheet(s, 1);
        Assert.Contains("'Data (2)'!$A$3:$A$5", w.ChartXml(copy.Drawings[0].Target!));
        w.ToBytes();
        Assert.Contains("Data!$A$3:$A$5", w.Package.ReadText(s.Drawings[0].Target!));
        Assert.Contains("'Data (2)'!$A$3:$A$5", w.Package.ReadText(copy.Drawings[0].Target!));
        e.Undo();
        e.Undo();
        Assert.Contains("Data!$A$1:$A$3", w.ChartXml(s.Drawings[0].Target!));
        e.DeleteDrawing(s, s.Drawings[0]);
        w.ToBytes();
        e.Undo();
        Readable();
    }

    [Fact]
    public void Undo_after_saving_restores_the_file_too()
    {
        using var w = New();
        Column(w, "A1", "1", "2", "3", "4", "5");
        using var first = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture);
        w.Editor.MarkSaved();
        w.Editor.DeleteRows(w.Active, 1, 2);
        Assert.True(w.Editor.IsModified);
        w.ToBytes();
        w.Editor.Undo();
        Assert.False(w.Editor.IsModified);
        using var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture);
        SheetState.AssertSame(first, again);
    }

    [Fact]
    public void Csv_has_the_shown_texts()
    {
        using var w = New();
        Type(w, "A1", "a,b");
        Type(w, "B1", "1/31/2024");
        Type(w, "B2", "say \"hi\"");
        Assert.Equal("\"a,b\",1/31/2024\r\n,\"say \"\"hi\"\"\"\r\n", w.Active.ToCsv(','));
    }
}

/// <summary>The immutable list all parts of a sheet are kept in.</summary>
public class SeqTests
{
    [Fact]
    public void Collection_expressions_keep_their_items()
    {
        int[] more = [2, 3];
        Seq<int> a = [1, .. more], none = [];
        Assert.Equal([1, 2, 3], (IEnumerable<int>)a);
        Assert.Equal(0, none.Count);
        Assert.Equal(a, Seq<int>.Of([1, 2, 3]));
        var rule = new ConditionalFormat(RuleKind.CellIs, [new CellRange(0, 0, 1, 1)]) { Formulas = ["1"] };
        Assert.Equal((1, "1"), (rule.Ranges.Count, rule.Formulas[0]));
    }
}
