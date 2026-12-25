using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Office.Tests.Sheet;

/// <summary>Faults found in long sequences of steps, each in its shortest form.</summary>
public class SequencesTests
{
    private static CellRange R(string s) => CellRange.Parse(s)!.Value;

    private static (Workbook Book, WorkbookEditor Editor, Worksheet Sheet) New(params (string Cell, string Input)[] cells)
    {
        var w = Workbook.New(SheetCulture.English);
        foreach (var (cell, input) in cells) w.Editor.SetInput(w.Active, R(cell).Top, R(cell).Left, input);
        return (w, w.Editor, w.Active);
    }

    private static string Values(Worksheet s, string range) => string.Join("|", Enumerable.Range(R(range).Top, R(range).Rows).SelectMany(r => Enumerable.Range(R(range).Left, R(range).Columns).Select(c => s.Value(r, c).ToString())));

    [Fact]
    public void A_value_in_the_way_of_a_spill_comes_back()
    {
        var (w, e, s) = New(("A1", "=SEQUENCE(3)"));
        using var _ = w;
        e.SetInput(s, 1, 0, "7");
        Assert.Equal("#SPILL!|7|", Values(s, "A1:A3"));
        e.Clear(s, new[] { R("A2") });
        Assert.Equal("1|2|3", Values(s, "A1:A3"));
        e.Undo();
        Assert.Equal("#SPILL!|7|", Values(s, "A1:A3"));
        e.Redo();
        Assert.Equal("1|2|3", Values(s, "A1:A3"));
    }

    [Fact]
    public void Formats_on_a_spill_are_taken_back_alone()
    {
        var (w, e, s) = New(("A1", "=SEQUENCE(3)"));
        using var _ = w;
        e.ToggleBold(s, new[] { R("A1:A3") }, default);
        e.Undo();
        Assert.Equal(("1|2|3", R("A1:A3")), (Values(s, "A1:A3"), s.Arrays[0]));
        e.Redo();
        Assert.True(s.Style(2, 0).Font.Bold);
        Assert.Equal("1|2|3", Values(s, "A1:A3"));
    }

    /// <summary>A money format without its code in the file would show the money of whoever opens it.</summary>
    [Fact]
    public void Money_stays_the_same_money_in_another_country()
    {
        using var w = Workbook.New(SheetCulture.Polish);
        w.Editor.SetInput(w.Active, 0, 0, "5 zł");
        w.Editor.SetInput(w.Active, 1, 0, "=-PMT(0;1;5)");
        using var there = Workbook.Open(OfficePackage.Open(w.ToBytes()), SheetCulture.English);
        there.LoadAllAsync().GetAwaiter().GetResult();
        Assert.Equal(("5 zł", "5.00 zł"), (there.Active.Text(0, 0).Text.Replace('\u00A0', ' '), there.Active.Text(1, 0).Text.Replace('\u00A0', ' ')));
    }

    [Fact]
    public void A_column_of_conditions_is_sorted()
    {
        var (w, e, s) = New(("A1", "3"), ("A2", "1"), ("A3", "2"), ("B1", "=IF(A1>1,A1*10,0)"), ("B2", "=IF(A2>1,A2*10,0)"), ("B3", "=IF(A3>1,A3*10,0)"));
        using var _ = w;
        Assert.True(e.Sort(s, R("A1:B3"), [new SortKey(0)], false).Done);
        Assert.Equal("1|0|2|20|3|30", Values(s, "A1:B3"));
        Assert.Equal("IF(A1>1,A1*10,0)", s.Formula(0, 1));
        e.Undo();
        Assert.Equal("3|30|1|0|2|20", Values(s, "A1:B3"));
    }

    [Fact]
    public void The_same_formula_on_a_copied_sheet_reads_its_own_cells()
    {
        var (w, e, s) = New(("A1", "1"), ("A2", "2"), ("A3", "3"), ("A4", "4"), ("C9", "=IF(A2>0,A2*10,0)"));
        using var _ = w;
        var copy = e.CopySheet(s, 1);
        e.DeleteRows(s, 5, 1);
        e.RecalculateAll();
        Assert.Equal(("20", "20"), (Values(s, "C8:C8"), Values(copy, "C9:C9")));
    }

    /// <summary>"Suma" is SUM in Polish, but a name nobody defined is an error in every language.</summary>
    [Fact]
    public void A_name_like_a_function_is_unknown()
    {
        var (w, _, s) = New(("A1", "=Suma"));
        using var _1 = w;
        Assert.Equal("#NAME?", Values(s, "A1:A1"));
    }

    [Fact]
    public void Names_that_lose_cells_give_new_results()
    {
        var (w, e, s) = New(("A1", "1"), ("A2", "2"), ("A3", "3"), ("C9", "=SUM(Data)"));
        using var _ = w;
        e.SetName(new DefinedName("Data", "Sheet1!$A$1:$A$3"));
        e.SetName(new DefinedName("Twice", "Data*2"));
        e.SetInput(s, 9, 2, "=SUM(Twice)");
        Assert.Equal("6|12", Values(s, "C9:C10"));
        e.DeleteRows(s, 1, 1);
        Assert.Equal("4|8", Values(s, "C8:C9"));
        e.Undo();
        Assert.Equal("6|12", Values(s, "C9:C10"));
    }

    [Theory]
    [InlineData("rows")]
    [InlineData("cells")]
    [InlineData("sheet")]
    public void Formulas_lose_a_table_that_is_deleted(string how)
    {
        var (w, e, s) = New(("A1", "n"), ("A2", "1"), ("A3", "2"));
        using var _ = w;
        e.CreateTable(s, R("A1:A3"), true);
        var other = e.AddSheet(1);
        e.SetInput(other, 0, 0, "=SUM(Table1[n])");
        Assert.Equal("3", other.Value(0, 0).ToString());
        if (how == "rows") e.DeleteRows(s, 0, 3);
        else if (how == "cells") e.DeleteCells(s, R("A1:A3"), true);
        else e.DeleteSheet(s);
        Assert.Equal(("SUM(#REF!)", "#REF!"), (other.Formula(0, 0), other.Value(0, 0).ToString()));
        e.Undo();
        Assert.Equal(("SUM(Table1[n])", "3"), (other.Formula(0, 0), other.Value(0, 0).ToString()));
        Assert.Throws<FormulaException>(() => e.SetInput(other, 1, 0, "=SUM(Nowhere[n])"));
        Assert.Throws<FormulaException>(() => e.SetInput(other, 1, 0, "=[@n]"));
    }

    [Fact]
    public void New_rows_of_a_table_compute()
    {
        var (w, e, s) = New(("A1", "n"), ("B1", "twice"), ("A2", "1"), ("A3", "2"));
        using var _ = w;
        e.CreateTable(s, R("A1:B3"), true);
        e.SetInput(s, 1, 1, "=[@n]*2");
        e.AddRule(s, new ConditionalFormat(RuleKind.Expression, new[] { R("A2:B3") }) { Formulas = new[] { "$A2>1" }, Style = new DiffStyle { Italic = true } });
        Assert.Equal("4", s.Value(2, 1).ToString());
        e.SetInput(s, 3, 0, "5");
        Assert.Equal("10", s.Value(3, 1).ToString());
        Assert.True(s.Rules[0].Ranges.Contains(R("A2:B4")));
        e.InsertRows(s, 2);
        e.SetInput(s, 2, 0, "7");
        Assert.Equal("2|14|4|10", Values(s, "B2:B5"));
    }
}
