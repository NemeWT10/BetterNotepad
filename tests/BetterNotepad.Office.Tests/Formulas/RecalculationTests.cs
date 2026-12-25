using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Office.Tests.Formulas;

/// <summary>What is computed again after a change, and in which order.</summary>
public class RecalculationTests
{
    private static (FakeWorkbook Book, CalcEngine Engine) Open(params string[] cells) => Open(null, cells);

    /// <summary>Cells as "A1=5", "B1==A1*2" or, spilling, "C1#=A1:A3".</summary>
    private static (FakeWorkbook Book, CalcEngine Engine) Open(CalcOptions? options, params string[] cells)
    {
        var book = new FakeWorkbook("Sheet1", "Data");
        foreach (var c in cells) Put(book, c);
        var engine = new CalcEngine(book, options);
        engine.RecalculateAll();
        return (book, engine);
    }

    private static string Put(FakeWorkbook book, string cell)
    {
        var at = cell.IndexOf('=');
        var address = cell[..at];
        var dynamic = address.EndsWith('#');
        address = address.TrimEnd('#');
        var text = cell[(at + 1)..];
        book.Set(address, text.Length == 0 ? null : text[0] == '=' ? text : double.TryParse(text, System.Globalization.CultureInfo.InvariantCulture, out var d) ? d : text, dynamic ? FormulaMode.Dynamic : FormulaMode.Normal);
        return address;
    }

    private static void Edit(FakeWorkbook book, CalcEngine engine, string cell)
    {
        var (sheet, at) = book.Where(Put(book, cell));
        engine.CellChanged(sheet, at.Row, at.Column);
        engine.Recalculate();
    }

    private static string Show(FakeWorkbook book, string addresses) => string.Join(' ', addresses.Split(' ').Select(a => book.Get(a) is { IsEmpty: false } v ? v.ToString() : "-"));

    [Fact]
    public void NothingIsReadBeforeTheFirstChange()
    {
        var book = new FakeWorkbook().Set("A1", 1).Set("B1", "=A1+1");
        var engine = new CalcEngine(book);
        Assert.False(engine.IsBuilt);
        Assert.Equal(0, book.Writes);
        Assert.Equal("3", engine.Evaluate("=A1+2", 0, 5, 5).ToString());
        Assert.False(engine.IsBuilt);
        Edit(book, engine, "A1=5");
        Assert.True(engine.IsBuilt);
        Assert.Equal("6", Show(book, "B1"));
    }

    [Fact]
    public void OnlyWhatDependsOnTheChangeIsComputed()
    {
        var (book, engine) = Open("A1=1", "A2=2", "B1==A1*10", "B2==A2*10", "C1==B1+B2", "D1==SUM(A1:A2)", "E1==5");
        book.Writes = 0;
        Edit(book, engine, "A1=3");
        Assert.Equal("30 20 50 5 5", Show(book, "B1 B2 C1 D1 E1"));
        Assert.Equal(3, book.Writes);
        Edit(book, engine, "B2==A2*100");
        Assert.Equal("200 230", Show(book, "B2 C1"));
        Edit(book, engine, "B2=");
        Assert.Equal("- 30", Show(book, "B2 C1"));
        Assert.Equal(4, engine.FormulaCount);
    }

    [Fact]
    public void ReversedAndLongChainsAreComputedInOrder()
    {
        var book = new FakeWorkbook();
        const int n = 20000;
        for (var i = 0; i < n; i++) book.Set(new CellRef(i, 0).ToString(), $"=A{i + 2}+1");
        book.Set(new CellRef(n, 0).ToString(), 1);
        var engine = new CalcEngine(book);
        engine.RecalculateAll();
        Assert.Equal((n + 1).ToString(), Show(book, "A1"));
        Edit(book, engine, $"A{n + 1}=5");
        Assert.Equal((n + 5).ToString(), Show(book, "A1"));
        Assert.Empty(engine.CircularReferences);
    }

    [Fact]
    public void SheetsNamesTablesAndWholeColumnsAreFollowed()
    {
        var (book, engine) = Open("Data!A1=1", "A1==Data!A1+1", "B1==SUM(Data!A:A)", "C1==SUM(Sheet1:Data!A1)", "D1==Total*2", "E1==SUM(Data!1:1)");
        book.Names["Total"] = "Data!$A$1:$A$3";
        engine.StructureChanged();
        engine.Recalculate();
        Edit(book, engine, "Data!A1=7");
        Assert.Equal("8 7 15 7", Show(book, "A1 B1 C1 E1"));
        Edit(book, engine, "D1==SUM(Total)");
        Edit(book, engine, "Data!A3=10");
        Assert.Equal("17 17", Show(book, "B1 D1"));
        book.Tables.Add(new TableInfo("T", 1, CellRange.Parse("C1:D3")!.Value, ["x", "y"], true, false));
        engine.StructureChanged();
        Edit(book, engine, "F1==SUM(T[y])");
        Edit(book, engine, "Data!D3=4");
        Assert.Equal("4", Show(book, "F1"));
    }

    [Theory]
    [InlineData("A1==A1", "A1")]
    [InlineData("A1==A1+1", "A1")]
    [InlineData("A1==B1 B1==A1", "A1 B1")]
    [InlineData("A1==B1+1 B1==C1+1 C1==A1+1", "A1 B1 C1")]
    [InlineData("C1==A1+1 B1==C1+1 A1==B1+1", "A1 B1 C1")]
    [InlineData("A1==SUM(A1:A5)", "A1")]
    [InlineData("A3==SUM(B1:B5) B2==A3*2", "A3 B2")]
    [InlineData("A1==B1+C1 B1==A1 C1==A1", "A1 B1 C1")]
    [InlineData("A1==B1 B1==C1+D1 C1==B1 D1==A1", "A1 B1 C1 D1")]
    [InlineData("A1==B1 B1==C1 C1==D1+B1 D1==E1 E1==C1+A1", "A1 B1 C1 D1 E1")]
    public void EveryMemberOfACircleIsZeroAndNamed(string cells, string circle)
    {
        var (book, engine) = Open([.. cells.Split(' '), "H1=5", "H2==A1+A3+1", "H3==H1+1"]);
        Assert.Equal(circle, string.Join(' ', engine.CircularReferences.Select(a => new CellRef(a.Row, a.Column).ToString()).Order()));
        Assert.All(circle.Split(' '), a => Assert.Equal("0", Show(book, a)));
        Assert.Equal("1 6", Show(book, "H2 H3"));
        // Breaking the circle at any member heals all of it.
        foreach (var member in circle.Split(' '))
        {
            var formula = book.At(0, CellRef.Parse(member)!.Value.Row, CellRef.Parse(member)!.Value.Column).Formula;
            Edit(book, engine, member + "=1");
            var left = engine.CircularReferences.Count;
            Assert.True(left < circle.Split(' ').Length);
            Edit(book, engine, member + "==" + formula);
            Assert.Equal(circle.Split(' ').Length, engine.CircularReferences.Count);
        }
    }

    [Fact]
    public void ACircleInABranchNotTakenIsNone()
    {
        var (book, engine) = Open("A1=0", "B1==IF(A1=1,B1,7)", "C1==IF(A1=0,D1,1)", "D1==IF(A1=1,C1,3)");
        Assert.Equal("7 3 3", Show(book, "B1 C1 D1"));
        Assert.Empty(engine.CircularReferences);
        Edit(book, engine, "A1=1");
        Assert.Equal("0 1 1", Show(book, "B1 C1 D1"));
        Assert.Single(engine.CircularReferences);
    }

    [Fact]
    public void WorkbooksThatIterateComputeTheirCircles()
    {
        var book = new FakeWorkbook { Iteration = new Iteration(100, 0.001) };
        book.Set("A1", "=B1/2+1").Set("B1", "=A1").Set("C1", "=C1+1").Set("D1", "=A1*10");
        var engine = new CalcEngine(book);
        engine.RecalculateAll();
        Assert.Equal(2, book.Get("A1").Number, 2);
        Assert.Equal("100", Show(book, "C1"));
        Assert.Equal(book.Get("A1").Number * 10, book.Get("D1").Number, 9);
    }

    [Fact]
    public void SpillsGrowShrinkAndAreFollowed()
    {
        var (book, engine) = Open("A1=3", "B1#==SEQUENCE(A1)", "C1==SUM(B1:B9)", "D1==SUM(B1#)", "E1==B3+1", "F1#==B1#*2");
        Assert.Equal("1 2 3 - 6 6 4 6", Show(book, "B1 B2 B3 B4 C1 D1 E1 F3"));
        Edit(book, engine, "A1=4");
        Assert.Equal("4 10 10 8", Show(book, "B4 C1 D1 F4"));
        Edit(book, engine, "A1=2");
        Assert.Equal("1 2 - - 3 3 1 4 -", Show(book, "B1 B2 B3 B4 C1 D1 E1 F2 F3"));
        Edit(book, engine, "A1=1");
        Assert.Equal("1 - 1 1 2 -", Show(book, "B1 B2 C1 D1 F1 F2"));
    }

    [Fact]
    public void ABlockedSpillWaitsForItsPlace()
    {
        var (book, engine) = Open("B3=x", "B1#==SEQUENCE(4)", "C1==SUM(B1:B9)", "D1==COUNT(B1#)");
        Assert.Equal("#SPILL! - x #SPILL!", Show(book, "B1 B2 B3 C1"));
        book.Type("B3", null, engine);
        Assert.Equal("1 2 3 4 10 4", Show(book, "B1 B2 B3 B4 C1 D1"));
        book.Type("B2", 50, engine);
        Assert.Equal("#SPILL! 50 - - #SPILL!", Show(book, "B1 B2 B3 B4 C1"));
        book.Type("B2", null, engine);
        Assert.Equal("1 2 3 4 10", Show(book, "B1 B2 B3 B4 C1"));
        // A formula put into the spill blocks it as well.
        book.Type("B4", "=1+1", engine);
        Assert.Equal("#SPILL! - - 2", Show(book, "B1 B2 B3 B4"));
    }

    [Fact]
    public void ASpillMakesRoomForAnother()
    {
        var (book, engine) = Open("A1=3", "A2=2", "C1#==SEQUENCE(A1)", "B3#==SEQUENCE(1,A2)");
        Assert.Equal("#SPILL!", Show(book, "B3"));
        Edit(book, engine, "A1=2");
        Assert.Equal("1 2 1 2", Show(book, "C1 C2 B3 C3"));
        Edit(book, engine, "A1=3");
        Assert.Equal("#SPILL! - 1 2", Show(book, "C1 C2 B3 C3"));
        Edit(book, engine, "B3=");
        book.Set("C3", null);
        engine.CellChanged(0, 2, 2);
        engine.Recalculate();
        Assert.Equal("1 2 3", Show(book, "C1 C2 C3"));
    }

    [Fact]
    public void ASpillThatReadsItselfIsACircle()
    {
        var (book, engine) = Open("A1#==SEQUENCE(COUNT(A2:A9)+2)", "C1#==SEQUENCE(D1+3)", "D1==C2", "E1==5");
        Assert.Equal("0 - 0 -", Show(book, "A1 A2 C1 C2"));
        Assert.Contains(new CellAddress(0, 0, 0), engine.CircularReferences);
        Assert.Contains(new CellAddress(0, 0, 2), engine.CircularReferences);
        Edit(book, engine, "D1=0");
        Assert.Equal("1 2 3", Show(book, "C1 C2 C3"));
    }

    [Fact]
    public void ArrayFormulasFillTheirRange()
    {
        var book = new FakeWorkbook().Set("A1", 1).Set("A2", 2).Set("B1", "=A1:A2*10", FormulaMode.Array, "B1:B3").Set("C1", "=SUM(B1:B2)");
        var engine = new CalcEngine(book);
        engine.RecalculateAll();
        Assert.Equal("10 20 #N/A 30", Show(book, "B1 B2 B3 C1"));
        Edit(book, engine, "A2=5");
        Assert.Equal("50 60", Show(book, "B2 C1"));
    }

    [Fact]
    public void VolatileFormulasFollowTheClockAndWhatTheyPointAt()
    {
        var now = new DateTime(2024, 1, 1);
        var (book, engine) = Open(new CalcOptions { Clock = () => now }, "A1==TODAY()", "B1==A1+1", "C1=E5", "D1==INDIRECT(C1)", "E1==OFFSET(E4,1,0)", "E5=9", "G1=1", "H1==G1");
        Assert.Equal("45292 45293 9 9", Show(book, "A1 B1 D1 E1"));
        now = new DateTime(2024, 1, 2);
        book.Writes = 0;
        engine.Recalculate();
        Assert.Equal("45293 45294", Show(book, "A1 B1"));
        Assert.Equal(4, book.Writes);
        Edit(book, engine, "E5==G1+4");
        Assert.Equal("5 5", Show(book, "D1 E1"));
        Edit(book, engine, "C1=D1");
        Assert.Equal("0", Show(book, "D1"));
        Assert.Contains(new CellAddress(0, 0, 3), engine.CircularReferences);
    }

    [Fact]
    public void ACancelledRunIsFinishedByTheNext()
    {
        var book = new FakeWorkbook();
        book.Set("A1", 1);
        for (var i = 2; i <= 3000; i++) book.Set($"A{i}", $"=A{i - 1}+1");
        var engine = new CalcEngine(book);
        using var cancel = new CancellationTokenSource();
        cancel.Cancel();
        Assert.Throws<OperationCanceledException>(() => engine.RecalculateAll(cancel.Token));
        Assert.True(engine.PendingCount > 0);
        Edit(book, engine, "A1=2");
        Assert.Equal(0, engine.PendingCount);
        Assert.Equal("3001", Show(book, "A3000"));
        // Long loops of a LAMBDA can be stopped too: here the formula itself says when, by asking for the time.
        using var soon = new CancellationTokenSource();
        var asked = 0;
        engine = new CalcEngine(book, new CalcOptions { Clock = () => { if (++asked == 1000) soon.Cancel(); return new DateTime(2026, 1, 1); } });
        engine.RecalculateAll();
        book.Set("C1", "=SUM(MAKEARRAY(1000,1000,LAMBDA(r,c,r*c+0*NOW())))");
        engine.CellChanged(0, 0, 2);
        var ex = Record.Exception(() => engine.Recalculate(soon.Token));
        Assert.True(ex is OperationCanceledException, Show(book, "C1"));
        Assert.InRange(asked, 1000, 200_000);
        Assert.Equal(1, engine.PendingCount);
    }

    [Fact]
    public void WhatCannotBeComputedKeepsItsResult()
    {
        var book = new FakeWorkbook().Set("A1", 1).Set("B1", "=[1]Other!A1+A1").Set("C1", "=GETPIVOTDATA(\"x\",A1)").Set("D1", "=B1+C1+A1");
        book.At(0, 0, 1).Value = CellValue.Of(40.0);
        book.At(0, 0, 2).Value = CellValue.Of(2.0);
        var engine = new CalcEngine(book);
        engine.RecalculateAll();
        Assert.Equal("40 2 43", Show(book, "B1 C1 D1"));
        Edit(book, engine, "A1=8");
        Assert.Equal("40 2 50", Show(book, "B1 C1 D1"));
        Edit(book, engine, "E1==NOTHING(1)");
        Assert.Equal("#NAME?", Show(book, "E1"));
    }

    [Fact]
    public void HidingRowsConcernsOnlySubtotals()
    {
        var (book, engine) = Open("A1=1", "A2=2", "A3=3", "B1==SUBTOTAL(109,A1:A3)", "C1==SUM(A1:A3)", "D1==B1*2");
        book.Hidden.Add((0, 1));
        book.Writes = 0;
        engine.RowsHidden(0, 1, 1);
        engine.Recalculate();
        Assert.Equal("4 6 8", Show(book, "B1 C1 D1"));
        Assert.Equal(2, book.Writes);
    }

    [Fact]
    public void RunningTotalsAreSummedOnce()
    {
        var book = new FakeWorkbook();
        const int n = 3000;
        for (var i = 1; i <= n; i++) book.Set($"A{i}", (double)i).Set($"B{i}", $"=SUM($A$1:A{i})").Set($"C{i}", $"=MAX(A$1:A{i})");
        var engine = new CalcEngine(book);
        engine.RecalculateAll();
        Assert.Equal($"{n * (n + 1) / 2} {n} 6", Show(book, $"B{n} C{n} B3"));
        Edit(book, engine, "A1=2");
        Assert.Equal($"{n * (n + 1) / 2 + 1} 7", Show(book, $"B{n} B3"));
        Edit(book, engine, "A2=#N/A");
        Assert.Equal("2 #N/A #N/A", Show(book, $"B1 B2 B{n}"));
    }

    [Fact]
    public void VeryLongFormulasDoNotNeedADeepStack()
    {
        var sum = string.Join('+', Enumerable.Repeat("1", 16000));
        var (book, engine) = Open("A1==" + sum, "A2==LEN(" + string.Join('&', Enumerable.Repeat("A3", 8000)) + ")", "A3=x");
        Assert.Equal("16000 8000", Show(book, "A1 A2"));
        Assert.Equal(sum, FormulaText.Print(Parser.Parse(sum)));
        Assert.Equal(sum, FormulaText.ToFile(sum, FormulaLocale.PolishDefault));
        Assert.Throws<FormulaException>(() => Parser.Parse("1" + new string('%', 5000)));
        Assert.Throws<FormulaException>(() => Parser.Parse(new string('-', 5000) + "1"));
        Assert.Throws<FormulaException>(() => Parser.Parse(new string('(', 5000) + "1" + new string(')', 5000)));
    }

    [Fact]
    public void FilledFormulasCanBeGivenAsTemplates()
    {
        // The template reads one row above: in row 1 that is outside of the sheet, so there the cell's own text counts.
        var book = new FakeWorkbook { Templates = true };
        for (var i = 1; i <= 50; i++) book.Set($"A{i}", (double)i).Set($"B{i}", i == 1 ? "=#REF!+$A$1" : $"=A{i - 1}+$A$1");
        var engine = new CalcEngine(book);
        engine.RecalculateAll();
        Assert.Equal("#REF! 2 50", Show(book, "B1 B2 B50"));
        Edit(book, engine, "A2=100");
        Assert.Equal("2 101 4", Show(book, "B2 B3 B4"));
        Assert.Equal(50, engine.FormulaCount);
    }

    [Fact]
    public void ALambdaMayCallItselfByName()
    {
        var book = new FakeWorkbook().Set("A1", "=Fact(150)/Fact(149)").Set("A2", "=Loop(1)").Set("A3", "=Again");
        book.Names["Fact"] = "LAMBDA(n,IF(n<2,1,n*Fact(n-1)))";
        book.Names["Loop"] = "LAMBDA(n,Loop(n+1))";
        book.Names["Again"] = "Again+1";
        var engine = new CalcEngine(book);
        engine.RecalculateAll();
        Assert.Equal("150 #NUM! #NAME?", Show(book, "A1 A2 A3"));
    }
}
