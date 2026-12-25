using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Editing;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Office.Tests.Formulas;

/// <summary>Faults found by comparing with Excel, one line for each: what the real program gave for the formula over the workbook of <see cref="AskedBook"/>.</summary>
public class FoundTests
{
    [Theory]
    // rounding noise is only cleaned at the end of a formula
    [InlineData("0.1+0.2-0.3", "0")]
    [InlineData("(0.1+0.2-0.3)", "5.551115123125783E-17")]
    [InlineData("0.1+0.2-0.3+0", "5.551115123125783E-17")]
    [InlineData("1.2-1.1-0.1", "-1.3877787807814457E-16")]
    [InlineData("2.2250738585072E-308/2", "0")]
    // the left side is read first
    [InlineData("\"x\"+1/0", "#VALUE!")]
    [InlineData("MIN(Data!C1:C10,1/0)", "#DIV/0!")]
    // an empty text is not an empty cell; numbers written as text are found by the number
    [InlineData("COUNTIF(Data!B1:B10,\"<>\")", "9")]
    [InlineData("COUNTIF(Data!B1:B10,\"=\")", "1")]
    [InlineData("COUNTIF(Data!C1:C10,\"1,5\")", "2")]
    [InlineData("COUNTIF(Data!C1:C10,45366)", "1")]
    [InlineData("COUNTIF(Data!C1:C10,\"<>1\")", "9")]
    [InlineData("SUMIF(Data!C1:C10,\"1,5\",Data!D1:D10)", "21")]
    // names of several ranges, columns with brackets in their name
    [InlineData("SUM(Dwa)", "5")]
    [InlineData("AREAS(Dwa)", "2")]
    [InlineData("INDEX(Dwa,2,1,1)", "-3")]
    [InlineData("SUBTOTAL(9,Dwa)", "5")]
    [InlineData("SUM(Towar[Ilość]*Towar[Cena '[zł']])", "82.5")]
    // references without empty edges
    [InlineData("SUM(Data!A:.A)", "167.6")]
    [InlineData("ROWS(Data!A1:.A20)", "10")]
    [InlineData("ROWS(Data!P1.:.P100)", "10")]
    [InlineData("COLUMNS(Data!1:.1)", "25")]
    [InlineData("Data!L1:.L10", "#REF!")]
    // parameters left out
    [InlineData("LAMBDA(x,[y],x+y)(5)", "5")]
    [InlineData("LAMBDA(x,[y],IF(ISOMITTED(y),\"brak\",y))(5,)", "\"brak\"")]
    [InlineData("TEXTJOIN(,TRUE,\"a\",\"b\")", "\"ab\"")]
    [InlineData("TEXTBEFORE(\"abc\",)", "\"\"")]
    // texts among conditions are errors of their own cell
    [InlineData("SUM(IFERROR(IF(Data!C1:C10,1,2),0))", "7")]
    // numbers in texts
    [InlineData("NUMBERVALUE(\"15.03.2024\")", "45366")]
    [InlineData("NUMBERVALUE(\"5,50 zł\",\",\")", "5.5")]
    [InlineData("NUMBERVALUE(\"1.000,5\")", "#VALUE!")]
    [InlineData("NUMBERVALUE(\"3.5%\")", "461.45")]
    // tails
    [InlineData("CHISQ.DIST.RT(1000,10)", "1.8702907209160025E-208")]
    [InlineData("T.DIST.RT(50,3)", "8.808576020635977E-06")]
    [InlineData("EXPON.DIST(1E-10,1,TRUE)", "9.999999999500001E-11")]
    [InlineData("ERFC(0.5)", "0.4795001221869535")]
    [InlineData("GAMMALN(1)", "0")]
    // functions that only checked cells of a list for numbers
    [InlineData("GCD(Data!P1:P10)", "#VALUE!")]
    [InlineData("CHISQ.TEST(Data!P1:P10,Data!H1:H10)", "0.06133744602342755")]
    [InlineData("SUMPRODUCT(Data!D1:D10,Data!H1:H10,Data!C6,Data!A1:A10)", "#N/A")]
    // money
    [InlineData("VDB(2400,300,10,2.3,6.7)", "899.7548851199999")]
    [InlineData("PV(-1,10,100)", "#DIV/0!")]
    [InlineData("IPMT(1E+10,3,3,8000)", "-79999999992000")]
    [InlineData("CONVERT(1,\"eV\",\"J\")", "1.602176487E-19")]
    // new here
    [InlineData("USDOLLAR(1234.567)", "\"1 234,57 zł\"")]
    [InlineData("BAHTTEXT(1)", "\"หนึ่งบาทถ้วน\"")]
    [InlineData("FILTERXML(\"<a><b>1</b><b>2</b><b>x</b></a>\",\"//b\")", "{1;2;\"x\"}")]
    [InlineData("FILTERXML(\"<a><b k=\"\"v\"\">1</b></a>\",\"//b/@k\")", "\"v\"")]
    [InlineData("FILTERXML(\"<a><b>1</b>\",\"//b\")", "#VALUE!")]
    [InlineData("ECMA.CEILING(1.5,1)", "2")]
    [InlineData("THAIDIGIT(\"123\")", "#VALUE!")]
    [InlineData("DATESTRING(45366)", "#N/A")]
    public void AsInExcel(string formula, string expected)
    {
        using var w = AskedBook.Open();
        var actual = Asked.Escape(CaseRunner.Show(new CalcEngine(w, CaseRunner.Options).Evaluate(formula, w.SheetIndex("F"), 0, 0, true)));
        Assert.True(Asked.Matches(expected, actual), $"{actual}, Excel {expected}");
    }

    /// <summary>
    /// Formulas typed as whole ranges computed with ("SUM(A1:A3*2)") are dynamic, as in Excel; none may be missed, it would be computed for one row only.
    /// Some more than in Excel do no harm: they give the same.
    /// </summary>
    [Fact]
    public void TypedFormulasAreDynamicWhereExcelMakesThemSo()
    {
        var wrong = new List<string>();
        var more = new List<string>();
        foreach (var line in File.ReadLines(Path.Combine(Asked.Folder(), "Asked", "marks.txt")))
        {
            // A name of the workbook that is also the Polish name of a function ("Silnia") is read as the function.
            if (line[0] == '#' || line.Contains("Silnia")) continue;
            var f = line.Split('\t');
            if (SpillAnalysis.IsDynamic(f[1]) == (f[0] == "dynamic")) continue;
            (f[0] == "dynamic" ? wrong : more).Add(f[1]);
        }
        Assert.True(wrong.Count == 0, string.Join('\n', wrong));
        Assert.Equal(["WEEKNUM(Data!F1:F3)"], more.Order(StringComparer.Ordinal));
    }

    [Fact]
    public void WholeRangesAreComputedWithWhenTyped()
    {
        using var w = Workbook.New(SheetCulture.English);
        var s = w.Active;
        for (var i = 0; i < 3; i++)
        {
            w.Editor.SetValue(s, i, 0, CellValue.Of(i + 1.0));
            w.Editor.SetValue(s, i, 1, CellValue.Of(10.0 * (i + 1)));
        }
        foreach (var (formula, result) in ((string, double)[])[("SUM(A1:A3*B1:B3)", 140), ("MAX(IF(A1:A3<3,B1:B3))", 20), ("SUM(LEN(A1:A3))", 3), ("INDEX(B1:B3,MATCH(1,(A1:A3=2)*(B1:B3=20),0))", 20), ("SUM(1/COUNTIF(A1:A3,A1:A3))", 3)])
        {
            w.Editor.SetFormula(s, 7, 4, formula);
            Assert.Equal(result, s.Value(7, 4).Number, 12);
        }
    }

    /// <summary>Excel itself ends when it is given this one.</summary>
    [Fact]
    public void AFormulaExcelBreaksDownWithHasAResult()
    {
        using var w = AskedBook.Open();
        using var stop = new CancellationTokenSource(TimeSpan.FromSeconds(20));
        w.Editor.SetFormula(w.Sheets[4], 0, 0, "MMULT(SUBTOTAL(9,OFFSET(Data!A1,{0,1},0,2)),{1;1})");
        new CalcEngine(w, CaseRunner.Options).RecalculateAll(stop.Token);
        Assert.False(w.Sheets[4].Value(0, 0).IsEmpty);
    }

    /// <summary>What would fill the memory or never end becomes an error soon, and can be stopped before.</summary>
    [Theory]
    [InlineData("SUM(SEQUENCE(1048576,16384))")]
    [InlineData("ROWS(MAKEARRAY(1048576,16384,LAMBDA(r,c,r)))")]
    [InlineData("LET(f,LAMBDA(g,n,g(g,n+1)),f(f,1))")]
    [InlineData("SUM(Data!A:XFD*Data!A:XFD)")]
    [InlineData("LEN(REPT(\"abcdefghij\",1E+9))")]
    [InlineData("REDUCE(\"a\",SEQUENCE(100),LAMBDA(a,b,a&a))")]
    [InlineData("BINOM.DIST.RANGE(1E+10,0.5,4999999999,5000000001)")]
    [InlineData("COMBIN(1E+10,5E+9)")]
    [InlineData("FACT(1E+300)")]
    [InlineData("MULTINOMIAL(1E+9,1E+9)")]
    [InlineData("REGEXREPLACE(REPT(\"a\",5000)&\"b\",\"(a+)+c\",\"\")")]
    [InlineData("TEXT(1E+300,REPT(\"0\",30000))")]
    [InlineData("MUNIT(30000)")]
    public void NothingHangsOrFillsTheMemory(string formula)
    {
        using var w = AskedBook.Open();
        using var stop = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        w.Editor.SetFormula(w.Sheets[4], 0, 0, FormulaText.ToFile(formula, FormulaLocale.English));
        var before = GC.GetTotalAllocatedBytes();
        var watch = System.Diagnostics.Stopwatch.StartNew();
        new CalcEngine(w, CaseRunner.Options).RecalculateAll(stop.Token);
        Assert.True(watch.Elapsed.TotalSeconds < 8 && GC.GetTotalAllocatedBytes() - before < 3L << 30, $"{watch.Elapsed.TotalSeconds:0.0} s, {(GC.GetTotalAllocatedBytes() - before) >> 20} MB: {w.Sheets[4].Value(0, 0)}");
    }

    /// <summary>A data table goes on asking the same cells when rows and columns come before it, and is saved with their new places.</summary>
    [Fact]
    public void DataTablesFollowTheirInputCells()
    {
        using var w = new BookScript(Path.Combine(BookScript.Folder(), "Books", "whatif.book")).Open();
        w.Editor.RecalculateAll();
        var s = w.Active;
        var before = s.Value(8, 2).Number;
        w.Editor.InsertRows(s, 1, 2);
        w.Editor.InsertColumns(s, 0, 1);
        w.Editor.RecalculateAll();
        Assert.Equal(before, s.Value(10, 3).Number, 9);
        w.Editor.SetValue(s, 0, 2, CellValue.Of(400_000.0));
        Assert.Equal(before * 2, s.Value(10, 3).Number, 9);
        using var saved = Workbook.Open(OfficePackage.Open(w.ToBytes()), SheetCulture.English);
        saved.LoadAsync(saved.Active).GetAwaiter().GetResult();
        saved.Editor.SetValue(saved.Active, 0, 2, CellValue.Of(200_000.0));
        Assert.Equal(before, saved.Active.Value(10, 3).Number, 9);
        Assert.Equal("=TABLE(C5,C4)", new CalcEngine(saved).Evaluate("FORMULATEXT(C10)", 0, 0, 0).Text);
    }

    /// <summary>Our forecast is not Excel's to the last digit: the one in a file stays until its own numbers change.</summary>
    [Fact]
    public void AForecastOfExcelStaysUntilItsNumbersChange()
    {
        const double excel = 31.85463539132612;
        byte[] file;
        using (var made = Workbook.New(SheetCulture.English))
        {
            double[] values = [2, 4, 4, 5, 7, 9, 11, 12, 18, 25];
            for (var i = 0; i < values.Length; i++)
            {
                made.Editor.SetValue(made.Active, i, 0, CellValue.Of(i + 1.0));
                made.Editor.SetValue(made.Active, i, 1, CellValue.Of(values[i]));
            }
            made.Editor.SetFormula(made.Active, 0, 3, "_xlfn.FORECAST.ETS(11,B1:B10,A1:A10)");
            made.Editor.TakeResult(made.Active, 0, 3, CellValue.Of(excel));
            file = made.ToBytes();
        }
        using var w = Workbook.Open(OfficePackage.Open(file), SheetCulture.English);
        w.LoadAsync(w.Active).GetAwaiter().GetResult();
        Assert.False(w.NeedsCalculation);
        Assert.Equal(excel, w.Active.Value(0, 3).Number);
        w.Editor.SetValue(w.Active, 20, 7, CellValue.Of(1.0));
        w.Editor.InsertRows(w.Active, 15, 1);
        w.Editor.InsertRows(w.Active, 0, 1);
        Assert.Equal(excel, w.Active.Value(1, 3).Number);
        w.Editor.SetValue(w.Active, 10, 1, CellValue.Of(26.0));
        Assert.NotEqual(excel, w.Active.Value(1, 3).Number);
        Assert.InRange(w.Active.Value(1, 3).Number, 30, 36);
    }

    /// <summary>The Polish names are those Excel itself shows, also where it has none of its own (FORECAST.ETS).</summary>
    [Fact]
    public void PolishNamesAreThoseOfExcel()
    {
        foreach (var f in File.ReadLines(Path.Combine(Asked.Folder(), "Asked", "names.txt")).Where(l => l[0] != '#').Select(l => l.Split('\t')))
            Assert.Equal((f[0], f[1]), (f[0], FunctionLibrary.Find(f[0])?.PolishName));
    }

    /// <summary>What asks the internet or another program keeps the result of the file, and only when the way through the formula leads there.</summary>
    [Fact]
    public void WhatIsNotComputedKeepsItsResult()
    {
        var w = new FakeWorkbook().Set("A1", 1).Set("B1", "=IF(A1>0,_xlfn.WEBSERVICE(\"x\"),\"brak\")").Set("C1", "=LEN(B1)");
        w.At(0, 0, 1).Value = CellValue.Of("stored");
        var engine = new CalcEngine(w);
        engine.RecalculateAll();
        Assert.Equal("stored", w.Get("B1").Text);
        Assert.Equal(6, w.Get("C1").Number);
        w.Set("A1", 0);
        engine.CellChanged(0, 0, 0);
        engine.Recalculate();
        Assert.Equal("brak", w.Get("B1").Text);
        Assert.Equal(4, w.Get("C1").Number);
    }

    [Theory]
    [InlineData("SUM(Data!A1:.B9)", "SUM(_xlfn._TRO_TRAILING(Data!A1:B9))")]
    [InlineData("Data!A1.:B9", "_xlfn._TRO_LEADING(Data!A1:B9)")]
    [InlineData("ROWS(Data!A.:.A)", "ROWS(_xlfn._TRO_ALL(Data!A:A))")]
    public void TrimmedReferencesAreWrittenAsExcelWritesThem(string typed, string file)
    {
        Assert.Equal(file, FormulaText.ToFile(typed, FormulaLocale.English));
        Assert.Equal(typed, FormulaText.ToDisplay(file, FormulaLocale.English));
        Assert.Equal(file.Replace("A1:B9", "A2:B10"), References.Offset(file, 1, 0));
    }

    [Theory]
    [InlineData(-0.004, "0.00", "0.00")]
    [InlineData(-0.004, "0%", "0%")]
    [InlineData(-0.006, "0.00", "-0.01")]
    [InlineData(-0.004, "0.00;-0.00", "-0.00")]
    [InlineData(-0.4, "#,##0 \"zł\"", "0 \"zł\"")]
    [InlineData(-0.004, "0.00;(0.00)", "(0.00)")]
    [InlineData(-0.004, "0.00;[Red]-0.00;\"zero\"", "-0.00")]
    [InlineData(-0.004, "0.00E+00", "-4.00E-03")]
    [InlineData(-0.004, "#.##", ".")]
    [InlineData(-0.4, "#.##", "-.4")]
    [InlineData(-0.004, "# ?/?", "-0    ")]
    [InlineData(-0.004, "?/?", "0/1")]
    [InlineData(-0.4, "\"a\"0", "a0")]
    [InlineData(-0.6, "\"a\"0", "-a1")]
    public void ZerosHaveNoMinus(double value, string format, string shown) => Assert.Equal(shown.Replace("\"", ""), NumberFormats.Get(format).Format(value, SheetCulture.English).Text);
}
