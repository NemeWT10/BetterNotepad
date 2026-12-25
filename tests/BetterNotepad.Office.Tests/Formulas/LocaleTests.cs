using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Office.Tests.Formulas;

/// <summary>What depends on the user's language. The recorded results of Excel are Polish; these are the English and mixed ones.</summary>
public class LocaleTests
{
    private static string Compute(string formula, CalcOptions options) => CaseRunner.Show(new CalcEngine(CaseRunner.Workbook(), options).Evaluate(formula, 0, 99, 25, true));

    [Theory]
    [InlineData("VALUE(\"$1,000\")", "1000")]
    [InlineData("VALUE(\"1.5\")", "1.5")]
    [InlineData("VALUE(\"1,5\")", "#VALUE!")]
    [InlineData("VALUE(\"8/22/2011\")", "40777")]
    [InlineData("VALUE(\"22-MAY-2011\")", "40685")]
    [InlineData("VALUE(\"22-Aug-2011 6:35 AM\")", "40777.274305555555")]
    [InlineData("VALUE(\"3/2024\")", "45352")]
    [InlineData("VALUE(\"1.5.2024\")", "#VALUE!")]
    [InlineData("VALUE(\"5 mar\")", "46086")]
    [InlineData("VALUE(\"1 1/2\")", "1.5")]
    [InlineData("TRUE&1.5", "\"TRUE1.5\"")]
    [InlineData("IF(\"TRUE\",1,2)", "1")]
    [InlineData("IF(\"PRAWDA\",1,2)", "#VALUE!")]
    [InlineData("CHAR(185)&CHAR(128)&CODE(\"€\")", "\"¹€128\"")]
    [InlineData("ARRAYTOTEXT({1.5,#N/A;TRUE,\"a\"},1)", "\"{1.5,#N/A;TRUE,\"a\"}\"")]
    [InlineData("ADDRESS(2,3,2,FALSE)", "\"R2C[3]\"")]
    [InlineData("FORMULATEXT(Third!A2)", "\"=SUM(1,2)\"")]
    [InlineData("COUNTIF(D1:D5,\"TRUE\")", "1")]
    [InlineData("IMSUM(\"1.5+i\",1)", "\"2.5+i\"")]
    public void English(string formula, string expected) => Assert.Equal(expected, Compute(formula, new CalcOptions { Clock = CaseRunner.Options.Clock }));

    [Theory]
    [InlineData("CHAR(185)&CODE(\"ł\")", "\"ą179\"")]
    [InlineData("TEXT(45366,\"rrrr-mm-dd\")", "\"2024-03-15\"")]
    // English codes in a workbook from elsewhere are understood as well.
    [InlineData("TEXT(45366.5,\"yyyy-mm-dd hh:mm\")", "\"2024-03-15 12:00\"")]
    [InlineData("TEXT(1234.5,\"#,##0.00\")", "\"1 234,50\"")]
    [InlineData("TEXT(1234.5,\"# ##0,00\")", "\"1 234,50\"")]
    [InlineData("INDIRECT(\"R2C1\",FALSE)+INDIRECT(\"W2K1\",FALSE)", "40")]
    public void Polish(string formula, string expected) => Assert.Equal(expected, Compute(formula, CaseRunner.Options));

    [Fact]
    public void TheCodePageIsAskedForAndNotGuessed() =>
        Assert.Equal("\"¹\"", Compute("CHAR(185)", new CalcOptions { DecimalSeparator = ',', Polish = true }));

    [Fact]
    public void TextIsOrderedAsInWindows()
    {
        Assert.True(Values.CompareText("coop", "co-op") < 0 && Values.CompareText("co-op", "cop") < 0);
        Assert.True(Values.CompareText("a", "B") < 0 && Values.CompareText("10", "9") < 0 && Values.CompareText("abc", "ABC") == 0 && Values.CompareText("ab", "abc") < 0);
    }
}
