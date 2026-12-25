using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Wpf.Editing;

namespace BetterNotepad.Office.Tests.Grid;

public sealed class FormulaAssistTests
{
    private static readonly FormulaLocale Pl = FormulaLocale.PolishDefault, En = FormulaLocale.English;

    [Fact]
    public void ReferencesShareAColorWhenTheyNameTheSameCells()
    {
        var r = FormulaAssist.References("=A1+$A$1*SUMA(B2:C3;'Mój arkusz'!D4)", Pl);
        Assert.Equal([0, 0, 1, 2], r.Select(x => x.Color));
        Assert.Equal(CellRange.Parse("B2:C3"), r[2].Range);
        Assert.Equal("Mój arkusz", r[3].Info.Sheet);
        Assert.Equal(1, r[0].Start);
        Assert.Empty(FormulaAssist.References("A1", Pl));
    }

    [Theory]
    [InlineData("=", 1, true)]
    [InlineData("=A1+", 4, true)]
    [InlineData("=SUM(", 5, true)]
    [InlineData("=SUM(A1,", 8, true)]
    [InlineData("=SUM(A1", 7, false)]
    [InlineData("=5", 2, false)]
    [InlineData("=A1%", 4, false)]
    [InlineData("=\"a+", 4, false)]
    [InlineData("text", 4, false)]
    [InlineData("=(A1)", 5, false)]
    public void AClickPutsAReferenceWhereOneFits(string text, int caret, bool takes) => Assert.Equal(takes, FormulaAssist.TakesReference(text, caret, En));

    [Fact]
    public void DollarsGoRound()
    {
        var (text, caret, length) = ("=A1+B2", 2, 0);
        List<string> seen = [];
        for (var i = 0; i < 4; i++)
        {
            (text, caret, length) = FormulaAssist.CycleDollars(text, caret, length, En);
            seen.Add(text);
        }
        Assert.Equal(["=$A$1+B2", "=A$1+B2", "=$A1+B2", "=A1+B2"], seen);
        Assert.Equal(("=$A$1+$B$2", 1, 9), FormulaAssist.CycleDollars("=A1+B2", 1, 5, En));
        Assert.Equal("=$A:$C", FormulaAssist.CycleDollars("=A:C", 2, 0, En).Text);
        Assert.Equal("='x y'!$A$1:$B$2", FormulaAssist.CycleDollars("='x y'!A1:B2", 9, 0, En).Text);
        Assert.Equal(("=5", 1, 0), FormulaAssist.CycleDollars("=5", 1, 0, En));
    }

    [Fact]
    public void KnowsWhichArgumentIsTyped()
    {
        var f = FormulaAssist.FunctionAt("=JEŻELI(A1>0;SUMA(B1;B2", 23, Pl);
        Assert.Equal(("SUM", 1), (f!.Value.Info.Name, f.Value.Argument));
        f = FormulaAssist.FunctionAt("=JEŻELI(A1>0;SUMA(B1;B2);", 25, Pl);
        Assert.Equal(("IF", 2), (f!.Value.Info.Name, f.Value.Argument));
        f = FormulaAssist.FunctionAt("=IF((1+2", 8, En);
        Assert.Equal("IF", f!.Value.Info.Name);
        Assert.Null(FormulaAssist.FunctionAt("=1+2", 4, En));
        Assert.Null(FormulaAssist.FunctionAt("=SUM(1)", 7, En));
    }

    [Fact]
    public void KnowsTheWordBeingTyped()
    {
        Assert.Equal((1, "SU"), FormulaAssist.WordAt("=SU", 3, En));
        Assert.Equal((4, "śre"), FormulaAssist.WordAt("=1+ śre", 7, Pl));
        Assert.Null(FormulaAssist.WordAt("=A1", 3, En));
        Assert.Null(FormulaAssist.WordAt("=\"SU", 4, En));
        Assert.Null(FormulaAssist.WordAt("=SUM(", 4, En));
        Assert.Null(FormulaAssist.WordAt("SU", 2, En));
    }

    [Fact]
    public void WritesReferencesAsExcelDoes()
    {
        Assert.Equal("B2:C3", FormulaAssist.Write(CellRange.Parse("B2:C3")!.Value, null));
        Assert.Equal("A:C", FormulaAssist.Write(CellRange.Parse("A:C")!.Value, null));
        Assert.Equal("2:5", FormulaAssist.Write(CellRange.Parse("2:5")!.Value, null));
        Assert.Equal("'My sheet'!A1", FormulaAssist.Write(CellRange.Parse("A1")!.Value, "My sheet"));
        Assert.Equal("Data!A1", FormulaAssist.Write(CellRange.Parse("A1")!.Value, "Data"));
    }

    [Fact]
    public void EnterClosesOpenBrackets()
    {
        Assert.Equal("=SUM(A1,(2+3))", FormulaAssist.Completed("=SUM(A1,(2+3", En));
        Assert.Equal("=SUM(A1)", FormulaAssist.Completed("=SUM(A1)", En));
        Assert.Equal("text (", FormulaAssist.Completed("text (", En));
    }
}
