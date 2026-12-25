using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Office.Tests.Formulas;

/// <summary>References that follow cells which move, and formulas as the user reads and types them.</summary>
public class ReferenceTests
{
    [Theory]
    [InlineData("A1+$A1+A$1+$A$1", 2, 3, "D3+$A3+D$1+$A$1")]
    [InlineData("SUM(B2:C3)*Data!A1", 1, 0, "SUM(B3:C4)*Data!A2")]
    [InlineData("SUM(A:B)+SUM($1:2)", 1, 1, "SUM(B:C)+SUM($1:3)")]
    [InlineData("A1", -1, 0, "#REF!")]
    [InlineData("Data!B1:B2", 0, -2, "Data!#REF!")]
    [InlineData("XFD1048576", 1, 0, "#REF!")]
    [InlineData("SUM( A1 , \"A1\" )", 1, 0, "SUM( A2 , \"A1\" )")]
    [InlineData("SUM($A$1:A1)", 4, 0, "SUM($A$1:A5)")]
    [InlineData("SUM(A5:A$3)", 0, 1, "SUM(B$3:B5)")]
    [InlineData("SUM(A2:A$3)", 4, 0, "SUM(A$3:A6)")]
    [InlineData("LOG10(A1)+Total1", 1, 1, "LOG10(B2)+Total1")]
    [InlineData("'It''s'!A1", 1, 0, "'It''s'!A2")]
    [InlineData("[1]Sheet1!A1", 1, 0, "[1]Sheet1!A2")]
    [InlineData("T[A1]+A1#", 1, 0, "T[A1]+A2#")]
    public void CopiedFormulasMoveTheirRelativeParts(string formula, int rows, int columns, string expected) => Assert.Equal(expected, References.Offset(formula, rows, columns));

    private static StructureChange Change(string text)
    {
        var p = text.Split(' ');
        return p[0] switch
        {
            "rows+" => new InsertRows(p[1], int.Parse(p[2]) - 1, int.Parse(p[3])),
            "rows-" => new DeleteRows(p[1], int.Parse(p[2]) - 1, int.Parse(p[3])),
            "columns+" => new InsertColumns(p[1], int.Parse(p[2]) - 1, int.Parse(p[3])),
            "columns-" => new DeleteColumns(p[1], int.Parse(p[2]) - 1, int.Parse(p[3])),
            "down" => new InsertCells(p[1], CellRange.Parse(p[2])!.Value, true),
            "right" => new InsertCells(p[1], CellRange.Parse(p[2])!.Value, false),
            "up" => new DeleteCells(p[1], CellRange.Parse(p[2])!.Value, true),
            "left" => new DeleteCells(p[1], CellRange.Parse(p[2])!.Value, false),
            "move" => new MoveCells(p[1], CellRange.Parse(p[2])!.Value, p[3], CellRef.Parse(p[4])!.Value),
            "name" => new RenameSheet(p[1], string.Join(' ', p[2..])),
            "table" => new RenameTable(p[1], p[2]),
            _ => new DeleteSheet(p[1], p.Length > 2 ? p[2].Split(',') : null),
        };
    }

    [Theory]
    // Rows and columns inserted.
    [InlineData("A5+$A$5+A4", "rows+ S 5 2", "A7+$A$7+A4")]
    [InlineData("SUM(A1:A5)", "rows+ S 3 1", "SUM(A1:A6)")]
    [InlineData("SUM(A1:A5)", "rows+ S 1 1", "SUM(A2:A6)")]
    [InlineData("SUM(A1:A5)", "rows+ S 6 1", "SUM(A1:A5)")]
    [InlineData("SUM(A:A)+SUM(3:4)", "rows+ S 4 2", "SUM(A:A)+SUM(3:6)")]
    [InlineData("Other!A5+S!A5", "rows+ S 1 1", "Other!A5+S!A6")]
    [InlineData("A1048576", "rows+ S 1 1", "#REF!")]
    [InlineData("SUM(A2:A1048576)", "rows+ S 1 1", "SUM(A3:A1048576)")]
    [InlineData("B2+SUM(B:D)+SUM(2:2)", "columns+ S 3 1", "B2+SUM(B:E)+SUM(2:2)")]
    // Removed.
    [InlineData("A5", "rows- S 5 1", "#REF!")]
    [InlineData("A5+A9", "rows- S 2 3", "A2+A6")]
    [InlineData("SUM(A2:A5)", "rows- S 4 5", "SUM(A2:A3)")]
    [InlineData("SUM(A2:A5)", "rows- S 1 2", "SUM(A1:A3)")]
    [InlineData("SUM(A2:A5)", "rows- S 3 1", "SUM(A2:A4)")]
    [InlineData("SUM(A2:A5)", "rows- S 2 4", "SUM(#REF!)")]
    [InlineData("SUM(S!2:5)", "rows- S 1 9", "SUM(S!#REF!)")]
    [InlineData("SUM(A:C)+C1", "columns- S 2 1", "SUM(A:B)+B1")]
    [InlineData("SUM(B:B)", "columns- S 2 1", "SUM(#REF!)")]
    // Cells pushed and pulled.
    [InlineData("A5+B5", "down S A3:A4", "A7+B5")]
    [InlineData("SUM(A1:B5)", "down S A3:A4", "SUM(A1:B5)")]
    [InlineData("SUM(A1:B5)", "down S A3:B4", "SUM(A1:B7)")]
    [InlineData("C2+C3", "right S A2:B2", "E2+C3")]
    [InlineData("A5+A3+B9", "up S A3:A4", "A3+#REF!+B9")]
    [InlineData("SUM(C2:F2)", "left S D2:E2", "SUM(C2:D2)")]
    // Cut and pasted.
    [InlineData("A1+B1", "move S A1 S D5", "D5+B1")]
    [InlineData("SUM(A1:A3)", "move S A1:B3 S C1", "SUM(C1:C3)")]
    [InlineData("SUM(A1:A3)", "move S A2 S D5", "SUM(A1:A3)")]
    [InlineData("SUM(A1:A3)", "move S A3 S A8", "SUM(A1:A8)")]
    [InlineData("SUM(A1:A3)", "move S A1 S A2", "SUM(A2:A3)")]
    [InlineData("SUM(A1:A3)", "move S A3 S D3", "SUM(A1:A3)")]
    [InlineData("$A$1", "move S A1 T B2", "T!$B$2")]
    [InlineData("D5+A1", "move S A1 S D5", "#REF!+D5")]
    [InlineData("T!A1", "move T A1 S C3", "S!C3")]
    // Sheets and tables.
    [InlineData("S!A1+T!B2+SUM(S:T!A1)", "name S New", "New!A1+T!B2+SUM(New:T!A1)")]
    [InlineData("S!A1", "name S My sheet", "'My sheet'!A1")]
    [InlineData("S!Total+A1", "name S It's", "'It''s'!Total+A1")]
    [InlineData("S!A1", "name S A1", "'A1'!A1")]
    [InlineData("S!A1+T!B2+B2", "drop S", "#REF!+T!B2+B2")]
    [InlineData("SUM(S:U!A1)", "drop S S,T,U", "SUM(T:U!A1)")]
    [InlineData("SUM(S:U!A1)", "drop U S,T,U", "SUM(S:T!A1)")]
    [InlineData("SUM(S:T!A1)", "drop T S,T,U", "SUM(S!A1)")]
    [InlineData("SUM(S:U!A1)", "drop T S,T,U", "SUM(S:U!A1)")]
    [InlineData("SUM(Old[x])+ROWS(old)+Older", "table Old Fresh", "SUM(Fresh[x])+ROWS(Fresh)+Older")]
    [InlineData("\"S!A5\"&A5", "rows+ S 1 1", "\"S!A5\"&A6")]
    public void ReferencesFollowTheSheetsShape(string formula, string change, string expected) => Assert.Equal(expected, References.Adjust(formula, "S", Change(change)));

    [Fact]
    public void AFormulaCarriedToAnotherSheetKeepsPointingWhereItDid()
    {
        var move = new MoveCells("S", CellRange.Parse("A1:B2")!.Value, "T", new CellRef(4, 4));
        // The formula is moved with A1, which it reads; C9 stays behind.
        Assert.Equal("E5+S!C9+T!Z1", References.Adjust("A1+C9+T!Z1", "S", move, "T"));
    }

    [Theory]
    [InlineData("SUM(A1,B2)*1.5", "SUMA(A1;B2)*1,5")]
    [InlineData("IF(A1>=0.5,TRUE,FALSE)", "JEŻELI(A1>=0,5;PRAWDA;FAŁSZ)")]
    [InlineData("IFERROR(A1,#N/A)&#DIV/0!&#VALUE!&#REF!&#NAME?&#NUM!&#NULL!", "JEŻELI.BŁĄD(A1;#N/D)&#DZIEL/0!&#ARG!&#ADR!&#NAZWA?&#LICZBA!&#ZERO!")]
    [InlineData("SUM({1,2.5;3,4})", "SUMA({1\\2,5;3\\4})")]
    [InlineData("_xlfn.XLOOKUP(\"a,b;1.5\",A:A,B:B)", "X.WYSZUKAJ(\"a,b;1.5\";A:A;B:B)")]
    [InlineData("_xlfn._xlws.FILTER(A1:A9,B1:B9>1)", "FILTRUJ(A1:A9;B1:B9>1)")]
    [InlineData("_xlfn.LET(_xlpm.x,1,_xlpm.x+1)", "LET(x;1;x+1)")]
    [InlineData("_xlfn.LAMBDA(_xlpm.x,_xlop.y,_xlpm.x+_xlpm.y)(1)", "LAMBDA(x;[y];x+y)(1)")]
    [InlineData("_xlfn.BYROW(A1:C3,_xleta.SUM)", "WIERSZAMI(A1:C3;SUMA)")]
    [InlineData("SUM(_xlfn.ANCHORARRAY(A1))+_xlfn.SINGLE(B1:B9)", "SUMA(A1#)+@B1:B9")]
    [InlineData("_xlfn.SINGLE(INDEX(A1:B2,1,1))+_xlfn.ANCHORARRAY(INDIRECT(\"A1\"))", "@INDEKS(A1:B2;1;1)+ADR.POŚR(\"A1\")#")]
    [InlineData("_xlfn.SINGLE(_xlfn.ANCHORARRAY(A1))", "@A1#")]
    [InlineData("SUM(Sales[[#This Row],[Price]])", "SUMA([@Price])")]
    [InlineData("SUM(Sales[[#This Row],[Unit price]:[Tax]])", "SUMA([@[Unit price]:[Tax]])")]
    [InlineData("COUNTA(Other[#Headers])+ROWS(Other[])", "ILE.NIEPUSTYCH(Other[#Nagłówki])+ILE.WIERSZY(Other)")]
    [InlineData("SUM( A1 ,  2 )", "SUMA( A1 ;  2 )")]
    [InlineData("'My sheet'!A1+Data!$B$2", "'My sheet'!A1+Data!$B$2")]
    [InlineData("1.5E-3%", "1,5E-3%")]
    [InlineData("SUM((A1:A2,B1))", "SUMA((A1:A2;B1))")]
    public void PolishFormulasReadBackAsTheFileHasThem(string file, string polish)
    {
        Assert.Equal(polish, FormulaText.ToDisplay(file, FormulaLocale.PolishDefault, "Sales"));
        Assert.Equal(file, FormulaText.ToFile(polish, FormulaLocale.PolishDefault, "Sales", n => n == "Other"));
    }

    [Theory]
    [InlineData("suma(a1;b2)", "SUM(A1,B2)")]
    [InlineData("SUM(a1:b2)", "SUM(A1:B2)")]
    [InlineData("jeżeli(prawda;1;2)", "IF(TRUE,1,2)")]
    [InlineData("SUMA(A1:A3;1,5;)", "SUM(A1:A3,1.5,)")]
    [InlineData("sum($a$1:b$2)", "SUM($A$1:B$2)")]
    [InlineData("ŚREDNIA(A1:A2)", "AVERAGE(A1:A2)")]
    [InlineData("MojaFunkcja(1;2)", "MojaFunkcja(1,2)")]
    public void EitherLanguageMayBeTyped(string typed, string file) => Assert.Equal(file, FormulaText.ToFile(typed, FormulaLocale.PolishDefault));

    [Theory]
    [InlineData("", FormulaError.Empty, 0)]
    [InlineData("1+", FormulaError.UnexpectedEnd, 2)]
    [InlineData("SUM(1", FormulaError.MissingParenthesis, 5)]
    [InlineData("(1+2", FormulaError.MissingParenthesis, 4)]
    [InlineData("1)", FormulaError.UnexpectedToken, 1)]
    [InlineData("\"abc", FormulaError.UnclosedText, 0)]
    [InlineData("1+*2", FormulaError.ExpectedOperand, 2)]
    [InlineData("1 2", FormulaError.UnexpectedToken, 2)]
    [InlineData("{1;2", FormulaError.MissingBrace, 4)]
    [InlineData("{1;2,3}", FormulaError.BadArray, 0)]
    [InlineData("{A1}", FormulaError.BadArray, 1)]
    [InlineData("ABS()", FormulaError.TooFewArguments, 0)]
    [InlineData("1+ABS(1,2)", FormulaError.TooManyArguments, 2)]
    [InlineData("T[[x]", FormulaError.ExpectedOperand, 0)]
    [InlineData("A1 ? B1", FormulaError.UnexpectedToken, 3)]
    [InlineData("1E+308", FormulaError.UnexpectedToken, 0)]
    public void WhatCannotBeReadSaysWhereAndWhy(string formula, FormulaError error, int at)
    {
        var e = Assert.Throws<FormulaException>(() => Parser.Parse(formula));
        Assert.Equal((error, at), (e.Code, e.Position));
    }

    [Theory]
    [InlineData("ERROR.TYPE(#SPILL!)")]
    [InlineData("#CALC!+1")]
    public void ErrorsFilesHaveNoWordForAreNotWritten(string formula) => Assert.Throws<FormulaException>(() => FormulaText.ToFile(formula, FormulaLocale.English));

    [Fact]
    public void AnyTextIsReadWithoutTrouble()
    {
        // Whatever is typed on the way to a formula: tokens cover the text, parsing either works or says why not.
        const string pieces = "A1 $B$2 SUM( ) , ; : \" ' [ ] { } # @ ! + - * / ^ & = < > % 1 2.5 1,5 E3 TRUE Data! 'x'! T[ [#All] \\ ? . ą";
        var parts = pieces.Split(' ');
        var r = new Random(5);
        for (var n = 0; n < 40000; n++)
        {
            var text = string.Concat(Enumerable.Range(0, r.Next(1, 12)).Select(_ => parts[r.Next(parts.Length)] + (r.Next(5) == 0 ? " " : "")));
            foreach (var locale in (FormulaLocale[])[FormulaLocale.English, FormulaLocale.PolishDefault])
            {
                var tokens = Tokenizer.Tokenize(text, locale);
                Assert.Equal(text, string.Concat(tokens.Select(t => t.In(text))));
                try
                {
                    Parser.Parse(text, 3, 3, locale);
                    var file = FormulaText.ToFile(text, locale);
                    Assert.Equal(file, FormulaText.ToFile(FormulaText.ToDisplay(file, locale), locale, null, n => file.Contains(n + "[]")));
                    References.Offset(file, 1, 1);
                }
                catch (FormulaException) { }
            }
        }
    }
}
