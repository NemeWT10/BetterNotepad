using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Office.Tests.Formulas;

/// <summary>Random formulas and random edits, with fixed seeds.</summary>
public class FuzzTests
{
    /// <summary>A random formula over a small block of cells.</summary>
    private sealed class Maker(int seed, int rows, int columns)
    {
        private readonly Random _r = new(seed);

        public Random Random => _r;

        private string Cell()
        {
            var s = new CellRef(_r.Next(rows), _r.Next(columns));
            return _r.Next(4) switch { 0 => "$" + CellRef.ColumnName(s.Column) + "$" + (s.Row + 1), 1 => CellRef.ColumnName(s.Column) + "$" + (s.Row + 1), _ => s.ToString() };
        }

        public string Range() => new CellRange(new CellRef(_r.Next(rows), _r.Next(columns))).Union(new CellRange(new CellRef(_r.Next(rows), _r.Next(columns)))).ToString() is var s && s.Contains(':') ? s : s + ":" + s;

        public string Value(int depth)
        {
            if (depth <= 0)
                return _r.Next(7) switch { 0 => _r.Next(100).ToString(), 1 => (_r.Next(1000) / 8.0).ToString(System.Globalization.CultureInfo.InvariantCulture), 2 => "\"a\"\"b\"", 3 => _r.Next(2) == 0 ? "TRUE" : "#N/A", _ => Cell() };
            return _r.Next(14) switch
            {
                0 => Value(depth - 1) + "+" + Value(depth - 1),
                1 => Value(depth - 1) + "*" + Value(depth - 1),
                2 => "(" + Value(depth - 1) + "-" + Value(depth - 1) + ")",
                3 => Value(depth - 1) + "&" + Value(depth - 1),
                4 => "-" + Value(depth - 1),
                5 => Value(0) + "%",
                6 => "(" + Value(depth - 1) + ")^2",
                7 => Value(depth - 1) + ((string[])["=", "<>", "<", ">=", ">", "<="])[_r.Next(6)] + Value(depth - 1),
                8 => "SUM(" + Range() + "," + Value(depth - 1) + ")",
                9 => "IFERROR(" + Value(depth - 1) + "," + Value(depth - 1) + ")",
                10 => "MAX(" + Range() + ")",
                11 => "COUNTIF(" + Range() + ",\">\"&" + Value(0) + ")",
                12 => "INDEX(" + Range() + ",1,1)",
                _ => "SUM(" + Range() + ")",
            };
        }

        public string Syntax(int depth)
        {
            if (depth <= 0)
                return _r.Next(12) switch
                {
                    0 => "Data!" + Cell(), 1 => "'My sheet'!" + Range(), 2 => "A:C", 3 => "$2:5", 4 => "{1,-2.5;\"x\",TRUE}", 5 => "Sheet1:Data!B2", 6 => "Orchard[[#Headers],[Age]:[Yield]]", 7 => "Rate",
                    8 => "Orchard[Height]", 9 => "#REF!", _ => Value(0),
                };
            return _r.Next(12) switch
            {
                0 => "IF(" + Syntax(depth - 1) + ",," + Syntax(depth - 1) + ")",
                1 => "@" + Range(),
                2 => Cell() + "#",
                3 => "LET(q," + Syntax(depth - 1) + ",q+1)",
                4 => "LAMBDA(u,v,u&v)(" + Syntax(depth - 1) + "," + Syntax(depth - 1) + ")",
                5 => "SUM((" + Range() + "," + Cell() + ") " + Range() + ")",
                6 => "XLOOKUP(" + Syntax(depth - 1) + "," + Range() + "," + Range() + ")",
                7 => "NORM.DIST(" + Syntax(depth - 1) + ",1.5,2,TRUE)",
                8 => "+" + Syntax(depth - 1) + "<=" + Syntax(depth - 1),
                9 => "INDEX(" + Range() + ",1):" + Cell(),
                10 => Syntax(depth - 1) + "/" + Value(1),
                _ => Value(depth),
            };
        }
    }

    [Fact]
    public void PrintedFormulasReadBackTheSame()
    {
        for (var seed = 0; seed < 4000; seed++)
        {
            var text = new Maker(seed, 30, 30).Syntax(seed % 5);
            var tree = Parser.Parse(text, 7, 3);
            foreach (var locale in (FormulaLocale[])[FormulaLocale.English, FormulaLocale.PolishDefault, FormulaLocale.For(true, false), FormulaLocale.For(false, true)])
            {
                var printed = FormulaText.Print(tree, locale, 7, 3);
                Assert.Equal(FormulaText.Print(tree, null, 7, 3), FormulaText.Print(Parser.Parse(printed, 7, 3, locale), null, 7, 3));
                // What the user sees, typed back in, is the file's text again.
                var file = FormulaText.ToFile(text, FormulaLocale.English);
                Assert.Equal(file, FormulaText.ToFile(FormulaText.ToDisplay(file, locale), locale));
            }
            Assert.Equal(text, FormulaText.Print(tree, null, 7, 3));
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EditsGiveWhatAFullCalculationGives(bool withSpills)
    {
        var compared = 0;
        for (var seed = 0; seed < (withSpills ? 600 : 250); seed++)
        {
            int rows = withSpills ? 30 : 12, columns = withSpills ? 14 : 6;
            var make = new Maker(seed, rows, columns);
            var r = make.Random;
            var book = new FakeWorkbook("Sheet1", "Data");
            for (var i = 0; i < 40; i++) Put(book, null, withSpills ? r.Next(rows) : i / columns, withSpills ? r.Next(columns) : i % columns);
            var engine = new CalcEngine(book);
            using var limit = new CancellationTokenSource(5000);
            Calculate(() => engine.RecalculateAll(limit.Token));
            for (var edit = 0; edit < 30; edit++)
            {
                Put(book, engine, r.Next(rows), r.Next(columns));
                if (r.Next(4) > 0) Calculate(() => engine.Recalculate(limit.Token));
            }
            engine.Recalculate();
            var circular = engine.CircularReferences.Count;
            var incremental = Dump(book);
            engine.RecalculateAll();
            // Which of two spills gets a cell both want, and what a spill in a circle would have filled, depends on the order.
            if (withSpills && (circular > 0 || engine.CircularReferences.Count > 0 || incremental.Contains("#SPILL!"))) continue;
            compared++;
            Assert.Equal(incremental, Dump(book));
            Assert.Equal(circular, engine.CircularReferences.Count);
            var fresh = new CalcEngine(book);
            fresh.RecalculateAll();
            Assert.Equal(incremental, Dump(book));

            // A calculation that does not come to an end shows its formulas.
            void Calculate(Action run)
            {
                var ex = Record.Exception(run);
                Assert.True(ex is null, $"seed {seed}: {ex}\n{Dump(book)}");
            }

            void Put(FakeWorkbook b, CalcEngine? e, int row, int column)
            {
                var kind = r.Next(10);
                object? content = kind switch { < 2 => (double)r.Next(50), 2 => null, 3 => "text", _ => "=" + make.Value(r.Next(3)) };
                var dynamic = withSpills && r.Next(8) == 0;
                if (withSpills)
                {
                    // Formulas read only what is left of them: few circles, much following of spills.
                    var left = new Maker(r.Next(), rows, Math.Max(1, column));
                    if (column == 0) content = (double)r.Next(4);
                    else if (dynamic) content = r.Next(3) switch { 0 => $"=SEQUENCE({r.Next(1, 4)},{r.Next(1, 3)})", 1 => $"=SEQUENCE(1+ABS(N(A{r.Next(1, rows)})))", _ => $"=A{r.Next(1, rows)}:A{r.Next(1, rows)}*2" };
                    else if (content is string) content = "=" + left.Value(r.Next(3));
                }
                b.Enter(new CellRef(row, column).ToString(), content, dynamic);
                e?.CellChanged(0, row, column);
            }
        }

        Assert.True(compared >= (withSpills ? 30 : 250), $"{compared} compared");

        static string Dump(FakeWorkbook b) => string.Join('\n', b.Sheets[0].Cells.Where(c => !c.Value.Value.IsEmpty || c.Value.Formula is not null).Select(c => $"{new CellRef(c.Key.Row, c.Key.Column)} {c.Value.Value} ={c.Value.Formula}"));
    }
}
