using System.Windows.Media;
using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Wpf.Equations;

namespace BetterNotepad.Office.Tests.Equations;

/// <summary>Typing, moving and deleting in the editor core.</summary>
public class EditorTests
{
    private static MathEditor New(string linear = "", bool display = true) => new(new MathEquation(LinearParser.Parse(linear)) { Display = display });

    /// <summary>The equation with "‸" where the caret is.</summary>
    private static string Show(MathEditor e)
    {
        var copy = e.Equation.WithRow(e.Caret, e.CurrentRow.Insert(e.Caret.Offset, new MathRun("‸")));
        return string.Join("⏎", copy.Lines.Select(Shape.Of));
    }

    [Theory]
    // Word's automatic build-up: the space that ends an operand is used up
    [InlineData("a/b ", "{a|b}‸")]
    [InlineData("a/b+", "{a|b}+‸")]
    [InlineData("a/b", "a/b‸")]
    [InlineData("(a+b)/(c+d) ", "{a+b|c+d}‸")]
    [InlineData("x^2 ", "x^{2}‸")]
    [InlineData("x_i^2 +1", "x_{i}^{2}+1‸")]
    [InlineData("x_i=", "x_{i}=‸")]
    [InlineData("a/b/c ", "{{a|b}|c}‸")]
    [InlineData("x^2/y ", "{x^{2}|y}‸")]
    [InlineData("(a/b)", "({a|b})‸")]
    [InlineData("(a/b) ", "({a|b})‸")]
    [InlineData("f(x)=", "f(x)=‸")]
    [InlineData("\\alpha +", "α+‸")]
    [InlineData("\\alpha+", "α+‸")]
    [InlineData("\\pi r^2 ", "πr^{2}‸")]
    [InlineData("\\sqrt x ", "√{x}‸")]
    [InlineData("\\sqrt(x+1) ", "√{x+1}‸")]
    [InlineData("\\sqrt  ", "√{‸}")]
    [InlineData("\\int_0^1 ", "∫_{0}^{1}⟦‸⟧")]
    [InlineData("\\int_0^1 x dx", "∫_{0}^{1}⟦x dx‸⟧")]
    [InlineData("\\sum_(i=0)^n x_i ", "∑_{i=0}^{n}⟦x_{i}‸⟧")]
    [InlineData("\\sum  ", "∑⟦‸⟧")]
    [InlineData("sin x", "sin⟨x‸⟩")]
    [InlineData("\\sin x", "sin⟨x‸⟩")]
    [InlineData("sin^2 x", "sin^{2}⟨x‸⟩")]
    [InlineData("lim_(n->\\infty) a_n ", "lim↓{n→∞}⟨a_{n}‸⟩")]
    [InlineData("max=", "max=‸")]
    [InlineData("x\\hat ", "acc\u0302{x}‸")]
    [InlineData("x\\vec +", "acc\u20D7{x}+‸")]
    [InlineData("\\matrix(a&b@c&d) ", "[a&b@c&d]‸")]
    [InlineData("\\pmatrix(1&2@3&4) ", "([1&2@3&4])‸")]
    [InlineData("\\matrix(a/b&c) ", "[{a|b}&c]‸")]
    [InlineData("|x| ", "|x|‸")]
    [InlineData("\"abc d\"", "'abc d'‸")]
    [InlineData("a<=b", "a≤b‸")]
    [InlineData("a->b", "a→b‸")]
    [InlineData("a!=b", "a≠b‸")]
    [InlineData("a+-b", "a±b‸")]
    [InlineData("x<-1", "x<-1‸")]
    [InlineData("a/=b", "a≠b‸")]
    [InlineData("f'", "f′‸")]
    [InlineData("f' ", "f^{′}‸")]
    [InlineData("a b", "a b‸")]
    [InlineData("()", "()‸")]
    [InlineData("1,5/2 ", "{1,5|2}‸")]
    [InlineData("tg x=", "tg⟨x⟩=‸")]
    [InlineData("sin x^2+1", "sin⟨x^{2}⟩+1‸")]
    [InlineData("sin -x", "sin⟨-x‸⟩")]
    [InlineData("sin (x+1)<=1", "sin⟨(x+1)⟩≤1‸")]
    [InlineData("\\sum_(i=1)^n x_i =5", "∑_{i=1}^{n}⟦x_{i}⟧=5‸")]
    [InlineData("\\sum_i sin x_i=5", "∑_{i}⟦sin⟨x_{i}⟩⟧=5‸")]
    [InlineData("\\int_0^1 x+1", "∫_{0}^{1}⟦x+1‸⟧")]
    [InlineData("a\\leftarrow b", "a←b‸")]
    // LaTeX
    [InlineData("\\frac{a}{b}", "{a|b}‸")]
    [InlineData("\\frac{a+1}{\\sqrt{b}}", "{a+1|√{b}}‸")]
    [InlineData("\\frac{x^2}{y}+1", "{x^{2}|y}+1‸")]
    [InlineData("\\frac{\\alpha}{2}", "{α|2}‸")]
    [InlineData("\\sqrt[3]{x}", "√[3]{x}‸")]
    [InlineData("x^{2}+", "x^{2}+‸")]
    [InlineData("\\sum_{i=0}^{n} ", "∑_{i=0}^{n}⟦‸⟧")]
    [InlineData("\\begin{matrix}a & b \\\\ c & d\\end{matrix}", "[a&b@c&d]‸")]
    [InlineData("\\hat{x}", "acc\u0302{x}‸")]
    [InlineData("a/\\frac{b}{c} ", "{a|{b|c}}‸")]
    [InlineData("\\mathbb{R}", "R:DoubleStruck‸")]
    [InlineData("{a+b} ", "{a+b}‸")]
    public void Typing(string keys, string result)
    {
        var e = New();
        e.Type(keys);
        Assert.Equal(result, Show(e).Replace("‸:DoubleStruck", "‸"));
    }

    [Fact]
    public void Undo_brings_the_typed_text_back_first()
    {
        var e = New();
        e.Type("a/b ");
        Assert.Equal("{a|b}‸", Show(e));
        e.Undo();
        Assert.Equal("a/b ‸", Show(e));
        e.Undo();
        Assert.Equal("‸", Show(e));
        e.Redo();
        e.Redo();
        Assert.Equal("{a|b}‸", Show(e));
        Assert.False(e.Redo());
    }

    [Fact]
    public void Arrows_go_through_the_structure()
    {
        var e = New("a/b+x^2");
        List<string> seen = [];
        do seen.Add(Show(e));
        while (e.Move(1));
        Assert.Equal(["‸{a|b}+x^{2}", "{‸a|b}+x^{2}", "{a‸|b}+x^{2}", "{a|‸b}+x^{2}", "{a|b‸}+x^{2}", "{a|b}‸+x^{2}", "{a|b}+‸x^{2}", "{a|b}+‸x^{2}", "{a|b}+x‸^{2}", "{a|b}+x^{‸2}", "{a|b}+x^{2‸}", "{a|b}+x^{2}‸"], seen);
        List<string> back = [];
        do back.Add(Show(e));
        while (e.Move(-1));
        back.Reverse();
        Assert.Equal(seen, back);
    }

    [Fact]
    public void Shift_selects_whole_structures()
    {
        var e = New("a/b+x");
        e.Move(1, extend: true);
        Assert.Equal(new MathSelection(MathPlace.Start, 0, 1, 0).ToString(), e.Selection.ToString());
        Assert.Equal("{a|b}", Shape.Of(e.Copy().Lines[0]));
        // from inside a numerator out to the row
        e.SetCaret(MathPlace.Start.Into(0, 0, 1));
        e.Move(1, extend: true);
        e.Move(1, extend: true);
        Assert.Equal((0, 2), (e.Selection.From, e.Selection.To));
    }

    [Fact]
    public void Backspace_selects_a_structure_before_it_removes_it()
    {
        var e = New("a/b");
        e.MoveToEdge(1);
        Assert.True(e.Backspace());
        Assert.True(e.HasSelection);
        Assert.Equal("{a|b}", Shape.Of(e.Equation.Lines[0]));
        Assert.True(e.Backspace());
        Assert.True(e.Equation.IsEmpty);
        e.Undo();
        Assert.Equal("{a|b}", Shape.Of(e.Equation.Lines[0]));
    }

    [Theory]
    [InlineData("x^2", 0, 1, "x‸2")]
    [InlineData("a/b", 0, 1, "a‸b")]
    [InlineData("√x", 0, 1, "‸x")]
    [InlineData("(a+b)", 0, 0, "‸a+b")]
    [InlineData("█(a@b)", 0, 1, "█[a‸b]")]
    public void Backspace_at_the_start_of_a_slot_takes_the_structure_away(string linear, int offset, int slot, string result)
    {
        var e = New(linear);
        e.SetCaret(MathPlace.Start.Into(offset, slot));
        e.Backspace();
        Assert.Equal(result, Show(e));
    }

    [Fact]
    public void Empty_script_goes_away_alone()
    {
        var e = New("x_i^2");
        e.SetCaret(MathPlace.Start.Into(0, 1, 1));
        e.Backspace();
        e.Backspace();
        Assert.Equal("x‸^{2}", Show(e));
    }

    [Fact]
    public void Gallery_items_take_the_selection_and_go_to_the_first_slot()
    {
        var e = New("x+1");
        e.SelectAll();
        e.Insert(new MathRow(new MathRadical(MathRow.Empty)));
        Assert.Equal("√{x+1}‸", Show(e));
        e.Insert(new MathRow(new MathFraction(MathRow.Empty, MathRow.Empty)));
        Assert.Equal("√{x+1}{‸|}", Show(e));
        e.Type("a");
        Assert.True(e.MoveToSlot(1));
        e.Type("b");
        Assert.Equal("√{x+1}{a|b‸}", Show(e));
        Assert.True(e.MoveToSlot(1));
        Assert.Equal("√{x+1}{a|b}‸", Show(e));
        Assert.False(e.MoveToSlot(1));
    }

    [Fact]
    public void Matrix_rows_and_columns()
    {
        var e = New("■(a&b@c&d)");
        e.SetCaret(MathPlace.Start.Into(0, 1));
        Assert.True(e.InsertMatrixColumn(true));
        Assert.Equal("[a&b&‸@c&d&]", Show(e));
        Assert.True(e.NewLine());
        Assert.Equal("[a&b&@&&‸@c&d&]", Show(e));
        Assert.True(e.DeleteMatrixRow());
        Assert.True(e.DeleteMatrixColumn());
        Assert.Equal("[a&b‸@c&d]", Show(e).Replace("‸b", "b‸"));
    }

    [Fact]
    public void Lines_and_numbers()
    {
        var e = New("a=b");
        e.MoveToEdge(1);
        Assert.True(e.NewLine());
        e.Type("c=d");
        Assert.Equal("a=b⏎c=d‸", Show(e));
        e.MoveToEdge(-1);
        e.Backspace();
        Assert.Equal("a=b‸c=d", Show(e));
        var n = New();
        n.Type("E=mc^2 #(1)");
        Assert.True(n.NumberEquation());
        Assert.Equal("█[E=mc^{2}#(1)]‸", Show(n));
        Assert.False(New("a", false).NewLine());
    }

    [Theory]
    [InlineData("\\frac{a}{b}", "{a|b}‸")]
    [InlineData("a/b+1", "{a|b}+1‸")]
    [InlineData("<m:oMath><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den/></m:f></m:oMath>", "{a|‸}")]
    [InlineData("\U0001D465+\U0001D400", "x+A:Bold‸")]
    public void Pasting(string text, string result)
    {
        var e = New();
        e.PasteText(text);
        Assert.Equal(result, Show(e).Replace("‸:Bold", "‸"));
    }

    [Fact]
    public void Professional_and_linear()
    {
        var e = New("(a+b)/2+√(x&y)");
        var before = Shape.Of(e.Equation.Lines[0]);
        e.Linearize();
        Assert.Equal("(a+b)/2+√(x&y)", e.Equation.Lines[0].PlainText());
        e.BuildUp();
        Assert.Equal(before, Shape.Of(e.Equation.Lines[0]));
    }

    [Fact]
    public void Typed_text_keeps_the_size_and_color_around_it()
    {
        var big = new MathTextProps { Raw = "<w:rPr><w:rFonts w:ascii=\"Cambria Math\" w:hAnsi=\"Cambria Math\"/><w:color w:val=\"FF0000\"/><w:sz w:val=\"40\"/></w:rPr>", Size = 20, Color = "FF0000", Font = "Cambria Math" };
        var e = new MathEditor(new MathEquation(new MathRow(new MathRun("x", MathRunStyle.Default, big))) { Display = true });
        e.MoveToEdge(1);
        e.Type("+a/b ");
        var omml = OmmlWriter.Write(e.Equation);
        Assert.DoesNotContain("<w:rPr><w:rFonts w:ascii=\"Cambria Math\" w:hAnsi=\"Cambria Math\"/></w:rPr>", omml);
        Assert.Contains("<w:i/><w:color w:val=\"FF0000\"/><w:sz w:val=\"40\"/></w:rPr></m:ctrlPr>", omml);
    }

    [Fact]
    public void Styles_apply_to_the_selection_and_to_what_is_typed_next()
    {
        var e = New("ab");
        e.Move(1, extend: true);
        e.SetStyle(s => s with { Face = MathFace.Bold });
        Assert.Equal("a:Boldb", Shape.Of(e.Equation.Lines[0]));
        e.MoveToEdge(1);
        e.SetStyle(_ => MathRunStyle.Text);
        e.Type("if x/y ");
        Assert.Equal("a:Boldb'if x/y '", Shape.Of(e.Equation.Lines[0]));
    }

    /// <summary>Random keys and commands: nothing throws, the caret always stands somewhere, undo leads back to the beginning. BN_FUZZ=50 makes it fifty times as long.</summary>
    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    [InlineData(4)]
    public void Random_editing(int seed)
    {
        var random = new Random(seed);
        var factory = new MathFactory();
        string[] typed = ["a", "x", "2", "+", "-", "=", "/", "^", "_", "(", ")", " ", " ", " ", "\\sqrt", "\\sum", "\\int", "\\alpha", "\\frac{a}{b}", "{", "}", "[", "]", "|", "&", "@", "\\matrix(", "sin", "lim", "\"", "\\hat", "'", ",", "\\", "#", "\U0001D465", "\u0302", "ż"];
        string[] inserted = ["□/□", "√(&)", "■(&@&)", "█(a@b)", "(■(a&b))", "∑_()^()▒()", "x̂", "⏞(a+b)^n", "▭()", "⟡()"];
        var rounds = 60 * (int.TryParse(Environment.GetEnvironmentVariable("BN_FUZZ"), out var times) ? times : 1);
        for (var round = 0; round < rounds; round++)
        {
            var start = new MathEquation(LinearParser.Parse(SampleDocument.Equations[random.Next(SampleDocument.Equations.Length - 2)])) { Display = random.Next(2) == 0 };
            var e = new MathEditor(start);
            var first = OmmlWriter.Write(start);
            for (var i = 0; i < 80; i++)
            {
                switch (random.Next(24))
                {
                    case < 9: e.Type(typed[random.Next(typed.Length)]); break;
                    case 9: e.Backspace(random.Next(4) == 0); break;
                    case 10: e.Delete(random.Next(4) == 0); break;
                    case 11 or 12: e.Move(random.Next(2) * 2 - 1, random.Next(3) == 0, random.Next(4) == 0); break;
                    case 13: e.MoveToEdge(random.Next(2) * 2 - 1, random.Next(3) == 0, random.Next(3) == 0); break;
                    case 14: e.MoveToSlot(random.Next(2) * 2 - 1); break;
                    case 15: e.Insert(LinearParser.Parse(inserted[random.Next(inserted.Length)])); break;
                    case 16: e.Undo(); break;
                    case 17: e.Redo(); break;
                    case 18: e.NewLine(); break;
                    case 19: e.InsertMatrixRow(random.Next(2) == 0); e.InsertMatrixColumn(random.Next(2) == 0); break;
                    case 20: e.DeleteMatrixRow(); e.DeleteMatrixColumn(); break;
                    case 21: e.Paste(e.Copy()); break;
                    case 22: e.SetStyle(s => s with { Face = (MathFace)random.Next(4), Alphabet = (MathAlphabet)random.Next(6) }); break;
                    default:
                    {
                        var piece = factory.CreateForEditing(e.Equation, 11, Colors.Black, e.Equation.Display, 200);
                        if (random.Next(2) == 0) e.SetCaret(piece.HitTest(new System.Windows.Point(random.NextDouble() * piece.Width, random.NextDouble() * piece.Height)), random.Next(3) == 0);
                        else if (VerticalMove.From(piece, e.Caret, random.Next(2) * 2 - 1, piece.CaretAt(e.Caret).X) is { } p) e.SetCaret(p);
                        break;
                    }
                }
                Assert.NotNull(e.Equation.RowAt(e.Caret));
                Assert.InRange(e.Caret.Offset, 0, e.CurrentRow.Length);
                Assert.NotNull(e.Equation.RowAt(e.Anchor));
                if (OmmlWriter.Write(e.Equation).Length > 60000) break;
            }
            // what was made can be written, read and laid out, and the caret is inside
            var omml = OmmlWriter.Write(e.Equation);
            Assert.Equal(omml, OmmlWriter.Write(OmmlReader.Read(omml)));
            var final = factory.CreateForEditing(e.Equation, 11, Colors.Black, e.Equation.Display, 200);
            var caret = final.CaretAt(e.Caret);
            Assert.True(caret.X > -1 && caret.X < final.Width + 1 && caret.Y > -1 && caret.Y < final.Height + 1, $"caret {caret} at {e.Caret} outside {final.Width} × {final.Height}: {Show(e)}");
            while (e.Undo()) { }
            Assert.Equal(first, OmmlWriter.Write(e.Equation));
        }
    }
}
