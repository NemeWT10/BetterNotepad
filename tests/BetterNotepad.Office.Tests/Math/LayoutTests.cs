using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Wpf.Equations;

namespace BetterNotepad.Office.Tests.Equations;

/// <summary>What must hold for every layout, whatever the numbers, and the control around it.</summary>
public class LayoutTests
{
    private static readonly MathFactory Factory = new();

    private static MathPiece Draw(string e, bool display = true, double width = double.PositiveInfinity, double size = 20) =>
        Factory.Create(SampleDocument.Read(e, display, SampleDocument.Size((int)(2 * size))), size, Colors.Black, display, width);

    private static IEnumerable<string> All => SampleDocument.Equations.Concat(SampleDocument.More).Concat(SampleDocument.Third);

    [Fact]
    public void Everything_stays_inside_its_box()
    {
        foreach (var e in All)
        {
            foreach (var display in new[] { true, false })
            {
                var p = Draw(e, display);
                foreach (var g in Glyphs.Of(p))
                {
                    var y = g.Kind == "g" ? g.Y : g.Y + g.H;
                    Assert.True(g.X > -8 && y > -2 && y < p.Height + 14, $"{e}: {g} outside {p.Width} × {p.Height}");
                }
                Assert.InRange(p.Baseline, 1, p.Height);
            }
        }
    }

    [Fact]
    public void Size_scales_everything_alike()
    {
        foreach (var e in SampleDocument.Equations.SkipLast(2))
        {
            MathPiece small = Draw(e, size: 10), big = Draw(e, size: 40);
            Assert.Equal(small.Width * 4, big.Width, 3);
            Assert.Equal(small.Height * 4, big.Height, 3);
        }
    }

    [Fact]
    public void Long_equations_break_and_fit()
    {
        var e = SampleDocument.Equations[^1];
        Assert.Single(Draw(e).Lines[0].Row.Lines);
        var broken = Draw(e, true, 300);
        Assert.True(broken.Lines[0].Row.Lines.Count > 2);
        Assert.All(Glyphs.Of(broken), g => Assert.True(g.X + g.W <= 301, $"{g}"));
        Assert.Equal(300, broken.Width);
        // lines go down, and every place of the row is on one of them
        var row = broken.Lines[0].Row;
        Assert.Equal(row.Lines.Select(l => l.Y).Order(), row.Lines.Select(l => l.Y));
        Assert.Equal(Enumerable.Range(0, row.Lines.Count), row.StopLines.Distinct());
        // what cannot be broken sticks out but keeps its place
        Assert.True(Draw("√(aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa)", true, 100).Width > 100);
    }

    [Fact]
    public void Segments_of_an_equation_in_text()
    {
        foreach (var e in All.Where(e => !e.StartsWith("<m:oMathPara")))
        {
            var q = SampleDocument.Read(e, false, SampleDocument.Size(22));
            var parts = Factory.CreateSegments(q, 11, Colors.Black);
            var whole = Factory.Create(q, 11, Colors.Black, false, double.PositiveInfinity);
            Assert.InRange(parts.Sum(p => p.Width + p.SpaceBefore), whole.Width - 1.5, whole.Width + 0.01);
            Assert.Equal(whole.Baseline, parts.Max(p => p.Baseline), 3);
            Assert.Equal(whole.Height - whole.Baseline, parts.Max(p => p.Height - p.Baseline), 3);
        }
        // Word: "aaa+", "bbb=", "(c-", "d)", never behind a comma or in a fraction
        Assert.Equal(4, Factory.CreateSegments(new MathEquation(LinearParser.Parse("aaa+b,b=(c-d)")), 11, Colors.Black).Count);
        Assert.Single(Factory.CreateSegments(new MathEquation(LinearParser.Parse("(a+b)/(c+d)")), 11, Colors.Black));
        Assert.Single(Factory.CreateSegments(new MathEquation(LinearParser.Parse("-a")), 11, Colors.Black));
    }

    [Theory]
    [InlineData("left", 0)]
    [InlineData("center", 0.5)]
    [InlineData("right", 1)]
    public void Justification(string jc, double where)
    {
        var p = Draw($"<m:oMathPara><m:oMathParaPr><m:jc m:val=\"{jc}\"/></m:oMathParaPr><m:oMath><m:r><m:t>a=b</m:t></m:r></m:oMath></m:oMathPara>", true, 400);
        Assert.Equal(400, p.Width);
        Assert.Equal((400 - p.ContentWidth) * where, p.ContentLeft, 3);
    }

    [Fact]
    public void Numbered_equation_reaches_the_margin()
    {
        var p = Draw("<m:oMathPara><m:oMath><m:eqArr><m:eqArrPr><m:maxDist m:val=\"1\"/></m:eqArrPr><m:e><m:r><m:t>E=mc#(1)</m:t></m:r></m:e></m:eqArr></m:oMath></m:oMathPara>", true, 400);
        var glyphs = Glyphs.Of(p).Where(g => g.Kind == "g").OrderBy(g => g.X).ToList();
        Assert.Equal(400, glyphs[^1].X + glyphs[^1].W, 1);
        Assert.InRange(glyphs[0].X, 130, 190);
    }

    [Fact]
    public void Brackets_and_roots_grow_with_their_content()
    {
        foreach (var (a, b) in new[] { ("(x)", "(x/y)"), ("(x/y)", "((x/y)/(z/w))"), ("√x", "√(x/y)"), ("{x}", "{x/y}") })
            Assert.True(Draw(a).Height < Draw(b).Height, a);
        // taller than the biggest form in the font: put together from pieces
        var tall = Draw("(■(1@2@3@4@5@6@7@8@9))");
        Assert.True(Glyphs.Of(tall).Count(g => g.Kind == "g") > 9 + 2);
    }

    [Fact]
    public void Places_and_points_agree()
    {
        foreach (var e in All.Where(e => !e.Contains("phant") && !e.Contains("maxDist") && !e.Contains('⬄')))
        {
            var p = Factory.CreateForEditing(SampleDocument.Read(e, true, SampleDocument.Size(40)), 20, Colors.Black, true, 420);
            var editor = new MathEditor(p.Equation);
            for (var n = 0; n < 60; n++)
            {
                var at = p.CaretAt(editor.Caret);
                Assert.True(at.Height > 2 && at.X > -9 && at.X < p.Width + 9, $"{e} {editor.Caret} {at}");
                var hit = p.HitTest(new Point(at.X, at.Y + at.Height * 0.6));
                Assert.NotNull(p.Equation.RowAt(hit));
                // the caret found there stands (nearly) where it was looked for
                var found = p.CaretAt(hit);
                Assert.True(Math.Abs(found.X - at.X) < 14, $"{e}: {editor.Caret} at {at} found {hit} at {found}");
                if (!editor.Move(1)) break;
            }
        }
    }

    [Fact]
    public void Vertical_movement()
    {
        string From(string e, MathPlace place, int step)
        {
            var p = Factory.CreateForEditing(new MathEquation(LinearParser.Parse(e)) { Display = true }, 20, Colors.Black, true, 400);
            return VerticalMove.From(p, place, step, p.CaretAt(place).X)?.ToString() ?? "out";
        }
        var start = MathPlace.Start;
        Assert.Equal("0:0/1.0", From("a/b", start.Into(0, 0), 1));
        Assert.Equal("0:0/0.1", From("a/b", start.Into(0, 1, 1), -1));
        Assert.Equal("out", From("a/b", start.Into(0, 0), -1));
        Assert.Equal("0:0/1.0", From("x^2", start.Into(0, 0, 1), -1));
        Assert.Equal("0:0/1.1", From("x^2+1", start with { Offset = 1 }, -1));
        Assert.Equal("0:0/0.0/2.0", From("■(a&b@c&d)/e", start.Into(0, 0).Into(0, 0), 1));
        Assert.Equal("out", From("x", start, 1));
    }

    // ───────────── the control, laid out without a window ─────────────

    private static void OnSta(Action test)
    {
        Exception? error = null;
        var t = new Thread(() =>
        {
            try
            {
                test();
            }
            catch (Exception e)
            {
                error = e;
            }
        });
        t.SetApartmentState(ApartmentState.STA);
        t.Start();
        t.Join();
        if (error is not null) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Throw(error);
    }

    private sealed class FakeClipboard : IMathClipboard
    {
        public string? Omml, Text;

        public (string? Omml, string? Text) Read() => (Omml, Text);

        public void Write(string omml, string text) => (Omml, Text) = (omml, text);
    }

    [Fact]
    public void Box_edits_like_the_page_draws() => OnSta(() =>
    {
        var clipboard = new FakeClipboard();
        var box = new MathEditorBox { Clipboard = clipboard, Zoom = 1.5 };
        var equation = new MathEquation(LinearParser.Parse("x=(a+b)/c")) { Display = true };
        box.Load(equation, Factory, 12, Colors.Black, 300);
        box.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
        box.Arrange(new Rect(box.DesiredSize));
        var drawn = Factory.Create(equation, 12, Colors.Black, true, 300);
        Assert.Equal(drawn.Width * 2, box.ActualWidth, 3);
        Assert.Equal(drawn.Height * 2, box.ActualHeight, 3);

        int changed = 0, sized = 0, committed = 0, emptied = 0;
        var left = new List<MathExit>();
        box.Changed += (_, _) => changed++;
        box.PieceChanged += (_, _) => sized++;
        box.Committed += (_, _) => committed++;
        box.Emptied += (_, _) => emptied++;
        box.Exited += (_, side) => left.Add(side);

        box.Enter(MathExit.Right);
        box.Editor.Type("+1/2 ");
        Assert.True(changed >= 5);
        Assert.Equal(0, sized);
        Assert.Contains("<m:f>", box.Omml);
        Assert.True(box.Press(Key.Right, false, false));
        box.Press(Key.Left, false, false);
        box.Press(Key.Up, false, false);
        box.Press(Key.Down, false, false);
        box.Press(Key.Down, false, false);
        box.Press(Key.Home, true, false);
        box.Press(Key.Left, false, false);
        Assert.Equal([MathExit.Right, MathExit.Down, MathExit.Left], left);

        ApplicationCommands.SelectAll.Execute(null, box);
        ApplicationCommands.Copy.Execute(null, box);
        Assert.Equal("x=(a+b)/c+1/2", clipboard.Text);
        Assert.Contains("xmlns:m=", clipboard.Omml);
        box.Editor.SetCaret(MathPlace.Start.Into(2, 0));
        box.Editor.Type("1/2/3 ");
        Assert.True(sized > 0);
        box.Editor.SelectAll();
        ApplicationCommands.Cut.Execute(null, box);
        Assert.True(box.Editor.Equation.IsEmpty);
        ApplicationCommands.Paste.Execute(null, box);
        Assert.Equal("x={{{1|2}|3}a+b|c}+{1|2}", Shape.Of(box.Editor.Equation.Lines[0]));
        ApplicationCommands.Undo.Execute(null, box);
        Assert.True(box.Editor.Equation.IsEmpty);
        box.Press(Key.Back, false, false);
        Assert.Equal(1, emptied);
        box.Press(Key.Enter, false, false);
        Assert.Equal(1, committed);
    });

    [Fact]
    public void Box_is_drawn_with_selection_and_empty_slots() => OnSta(() =>
    {
        var box = new MathEditorBox { Zoom = 2, Clipboard = new FakeClipboard() };
        box.Load(new MathEquation(LinearParser.Parse("∑_(i=1)^n▒(x_i+()/2)=√(&)")) { Display = true }, Factory, 14, Colors.Black, 260);
        box.Editor.Select(MathPlace.Start.Into(0, 2).Into(0, 0), MathPlace.Start.Into(0, 2).Into(0, 0, 2));
        box.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
        box.Arrange(new Rect(box.DesiredSize));
        Pictures.Save("editor", box.ActualWidth, box.ActualHeight, 1, dc => dc.DrawRectangle(new VisualBrush(box) { Stretch = Stretch.None }, null, new Rect(box.RenderSize)));
    });

    [Fact]
    public void Preview_fits_its_space() => OnSta(() =>
    {
        var p = new MathPreview { Content = MathGallery.Equations[0].Content, FontSize = 40 };
        p.Measure(new Size(60, 30));
        Assert.True(p.DesiredSize is { Width: <= 60 and > 20, Height: <= 30 and > 5 });
    });

    [Fact]
    public void Drawing_from_many_threads()
    {
        var expected = All.Select(e => Draw(e).Width).ToArray();
        Parallel.For(0, 4, new ParallelOptions { MaxDegreeOfParallelism = 3 }, _ => Assert.Equal(expected, All.Select(e => Draw(e).Width).ToArray()));
    }
}
