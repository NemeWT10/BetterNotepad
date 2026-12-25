using System.Globalization;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Editing;

namespace BetterNotepad.Office.Tests.Sheet;

/// <summary>Looking for the number that makes a formula give a wanted value.</summary>
public class GoalSeekTests
{
    private static Workbook Book(params (string Cell, object Content)[] cells)
    {
        var b = Workbook.New(SheetCulture.English);
        foreach (var (cell, content) in cells) Put(b, b.Sheets[0], cell, content);
        return b;
    }

    private static void Put(Workbook b, Worksheet s, string cell, object content)
    {
        var c = CellRef.Parse(cell)!.Value;
        if (content is string { Length: > 0 } t && t[0] == '=') b.Editor.SetFormula(s, c.Row, c.Column, t[1..]);
        else b.Editor.SetValue(s, c.Row, c.Column, content is string text ? CellValue.Of(text) : CellValue.Of(Convert.ToDouble(content)));
    }

    private static GoalSeekResult Seek(Workbook b, string set, double goal, string by, Worksheet? setOn = null, Worksheet? byOn = null)
    {
        var s = b.Sheets[0];
        return b.Editor.SeekGoal(setOn ?? s, CellRef.Parse(set)!.Value, goal, byOn ?? s, CellRef.Parse(by)!.Value).Task.GetAwaiter().GetResult()!;
    }

    /// <summary>Formula of A1, start (null = blank), goal, the expected number.</summary>
    [Theory]
    [InlineData("2*A1+3", 0.0, 13.0, 5.0)]
    [InlineData("2*A1+3", null, 13.0, 5.0)]
    [InlineData("A1*0.23", 100.0, 1.0, 1 / 0.23)]
    [InlineData("A1^3", 1.0, 27.0, 3.0)]
    [InlineData("A1^3", null, -27.0, -3.0)]
    [InlineData("A1^9", 1.0, 0.000001, 0.21544346900318845)]
    [InlineData("EXP(50*A1)", 0.0, 1e12, 0.55262042231857)]
    [InlineData("LN(A1)", 1.0, -5.0, 0.006737946999085467)]
    [InlineData("SQRT(A1)", 1.0, 40.0, 1600.0)]
    [InlineData("1/A1", 1.0, 0.001, 1000.0)]
    [InlineData("1/A1", null, 4.0, 0.25)]
    [InlineData("(A1-3)^2", 0.0, 0.0, 3.0)]
    [InlineData("(A1-3)^2+5", 10.0, 5.0, 3.0)]
    [InlineData("-PMT(A1/12,360,300000)", 0.05, 2000.0, 0.07020275)]
    [InlineData("-PMT(5%/12,A1,20000)", 12.0, 500.0, 43.848271234391)]
    [InlineData("-PMT(4%/12,240,A1)", null, 1500.0, 247532.79)]
    [InlineData("-1000+300/(1+A1)+420/(1+A1)^2+680/(1+A1)^3", 0.0, 0.0, 0.1634056)]
    [InlineData("A1-A1*0.19-A1*0.0976-3500", null, 0.0, 4912.970241437394)]
    [InlineData("INT(A1/3)", 0.0, 7.0, null)]
    [InlineData("ROUND(A1*1.23,2)", 10.0, 999.99, null)]
    [InlineData("IF(A1<100,A1,A1*0.9)", 10.0, 900.0, 1000.0)]
    [InlineData("A1*1000000", 1.0, 0.5, 0.0000005)]
    [InlineData("A1/1000000", 1.0, 0.5, 500000.0)]
    [InlineData("SIN(A1)", 0.5, 0.8, 0.9272952180016122)]
    [InlineData("A1+1000000000", 5.0, 0.0, -1000000000.0)]
    [InlineData("ATAN(A1)", 0.0, 1.5, 14.101419947171719)]
    [InlineData("TANH(A1-40)", 0.0, 0.5, 40.549306144334055)]
    [InlineData("NORM.S.DIST(A1,TRUE)", 0.0, 0.975, 1.959963984540054)]
    public void Finds_the_number(string formula, double? start, double goal, double? expected)
    {
        using var b = Book(("B1", "=" + formula));
        if (start is { } x) Put(b, b.Sheets[0], "A1", x);
        var r = Seek(b, "B1", goal, "A1");
        Assert.True(r.Reached, $"{r}");
        Assert.True(Math.Abs(r.Value - goal) <= Math.Max(1e-9, 1e-9 * Math.Abs(goal)), $"{r}");
        if (expected is { } e) Assert.True(Math.Abs(r.Input - e) <= 1e-5 * Math.Abs(e) + 1e-9, $"{r}, expected {e}");
        Assert.True(b.Sheets[0].Value(0, 0) == (start is { } y ? CellValue.Of(y) : default)); // nothing is changed by looking
    }

    [Theory]
    [InlineData("A1^2", -5.0)]
    [InlineData("IF(A1<10,1,3)", 2.0)]
    [InlineData("1/A1", 0.0)]
    [InlineData("SQRT(A1-5)", -1.0)]
    public void Says_when_there_is_none(string formula, double goal)
    {
        using var b = Book(("A1", 1), ("B1", "=" + formula));
        var r = Seek(b, "B1", goal, "A1");
        // 1/x comes as near to 0 as one likes
        Assert.True(formula == "1/A1" == r.Reached, $"{r}");
        Assert.True(r.Tries <= 403); // 100 rounds of four, and three for a shorter number
        Assert.True(r.Depends || formula == "SQRT(A1-5)", $"{r}");
    }

    [Fact]
    public void Says_when_the_formula_does_not_depend_on_the_cell()
    {
        using var b = Book(("A1", 1), ("C1", 4), ("B1", "=C1*2"));
        var r = Seek(b, "B1", 10, "A1");
        Assert.False(r.Reached);
        Assert.False(r.Depends);
    }

    [Fact]
    public void Follows_formulas_over_sheets_ranges_names_and_spills()
    {
        using var b = Book(("A1", 100), ("A2", 200), ("A3", "=SUM(A1:A2)"));
        var s = b.Sheets[0];
        var other = b.Editor.AddSheet(1, "Other");
        b.Editor.SetName(new DefinedName("Rate", "Other!$B$1"));
        Put(b, other, "B1", 0.1);
        Put(b, other, "A1", "=Sheet1!A3*(1+Rate)");
        Put(b, other, "D1", "=SEQUENCE(3)*A1");
        Put(b, s, "C1", "=SUM(Other!D:D)");
        Assert.Equal(1980, s.Value(0, 2).Number, 6);
        var r = Seek(b, "C1", 3960, "B1", s, other);
        Assert.Equal(1.2, r.Input, 9);
        r = Seek(b, "C1", 3300, "A2");
        Assert.Equal(400, r.Input, 6);
        Assert.Equal(1980, s.Value(0, 2).Number, 6);
    }

    [Fact]
    public void A_spill_that_grows_with_the_number_is_followed()
    {
        using var b = Book(("A1", 3), ("C1", "=SEQUENCE(A1)"), ("B1", "=SUM(C:C)"));
        var r = Seek(b, "B1", 5050, "A1");
        Assert.True(r.Reached);
        Assert.InRange(r.Input, 100, 100.999999);
        Assert.Equal(6, b.Sheets[0].Value(0, 1).Number);
        Assert.True(b.Sheets[0].Value(3, 2).IsEmpty);
    }

    [Fact]
    public void Circular_models_are_computed_as_the_workbook_says()
    {
        using var b = Book(("A1", 1000));
        b.IterationSetting = new BetterNotepad.Sheet.Formulas.Iteration(100, 1e-9);
        Put(b, b.Sheets[0], "B1", "=A1+C1");
        Put(b, b.Sheets[0], "C1", "=B1*0.1");
        var r = Seek(b, "B1", 2000, "A1");
        Assert.True(r.Reached);
        Assert.Equal(1800, r.Input, 3);
    }

    [Fact]
    public void The_limits_of_the_workbook_count()
    {
        using var b = Book(("A1", 1), ("B1", "=A1^9"));
        b.SeekLimits = new BetterNotepad.Sheet.Formulas.Iteration(1, 0.001);
        var r = Seek(b, "B1", 5e8, "A1");
        Assert.False(r.Reached);
        Assert.InRange(r.Tries, 1, 4);
    }

    [Fact]
    public void Checks_the_cells()
    {
        using var b = Book(("A1", 1), ("B1", "=A1*2"), ("C1", "text"), ("D1", "=SEQUENCE(2)"));
        var s = b.Sheets[0];
        GoalSeekProblem Check(string set, string by) => b.Editor.CheckGoal(s, CellRef.Parse(set)!.Value, s, CellRef.Parse(by)!.Value);
        Assert.Equal(GoalSeekProblem.None, Check("B1", "A1"));
        Assert.Equal(GoalSeekProblem.None, Check("B1", "Z9"));
        Assert.Equal(GoalSeekProblem.NoFormula, Check("A1", "A1"));
        Assert.Equal(GoalSeekProblem.NoFormula, Check("Z1", "A1"));
        Assert.Equal(GoalSeekProblem.ChangesFormula, Check("B1", "B1"));
        Assert.Equal(GoalSeekProblem.ChangesFormula, Check("B1", "D2"));
        Assert.Equal(GoalSeekProblem.ChangesText, Check("B1", "C1"));
        b.Editor.SetProtection(s, new SheetProtection { Enabled = true });
        Assert.Equal(GoalSeekProblem.Protected, Check("B1", "A1"));
    }

    [Fact]
    public void A_trial_is_one_step_or_none()
    {
        using var b = Book(("A1", 1), ("B1", "=A1*2"));
        var s = b.Sheets[0];
        b.Editor.SetValue(s, 5, 5, CellValue.Of(1.0));
        b.Editor.Undo();
        var depth = b.Editor.UndoDepth;
        var modified = b.Editor.SavePoint;
        var trial = b.Editor.TryValue(s, default, 7, "Edit.GoalSeek");
        Assert.Equal(14, s.Value(0, 1).Number);
        Assert.False(b.Editor.CanRedo);
        trial.TakeBack();
        Assert.Equal(2, s.Value(0, 1).Number);
        Assert.Equal(depth, b.Editor.UndoDepth);
        Assert.Same(modified, b.Editor.SavePoint);
        Assert.True(b.Editor.CanRedo); // what could be repeated before still can
        b.Editor.Redo();
        Assert.Equal(1, s.Value(5, 5).Number);
        trial = b.Editor.TryValue(s, default, 8, "Edit.GoalSeek");
        b.Editor.SetValue(s, 9, 9, CellValue.Of(1.0));
        Assert.False(trial.IsLast);
        trial.TakeBack();
        Assert.Equal(16, s.Value(0, 1).Number);
    }

    [Fact]
    public void Can_wait_go_step_by_step_and_be_stopped()
    {
        using var b = Book(("A1", 1), ("B1", "=A1^2"));
        using var first = new ManualResetEventSlim();
        using var go = new ManualResetEventSlim();
        var tries = 0;
        var s = b.Sheets[0];
        var seek = b.Editor.SeekGoal(s, new CellRef(0, 1), 1e6, s, default, _ =>
        {
            Interlocked.Increment(ref tries);
            first.Set();
            go.Wait();
        });
        first.Wait();
        seek.Pause();
        go.Set();
        Thread.Sleep(30);
        Assert.Equal(1, Volatile.Read(ref tries));
        seek.Step();
        Assert.True(SpinWait.SpinUntil(() => Volatile.Read(ref tries) == 2, 60000));
        Thread.Sleep(30);
        Assert.Equal(2, Volatile.Read(ref tries));
        Assert.True(seek.IsPaused);
        // an edit ends it, also while it waits
        b.Editor.SetValue(s, 3, 3, CellValue.Of(1.0));
        Assert.True(seek.Task.IsCompleted);
        Assert.Null(seek.Task.Result);
        Assert.NotNull(seek.Best);
        Assert.Null(b.Seeking);
    }

    [Fact]
    public void Resumed_it_comes_to_the_same_result()
    {
        using var b = Book(("A1", 1), ("B1", "=A1^2"));
        var s = b.Sheets[0];
        GoalSeek? seek = null;
        using var ready = new ManualResetEventSlim();
        seek = b.Editor.SeekGoal(s, new CellRef(0, 1), 1e6, s, default, p =>
        {
            ready.Wait();
            if (p.Tries == 3) seek!.Pause();
        });
        ready.Set();
        Assert.True(SpinWait.SpinUntil(() => seek.IsPaused, 60000));
        seek.Resume();
        Assert.Equal(1000, seek.Task.GetAwaiter().GetResult()!.Input);
    }

    /// <summary>Sixty goals Excel sought: whatever it reached is reached here, at least as exactly and not at a root farther away.</summary>
    [Fact]
    public void At_least_as_good_as_Excel()
    {
        var problems = new List<string>();
        using var w = Workbook.New(SheetCulture.English);
        var (e, s) = (w.Editor, w.Active);
        e.RenameSheet(s, "S1");
        string[] goal = [];
        double start = 0;
        GoalSeekResult? ours = null;
        foreach (var line in File.ReadLines(Path.Combine(Folder(), "Behaviour", "Truth", "goalseek.txt")))
        {
            var a = line.Length > 2 ? line[2..].Split('\t') : [];
            switch (line.Length > 0 ? line[0] : ' ')
            {
                case '>' when a[0] == "f": e.SetInput(s, CellRef.Parse(a[1])!.Value.Row, CellRef.Parse(a[1])!.Value.Column, a[2]); break;
                case '>' when a[0] == "addsheet": s = e.AddSheet(w.Sheets.Count, a[1]); break;
                case '>' when a[0] == "sheet": s = w.Sheet(a[1])!; break;
                case '>' when a[0] == "number": e.SetValue(s, CellRef.Parse(a[1])!.Value.Row, CellRef.Parse(a[1])!.Value.Column, CellValue.Of(double.Parse(a[2], CultureInfo.InvariantCulture))); break;
                case '>' when a[0] == "goal":
                    goal = a;
                    var by = CellRef.Parse(a[3])!.Value;
                    start = s.Value(by.Row, by.Column) is { Kind: ValueKind.Number } n ? n.Number : 0;
                    ours = e.CheckGoal(s, CellRef.Parse(a[1])!.Value, s, by) == GoalSeekProblem.None ? e.SeekGoal(s, CellRef.Parse(a[1])!.Value, double.Parse(a[2], CultureInfo.InvariantCulture), s, by).Task.GetAwaiter().GetResult() : null;
                    break;
                case '=' when goal.Length > 0 && line.StartsWith("= True", StringComparison.Ordinal):
                    var (input, value, wanted) = (Read(line.Split(' ')[2]), Read(line.Split(' ')[4]), Read(goal[2]));
                    if (ours is not { Reached: true } o || Math.Abs(o.Value - wanted) > Math.Abs(value - wanted) + 1e-12 * Math.Max(1, Math.Abs(wanted))) problems.Add($"{string.Join(' ', goal)}: {line[2..]}, here {ours?.Reached} {ours?.Input} -> {ours?.Value}");
                    // where Excel stopped early (it is content with 0.001) the places cannot be compared
                    else if (Math.Abs(value - wanted) <= 1e-9 * Math.Max(1, Math.Abs(wanted)) && Math.Abs(o.Input - start) > Math.Abs(input - start) * 1.1 + 0.1) problems.Add($"{string.Join(' ', goal)}: Excel went to {input}, here to {o.Input}");
                    break;
            }
        }
        Assert.True(problems.Count == 0, string.Join("\n", problems));

        static string Folder([System.Runtime.CompilerServices.CallerFilePath] string here = "") => Path.GetDirectoryName(here)!;

        static double Read(string t) => double.Parse(t, CultureInfo.InvariantCulture);
    }
}
