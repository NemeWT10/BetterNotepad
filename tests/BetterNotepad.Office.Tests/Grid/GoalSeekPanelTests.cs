using System.Windows.Input;
using BetterNotepad.Office.Tests.WordViews;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf.Controls;
using BetterNotepad.UI.Themes;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>Goal seeking as the user meets it: the panel, cells taken from the sheet, messages, keeping and taking back.</summary>
public sealed class GoalSeekPanelTests
{
    private static ViewHarness Loan(bool polish = true)
    {
        var h = new ViewHarness(Workbook.New(polish ? SheetCulture.Polish : SheetCulture.English), polish);
        h.Fill("A1", polish ? ["Kwota kredytu", 300000] : ["Loan", 300000], polish ? ["Oprocentowanie", 0.05] : ["Interest", 0.05], polish ? ["Liczba rat", 360] : ["Payments", 360]);
        h.Type("A4", polish ? "Rata" : "Payment").Type("B4", polish ? "=-PMT(B2/12;B3;B1)" : "=-PMT(B2/12,B3,B1)");
        h.Select("B1:B1").View.SetNumberFormat("#,##0");
        h.Select("B2").View.SetNumberFormat("0.00%");
        h.Select("B4").View.SetNumberFormat("#,##0.00");
        h.View.SetColumnWidth(18);
        h.Select("A1").View.SetColumnWidth(18);
        return h;
    }

    private static void Click(ViewHarness h, string cell)
    {
        var r = h.View.Surface.CellRect(ViewHarness.R(cell));
        h.View.Click(new System.Windows.Point(r.X + r.Width / 2, r.Y + r.Height / 2));
    }

    private static void Finish(ViewHarness h)
    {
        h.View.HandleKeyInGoal(Key.Enter);
        for (var i = 0; i < 2000 && !h.View.GoalTask.IsCompleted; i++)
        {
            GridHarness.Pump();
            Thread.Sleep(1);
        }
        h.View.GoalTask.GetAwaiter().GetResult();
    }

    [Fact]
    public void Cells_are_clicked_and_the_result_is_kept_as_one_step() => GridHarness.OnUi(() =>
    {
        using var h = Loan();
        h.Select("B4").View.RequestDialog("goalSeek");
        var p = h.View.GoalPanel!;
        Assert.Equal("B4", p.SetCell.Text); // the formula that is selected
        p.Goal.Text = "2 000,00";
        Click(h, "B2");
        Assert.Equal("B2", p.ByCell.Text);
        Assert.Equal("B4", h.Active); // the selection stays
        Assert.Equal(2, h.View.MarkCount);
        var steps = h.Book.Editor.UndoDepth;
        Finish(h);
        Assert.Equal(GoalSeekPanel.Stage.Done, p.Now);
        Assert.Equal("Znaleziono rozwiązanie dla komórki B4.", p.Says);
        Assert.Equal(("2000", "2000"), (p.Shown.Goal, p.Shown.Now));
        Assert.StartsWith("7,020304", p.Shown.By); // as in the cell, with more digits
        Assert.Equal("7,02%", h.Text("B2"));
        Finish(h);
        Assert.Null(h.View.GoalPanel);
        Assert.Equal(steps + 1, h.Book.Editor.UndoDepth);
        Assert.Equal("2 000,00", h.Text("B4").Replace('\u00A0', ' '));
        h.View.Undo();
        Assert.Equal("5,00%", h.Text("B2"));
    });

    [Fact]
    public void Cancel_puts_everything_back() => GridHarness.OnUi(() =>
    {
        using var h = Loan();
        h.Type("D1", "x").View.Undo();
        var steps = h.Book.Editor.UndoDepth;
        h.Select("B4").View.RequestDialog("goalSeek");
        h.View.GoalPanel!.Goal.Text = "1500";
        h.View.GoalPanel.ByCell.Text = "b1";
        Finish(h);
        Assert.NotEqual("300 000", h.Text("B1").Replace('\u00A0', ' '));
        h.Key(Key.Escape);
        Assert.Null(h.View.GoalPanel);
        Assert.Equal("300 000", h.Text("B1").Replace('\u00A0', ' '));
        Assert.Equal(steps, h.Book.Editor.UndoDepth);
        Assert.True(h.View.CanRedo);
    });

    [Theory]
    [InlineData("", "10", "B1", "Podaj adres jednej komórki, np. B5.")]
    [InlineData("B1:B3", "10", "B1", "Podaj adres jednej komórki, np. B5.")]
    [InlineData("B1", "10", "B2", "Komórka B1 musi zawierać formułę.")]
    [InlineData("B4", "abc", "B2", "Wartość musi być liczbą.")]
    [InlineData("B4", "", "B2", "Wartość musi być liczbą.")]
    [InlineData("B4", "10", "nic", "Podaj adres jednej komórki, np. B5.")]
    [InlineData("B4", "10", "B4", "Komórka B4 zawiera wynik formuły. Zmieniać można tylko komórkę z liczbą albo pustą.")]
    [InlineData("B4", "10", "A1", "Komórka A1 musi zawierać liczbę albo być pusta.")]
    [InlineData("B4", "10", "D9", "Wynik w komórce B4 nie zależy od komórki D9.")]
    public void Wrong_input_is_told_in_the_panel(string set, string goal, string by, string says) => GridHarness.OnUi(() =>
    {
        using var h = Loan();
        h.Select("B4").View.RequestDialog("goalSeek");
        var p = h.View.GoalPanel!;
        (p.SetCell.Text, p.Goal.Text, p.ByCell.Text) = (set, goal, by);
        var steps = h.Book.Editor.UndoDepth;
        Finish(h);
        Assert.Equal(GoalSeekPanel.Stage.Asking, p.Now);
        Assert.Equal(says, p.Says);
        Assert.Equal(steps, h.Book.Editor.UndoDepth);
        p.Goal.Text = "11"; // typing on takes the complaint away
        Assert.Equal("", p.Says);
    });

    [Fact]
    public void Cells_of_other_sheets_and_names_are_understood() => GridHarness.OnUi(() =>
    {
        using var h = Loan();
        var first = h.Sheet;
        h.Book.Editor.SetName(new DefinedName("Procent", "Arkusz1!$B$2"));
        var other = h.Book.Editor.AddSheet(1, "Moje dane");
        h.Book.Editor.SetFormula(other, 0, 0, "Arkusz1!B4*12");
        h.View.ShowSheet(other);
        h.Select("A1").View.RequestDialog("goalSeek");
        var p = h.View.GoalPanel!;
        p.Goal.Text = "24000";
        h.View.ShowSheet(first);
        Assert.Equal(0, h.View.MarkCount); // A1 means the other sheet
        Click(h, "B2");
        Assert.Equal("Arkusz1!B2", p.ByCell.Text);
        Assert.Equal(1, h.View.MarkCount);
        p.ByCell.Text = "procent";
        Finish(h);
        Assert.Equal(GoalSeekPanel.Stage.Done, p.Now);
        Assert.Same(other, h.Sheet);
        h.Key(Key.Escape);
        h.View.ShowSheet(first);
        h.Select("B4").View.RequestDialog("goalSeek");
        h.View.ShowSheet(other);
        h.View.GoalPanel!.Goal.Text = "1";
        Click(h, "C3");
        Assert.Equal("'Moje dane'!C3", h.View.GoalPanel.ByCell.Text);
    });

    [Fact]
    public void An_edit_elsewhere_keeps_the_result() => GridHarness.OnUi(() =>
    {
        using var h = Loan();
        h.Select("B4").View.RequestDialog("goalSeek");
        h.View.GoalPanel!.Goal.Text = "1500";
        h.View.GoalPanel.ByCell.Text = "B1";
        Finish(h);
        var found = h.Text("B1");
        h.Type("D1", "7");
        Assert.Null(h.View.GoalPanel);
        Assert.Equal(found, h.Text("B1"));
        Assert.Equal("7", h.Text("D1"));
    });

    [Fact]
    public void A_result_that_is_not_reached_is_said() => GridHarness.OnUi(() =>
    {
        using var h = Loan();
        h.Type("D1", "=B2^2");
        h.View.RequestDialog("goalSeek");
        h.View.GoalPanel!.SetCell.Text = "D1";
        h.View.GoalPanel.Goal.Text = "-1";
        h.View.GoalPanel.ByCell.Text = "B2";
        Finish(h);
        Assert.StartsWith("Nie znaleziono rozwiązania", h.View.GoalPanel!.Says);
        Assert.Equal(0, h.Sheet.Value(1, 1).Number, 3);
    });

    /// <summary>To look at: the three stages in three themes and both languages.</summary>
    [Theory]
    [InlineData("aurora", true)]
    [InlineData("graphite", false)]
    [InlineData("daylight", true)]
    [InlineData("daylight", false)]
    [InlineData("aurora", false)]
    [InlineData("graphite", true)]
    public void Pictures(string theme, bool polish) => GridHarness.OnUi(() =>
    {
        using var h = Loan(polish);
        h.View.Resources.MergedDictionaries.Add(SlidesViews.SlidesHarness.WithScrollBars(TestTheme.Of(Palettes.ById(theme))));
        var name = $"goal-{theme}-{(polish ? "pl" : "en")}-";
        h.Select("B4").View.RequestDialog("goalSeek");
        var p = h.View.GoalPanel!;
        p.Goal.Text = "2000";
        Click(h, "B2");
        Save("1-ask");
        p.ByCell.Text = "A1";
        Finish(h);
        Save("2-problem");
        p.ByCell.Text = "B2";
        p.Seek("B4", "2000", "B2");
        p.Progress(h.View.Labels.Format("goal.seeking", 17), polish ? "1973,45" : "1973.45", polish ? "6,87%" : "6.87%");
        p.Paused(true);
        Save("3-paused");
        p.Ask(null);
        Finish(h);
        Save("4-done");

        void Save(string stage)
        {
            for (var until = Environment.TickCount64 + 260; Environment.TickCount64 < until; Thread.Sleep(5)) GridHarness.Pump(); // the panel comes in with a movement
            GridHarness.Save(GridHarness.Draw(h.View, 860, 330, 144), name + stage);
        }
    });
}
