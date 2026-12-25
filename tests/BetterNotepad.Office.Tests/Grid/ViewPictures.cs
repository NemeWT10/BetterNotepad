using System.Windows.Input;
using BetterNotepad.Sheet;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>Pictures of the whole view in both themes, to look at: bar, tabs, editor, selection, marks.</summary>
public sealed class ViewPictures
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TheWholeView(bool dark)
    {
        if (GridHarness.Corpus is not { } corpus || !File.Exists(Path.Combine(corpus, "xlsx", "01-budget.xlsx"))) return;
        GridHarness.OnUi(() =>
        {
            var name = dark ? "view-dark-" : "view-light-";
            using var h = new ViewHarness(GridHarness.Open(Path.Combine(corpus, "xlsx", "01-budget.xlsx")), dark: dark);
            h.Select("C6:E9");
            GridHarness.Pump();
            GridHarness.Save(GridHarness.Draw(h.View, 1000, 560), name + "selection");
            h.Select("J5");
            h.View.BeginEdit("=SUMA(B5:C9)*D");
            h.Letters("5");
            GridHarness.Save(GridHarness.Draw(h.View, 1000, 560), name + "formula");
            h.View.CancelEdit();
            h.Book.Editor.Freeze(h.Sheet, 4, 1);
            h.View.ZoomStep(1);
            h.Select("B5").Key(Key.C, ctrl: true).Select("D7:D8");
            h.View.Selection!.Add(ViewHarness.R("F10:G12"), false);
            h.View.DarkSheet = dark;
            GridHarness.Save(GridHarness.Draw(h.View, 1000, 560, 144), name + "zoom");
        });
    }

    [Fact]
    public void ARightToLeftSheetIsMirrored()
    {
        GridHarness.OnUi(() =>
        {
            using var h = new ViewHarness();
            h.Fill("A1", ["pierwsza", "druga", 3], ["długi tekst, który się nie mieści", null, 5]);
            h.Book.Editor.SetView(h.Sheet, h.Sheet.View with { RightToLeft = true });
            h.Select("B2");
            GridHarness.Save(GridHarness.Draw(h.View, 700, 300), "view-right-to-left");
            Assert.True(h.View.Surface.Mirrored);
        });
    }
}
