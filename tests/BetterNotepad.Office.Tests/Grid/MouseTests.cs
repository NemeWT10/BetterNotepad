using System.Windows;
using System.Windows.Input;
using BetterNotepad.Sheet;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>What the mouse does on the sheet, driven by places instead of a real mouse.</summary>
public sealed class MouseTests
{
    private static void With(Action<ViewHarness> test) => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness();
        test(h);
    });

    /// <summary>The middle of a cell or range on the surface.</summary>
    private static Point At(ViewHarness h, string range)
    {
        h.View.UpdateLayout();
        var r = h.View.Surface.CellRect(ViewHarness.R(range));
        return new Point(r.X + r.Width / 2, r.Y + r.Height / 2);
    }

    private static Point Head(ViewHarness h, string column, bool edge = false)
    {
        var r = h.View.Surface.CellRect(ViewHarness.R(column + "1"));
        return new Point(edge ? r.Right - 1 : r.X + r.Width / 2, GridHarness.Px(8));
    }

    [Fact]
    public void ClicksSelect() => With(h =>
    {
        h.View.Click(At(h, "C4"));
        Assert.Equal("C4", h.Selected);
        h.View.Click(At(h, "E6"), mods: ModifierKeys.Shift);
        Assert.Equal(("C4:E6", "C4"), (h.Selected, h.Active));
        h.View.Click(At(h, "B2"), mods: ModifierKeys.Control);
        Assert.Equal(("C4:E6,B2", "B2"), (h.Selected, h.Active));
        h.View.DragMouse(At(h, "B2"), At(h, "D3"));
        Assert.Equal("B2:D3", h.Selected);
        h.View.Click(Head(h, "C"));
        Assert.Equal(ViewHarness.R("C:C"), h.View.Selection!.Current);
        h.View.DragMouse(Head(h, "B"), Head(h, "D"));
        Assert.Equal(ViewHarness.R("B:D"), h.View.Selection.Current);
        h.View.Click(new Point(3, 3));
        Assert.Equal(CellRef.MaxRows, h.View.Selection.Current.Rows);
    });

    [Fact]
    public void EdgesResizeAndFit() => With(h =>
    {
        h.Type("B1", "długi tekst w komórce");
        var from = Head(h, "B", edge: true);
        h.View.DragMouse(from, from + new Vector(GridHarness.Px(36), 0));
        Assert.Equal(100, h.Sheet.ColumnPixels(1));
        h.Key(Key.Z, ctrl: true);
        Assert.Equal(64, h.Sheet.ColumnPixels(1));
        h.View.UpdateLayout();
        h.View.Click(Head(h, "B", edge: true), clicks: 2);
        Assert.InRange(h.Sheet.ColumnPixels(1), 110, 160);
        // all selected columns take the size of the one that is pulled
        h.Select("D:F");
        h.View.UpdateLayout();
        from = Head(h, "E", edge: true);
        h.View.DragMouse(from, from + new Vector(GridHarness.Px(-24), 0));
        Assert.Equal([40, 40, 40], new[] { 3, 4, 5 }.Select(h.Sheet.ColumnPixels));
        Assert.Same(Cursors.SizeWE, h.View.CursorAt(Head(h, "B", edge: true)));
    });

    [Fact]
    public void DraggingTheFrameMovesAndCopies() => With(h =>
    {
        h.Fill("B2", [1, 2]).Type("D5", "=B2").Select("B2:C2");
        var r = h.View.Surface.CellRect(ViewHarness.R("B2:C2"));
        var frame = new Point(r.X + GridHarness.Px(20), r.Y);
        Assert.Same(Cursors.SizeAll, h.View.CursorAt(frame));
        h.View.DragMouse(frame, frame + new Vector(0, GridHarness.Px(60)));
        Assert.Equal(("", "1", "B5:C5"), (h.Text("B2"), h.Text("B5"), h.Selected));
        Assert.Equal("B5", h.Formula("D5"));
        r = h.View.Surface.CellRect(ViewHarness.R("B5:C5"));
        frame = new Point(r.X + GridHarness.Px(20), r.Y);
        h.View.DragMouse(frame, frame + new Vector(0, GridHarness.Px(40)), mods: ModifierKeys.Control);
        Assert.Equal(("1", "1"), (h.Text("B5"), h.Text("B7")));
        // cells in the way are only replaced after a question
        h.Answer = false;
        h.Fill("B9", ["ważne"]).Select("B5:C5");
        r = h.View.Surface.CellRect(ViewHarness.R("B5:C5"));
        frame = new Point(r.X + GridHarness.Px(20), r.Y);
        h.View.DragMouse(frame, frame + new Vector(0, GridHarness.Px(80)));
        Assert.Single(h.Questions);
        Assert.Equal("ważne", h.Text("B9"));
    });

    [Fact]
    public void TheHandleFillsAndADoubleClickGoesDown() => With(h =>
    {
        h.Fill("A1", ["a", 1], ["b", 2], ["c", null], ["d", null]).Select("B1:B2");
        h.View.UpdateLayout();
        var handle = h.View.Surface.HandleRect;
        var grip = new Point(handle.X + handle.Width / 2, handle.Y + handle.Height / 2);
        Assert.Same(Cursors.Cross, h.View.CursorAt(grip));
        h.View.Click(grip, clicks: 2);
        Assert.Equal(["3", "4"], new[] { "B3", "B4" }.Select(h.Text));
        Assert.Equal("", h.Text("B5"));
        h.View.UpdateLayout();
        handle = h.View.Surface.HandleRect;
        grip = new Point(handle.X + 3, handle.Y + 3);
        h.View.DragMouse(grip, grip + new Vector(0, GridHarness.Px(40)));
        Assert.Equal("6", h.Text("B6"));
    });

    [Fact]
    public void ADoubleClickEditsAndClicksPointWhileTyping() => With(h =>
    {
        h.Fill("A1", [5], [6], [7]).Type("C1", "x");
        h.View.Click(At(h, "C1"), clicks: 2);
        Assert.True(h.View.IsEditing);
        h.Editor.SelectAll();
        h.Editor.SelectedText = "=SUMA(";
        h.Editor.Select(6, 0);
        h.View.DragMouse(At(h, "A1"), At(h, "A3"));
        Assert.Equal("=SUMA(A1:A3", h.Editor.Text);
        h.View.Click(At(h, "B2"), mods: ModifierKeys.Control);
        Assert.Equal("=SUMA(A1:A3;B2", h.Editor.Text);
        h.View.Click(Head(h, "B"));
        Assert.Equal("=SUMA(A1:A3;B:B", h.Editor.Text);
        h.View.PressInEditor(Key.Enter);
        Assert.Equal("18", h.Text("C1"));
        // a click somewhere else ends the input
        h.Select("D1");
        h.View.BeginEdit("abc");
        h.View.Click(At(h, "D7"));
        Assert.Equal(("abc", "D7"), (h.Text("D1"), h.Active));
    });

    [Fact]
    public void GroupsFoldWithTheirButtons() => With(h =>
    {
        h.Fill("A1", [1], [2], [3], [4]).Select("2:3");
        h.View.GroupSelected(1);
        h.View.UpdateLayout();
        var button = h.View.Surface.OutlineButtons.Single(b => b.Rows && b.Index == 3).Area;
        h.View.Click(new Point(button.X + 5, button.Y + 5));
        Assert.True(h.Sheet.IsRowHidden(1) && h.Sheet.IsRowHidden(2));
        h.View.UpdateLayout();
        var two = h.View.Surface.OutlineButtons.Single(b => b.Rows && b.Index == -1 && b.Level == 2).Area;
        h.View.Click(new Point(two.X + 5, two.Y + 5));
        Assert.False(h.Sheet.IsRowHidden(1));
    });

    [Fact]
    public void LinksOpenWithControl() => With(h =>
    {
        h.Book.Editor.SetHyperlink(h.Sheet, new Hyperlink(ViewHarness.R("B2")) { Target = "https://example.com/" });
        h.Book.Editor.SetHyperlink(h.Sheet, new Hyperlink(ViewHarness.R("B3")) { Location = "Arkusz1!D9" });
        h.View.Click(At(h, "B2"));
        Assert.Empty(h.Links);
        h.Select("A1");
        h.View.Click(At(h, "B2"), mods: ModifierKeys.Control);
        Assert.Equal(["https://example.com/"], h.Links);
        h.View.Click(At(h, "B3"), mods: ModifierKeys.Control);
        Assert.Equal("D9", h.Active);
        Assert.NotNull(h.View.CardOf(ViewHarness.C("B2")));
    });

    [Fact]
    public void ThePainterCopiesTheLook() => With(h =>
    {
        h.Fill("A1", [1, 2, 3]).Select("A1").Key(Key.B, ctrl: true);
        h.View.StartPainter();
        Assert.True(h.View.IsPainting);
        h.View.DragMouse(At(h, "B1"), At(h, "C1"));
        Assert.False(h.View.IsPainting);
        Assert.True(h.Sheet.Style(0, 2).Font.Bold);
        Assert.Equal("3", h.Text("C1"));
    });

    [Fact]
    public void TheWheelScrollsByRowsAndKeepsThemWhole() => With(h =>
    {
        var rows = h.View.Surface.Layout.MainRows;
        h.View.ScrollBy(rows, -120, sideways: false);
        var step = rows.FirstVisible;
        Assert.InRange(step, 1, 40);
        Assert.Equal(rows.Axis.Offset(step), rows.Scroll);
        h.View.ScrollBy(rows, -30, sideways: false); // a touchpad moves by pixels
        Assert.NotEqual(rows.Axis.Offset(rows.FirstVisible), rows.Scroll);
        h.View.ScrollBy(rows, 12000, sideways: false);
        Assert.Equal(0, rows.Scroll);
    });
}
