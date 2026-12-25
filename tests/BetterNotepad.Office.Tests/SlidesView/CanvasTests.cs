using System.Windows;
using System.Windows.Input;
using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View;

namespace BetterNotepad.Office.Tests.SlidesViews;

/// <summary>Selecting, moving, sizing and writing on the slide, driven as with mouse and keyboard.</summary>
public sealed class CanvasTests
{
    private const long Pt = 12700;

    private static readonly string Two = Deck.Shape(2, 100, 100, 200, 100, text: "Pierwszy") + Deck.Shape(3, 500, 250, 150, 120, text: "Drugi");

    [Fact]
    public void Click_selects_and_drag_moves() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        h.Click(280, 180);
        Assert.Equal([2], h.Selected);
        Assert.Null(h.Editor.Selection.Text);
        h.DragMouse(new Point(280, 180), new Point(330, 207), ModifierKeys.Alt);
        var box = h.Shape(2).OwnBox!.Value;
        Assert.InRange(box.X, 149 * Pt, 151 * Pt);
        Assert.InRange(box.Y, 126 * Pt, 128 * Pt);
        Assert.True(h.Editor.Undo());
        Assert.Equal(100 * Pt, h.Shape(2).OwnBox!.Value.X);
        // Shift keeps one direction, Shift + click adds
        h.DragMouse(new Point(280, 180), new Point(380, 187), ModifierKeys.None, release: false);
        h.View.Pointer(h.At(380, 187), ModifierKeys.Shift);
        h.View.Release(h.At(380, 187), ModifierKeys.Shift);
        Assert.Equal(100 * Pt, h.Shape(2).OwnBox!.Value.Y);
        h.Click(630, 350, mods: ModifierKeys.Shift);
        Assert.Equal([2, 3], h.Selected);
        h.Click(800, 500);
        Assert.Empty(h.Selected);
    });

    [Fact]
    public void Click_on_letters_writes_and_Esc_goes_back() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        h.Click(118, 113);
        Assert.NotNull(h.Editor.Selection.Text);
        Assert.True(h.Key(Key.End));
        h.Type(" tekst");
        Assert.Equal("Pierwszy tekst", h.TextOf(2));
        Assert.True(h.Key(Key.Escape));
        Assert.Null(h.Editor.Selection.Text);
        Assert.Equal([2], h.Selected);
        Assert.True(h.Key(Key.Escape));
        Assert.Empty(h.Selected);
        // typing on a selected shape goes into it
        h.Click(630, 350);
        h.Type("!");
        Assert.Equal("Drugi!", h.TextOf(3));
        // Tab goes from shape to shape, F2 into the text
        h.Key(Key.Escape);
        h.Key(Key.Tab);
        Assert.Equal([2], h.Selected);
        h.Key(Key.F2);
        Assert.NotNull(h.Editor.Selection.Text);
        // Enter on a shape selects its whole text
        h.Key(Key.F2);
        h.Key(Key.Enter);
        h.Type("Nowy");
        Assert.Equal("Nowy", h.TextOf(2));
    });

    [Fact]
    public void Handles_size_and_turn() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        h.Click(280, 180);
        h.DragMouse(new Point(300, 200), new Point(340, 220), ModifierKeys.Alt);
        var box = h.Shape(2).OwnBox!.Value;
        Assert.InRange(box.Width, 239 * Pt, 241 * Pt);
        Assert.InRange(box.Height, 119 * Pt, 121 * Pt);
        Assert.Equal((100 * Pt, 100 * Pt), (box.X, box.Y));
        // the round handle stands above the upper side
        var stalk = 24 / h.View.Surface.Geometry.Scale;
        h.DragMouse(new Point(220, 100 - stalk), new Point(500, 160), steps: 12);
        Assert.Equal(90, h.Shape(2).OwnBox!.Value.Rotation);
    });

    [Fact]
    public void Marquee_takes_what_lies_inside() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        h.DragMouse(new Point(50, 50), new Point(400, 300));
        Assert.Equal([2], h.Selected);
        h.DragMouse(new Point(50, 50), new Point(700, 400));
        Assert.Equal([2, 3], h.Selected);
        // one that is only touched is left out
        h.DragMouse(new Point(50, 50), new Point(550, 300));
        Assert.Equal([2], h.Selected);
    });

    [Fact]
    public void Arrows_go_in_small_steps_that_are_one_undo() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        h.Click(280, 180);
        for (var i = 0; i < 5; i++) h.Key(Key.Right);
        Assert.Equal(105 * Pt, h.Shape(2).OwnBox!.Value.X);
        h.Editor.Undo();
        Assert.Equal(100 * Pt, h.Shape(2).OwnBox!.Value.X);
        h.Key(Key.Down, ModifierKeys.Control);
        Assert.Equal((long)(100.2 * Pt), h.Shape(2).OwnBox!.Value.Y);
    });

    [Fact]
    public void Alt_click_reaches_what_lies_below() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Deck.Shape(2, 100, 100, 300, 200) + Deck.Shape(3, 120, 120, 200, 100) + Deck.Shape(4, 140, 140, 100, 60)]);
        h.Click(150, 150);
        Assert.Equal([4], h.Selected);
        h.Click(150, 150, mods: ModifierKeys.Alt);
        Assert.Equal([3], h.Selected);
        h.Click(150, 150, mods: ModifierKeys.Alt);
        Assert.Equal([2], h.Selected);
        h.Click(150, 150, mods: ModifierKeys.Alt);
        Assert.Equal([4], h.Selected);
    });

    [Fact]
    public void Dragging_sticks_to_neighbors_and_Alt_frees() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        h.Click(630, 350);
        // its left edge comes close to that of the first
        h.DragMouse(new Point(630, 350), new Point(232, 450), release: false);
        Assert.NotEmpty(h.View.Snapped.Lines);
        h.View.Release(h.At(232, 450), ModifierKeys.None);
        Assert.Equal(100 * Pt, h.Shape(3).OwnBox!.Value.X);
        h.Editor.Undo();
        h.DragMouse(new Point(630, 350), new Point(232, 450), ModifierKeys.None, release: false);
        h.View.Pointer(h.At(232, 450), ModifierKeys.Alt);
        h.View.Release(h.At(232, 450), ModifierKeys.Alt);
        Assert.InRange(h.Shape(3).OwnBox!.Value.X, 101 * Pt, 103 * Pt);
    });

    [Fact]
    public void Group_first_then_its_member() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        h.View.RunCommand("slides.select.all");
        h.View.RunCommand("slides.object.group.make");
        var group = Assert.Single(h.Selected);
        h.Click(800, 500);
        h.Click(280, 180);
        Assert.Equal([group], h.Selected);
        h.Click(280, 180);
        Assert.Equal([2], h.Selected);
        h.Key(Key.Escape);
        Assert.Equal([group], h.Selected);
        h.View.RunCommand("slides.object.group.split");
        Assert.Equal([2, 3], h.Selected.Order());
    });

    [Fact]
    public void Wheel_scrolls_then_turns_the_slide() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two, Two, Two]);
        h.View.Wheel(-120, ModifierKeys.None, new Point(300, 300));
        Assert.Equal(2, h.View.Status.Slide);
        h.View.Zoom = 3;
        h.View.Wheel(-120, ModifierKeys.None, new Point(300, 300));
        Assert.Equal(2, h.View.Status.Slide);
        for (var i = 0; i < 40 && h.View.Status.Slide == 2; i++) h.View.Wheel(-120, ModifierKeys.None, new Point(300, 300));
        Assert.Equal(3, h.View.Status.Slide);
        // back up: the slide before is entered from its lower end
        for (var i = 0; i < 40 && h.View.Status.Slide == 3; i++) h.View.Wheel(120, ModifierKeys.None, new Point(300, 300));
        Assert.Equal(h.View.Surface.Geometry.MaxY, h.View.Surface.Geometry.Y, 1);
        h.View.Wheel(120, ModifierKeys.Control, new Point(300, 300));
        Assert.Equal(3.3, h.View.Zoom, 2);
    });

    [Fact]
    public void New_shapes_are_drawn_with_the_pointer() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        h.View.RunCommand("slides.shape.insert", "ellipse");
        h.DragMouse(new Point(400, 400), new Point(520, 480), ModifierKeys.Alt);
        var made = (AutoShape)h.Shape(Assert.Single(h.Selected));
        Assert.Equal("ellipse", made.Preset);
        Assert.InRange(made.OwnBox!.Value.Width, 119 * Pt, 121 * Pt);
        Assert.Null(h.View.Tool);
        // a click: the usual size
        h.View.RunCommand("slides.shape.insert", "rect");
        h.Click(700, 100);
        Assert.Equal(72 * Pt, h.Shape(Assert.Single(h.Selected)).OwnBox!.Value.Width);
        // a connector from shape to shape sticks to their points
        h.View.RunCommand("slides.shape.insert", "elbowArrow");
        h.DragMouse(new Point(301, 151), new Point(499, 309));
        var line = Assert.IsType<ConnectorShape>(h.Shape(Assert.Single(h.Selected)));
        Assert.Equal((new Glue(2, 3), new Glue(3, 1)), (line.Start, line.End));
        // a text box is written at once
        h.View.RunCommand("slides.textbox");
        h.Click(600, 450);
        h.Type("Pole");
        Assert.Equal("Pole", h.TextOf(Assert.Single(h.Selected)));
    });

    [Fact]
    public void A_locked_presentation_changes_nothing() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two], options: new SlidesViewOptions { ReadOnly = true });
        var before = h.Document;
        h.Click(118, 113);
        h.Type("x");
        h.Key(Key.Escape);
        h.Key(Key.Delete);
        h.DragMouse(new Point(280, 180), new Point(380, 280));
        h.View.RunCommand("slides.new");
        Assert.Same(before, h.Document);
        Assert.NotEmpty(h.Notices);
    });
}
