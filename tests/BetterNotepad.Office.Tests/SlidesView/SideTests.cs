using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View;
using BetterNotepad.Slides.Wpf.View.Panels;

namespace BetterNotepad.Office.Tests.SlidesViews;

/// <summary>The panel at the right: format and selection.</summary>
public sealed class SideTests
{
    private const long Pt = 12700;

    private static readonly string Two = Deck.Shape(2, 100, 100, 200, 100, text: "Pierwszy") + Deck.Shape(3, 500, 250, 150, 120, text: "Drugi");

    private static IEnumerable<T> All<T>(DependencyObject root) where T : DependencyObject
    {
        for (var i = 0; i < VisualTreeHelper.GetChildrenCount(root); i++)
        {
            var c = VisualTreeHelper.GetChild(root, i);
            if (c is T t) yield return t;
            foreach (var x in All<T>(c)) yield return x;
        }
    }

    private static TextBox Field(SlidesHarness h, string label)
    {
        var name = h.View.Labels["pane." + label];
        return All<TextBox>(h.View.SideContent!).Last(t => System.Windows.Automation.AutomationProperties.GetName(t) == name && IsShown(t));
    }

    private static bool IsShown(FrameworkElement el)
    {
        for (DependencyObject? x = el; x is not null; x = VisualTreeHelper.GetParent(x))
            if (x is UIElement { Visibility: not Visibility.Visible }) return false;
        return true;
    }

    [Fact]
    public void The_format_panel_follows_the_selection() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        h.View.Side = SidePane.Format;
        h.Settle();
        Assert.Equal("Formatuj tło", h.View.SideContent!.Title);
        h.Click(280, 180);
        h.Settle();
        Assert.Equal("Formatuj kształt", h.View.SideContent.Title);
        Assert.Equal("7,06 cm", Field(h, "width.size").Text);
        Assert.Equal("3,53 cm", Field(h, "x").Text);
        h.Click(630, 350);
        h.Settle();
        Assert.Equal("17,64 cm", Field(h, "x").Text);
        // the canvas gave the room and has it back afterwards
        var narrow = h.View.Surface.ActualWidth;
        h.View.Side = SidePane.None;
        h.Settle();
        Assert.True(h.View.Surface.ActualWidth > narrow + 200);
        Assert.Null(h.View.SideContent);
    });

    [Fact]
    public void Fills_of_the_panel() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        h.Click(280, 180);
        var red = h.View.FirstLook!.Fill;
        Assert.IsType<SolidFill>(red);
        // every fill there is can be given on as it is
        foreach (var fill in new FillSpec[] { FillSpec.Of(new ObjectColor(null, "accent3"), 0.4), SlidesView.GradientOf("dark.right", new ObjectColor(null, "accent2")), new PatternFillSpec("pct25", new ObjectColor(null, "accent1"), new ObjectColor(null, "bg1")), FillSpec.None })
        {
            h.Editor.SetFill(fill);
            var first = h.View.FirstLook!.Fill;
            h.Editor.SetFill(h.View.SpecOf(first)!);
            Assert.Equal(System.Text.Json.JsonSerializer.Serialize<object>(Plain(first)), System.Text.Json.JsonSerializer.Serialize<object>(Plain(h.View.FirstLook!.Fill)));
        }

        static object Plain(Fill f) => f switch { SolidFill s => s.Color.Value, GradientFill g => new { Stops = g.Stops.Select(static x => new { x.Position, x.Color.Value }), g.Angle, g.Kind }, PatternFill p => new { p.Name, F = p.Foreground.Value, B = p.Background.Value }, _ => "none" };
    });

    [Fact]
    public void Objects_are_listed_from_front_to_back_and_change_places() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two + Deck.Shape(4, 10, 10, 50, 50)]);
        h.View.Side = SidePane.Selection;
        h.Settle();
        var pane = Assert.IsType<SelectionPane>(h.View.SideContent);
        int[] Order() => [.. pane.Items.Select(static i => i.Shape.Id)];
        Assert.Equal([4, 3, 2], Order());
        // the front one to the very back
        pane.MarkTarget(4, 95);
        pane.Drop(4);
        h.Settle();
        Assert.Equal([3, 2, 4], Order());
        Assert.Equal([4, 2, 3], h.Editor.Page!.Shapes.Select(static s => s.Id));
        // and back up to the middle
        pane.MarkTarget(4, 40);
        pane.Drop(4);
        h.Settle();
        Assert.Equal([3, 4, 2], Order());

        h.Editor.SetHidden(3, true);
        h.Settle();
        Assert.True(h.Shape(3).Hidden);
        // a hidden one can still be chosen here
        h.View.Choose(3, false);
        Assert.Equal([3], h.Selected);
    });

    [Theory, InlineData("format", false), InlineData("format", true), InlineData("selection", false), InlineData("selection", true)]
    public void Looks(string pane, bool dark) => SlidesHarness.Run(() =>
    {
        if (SlidesHarness.Corpus("02") is not { } file) return;
        using var h = SlidesHarness.Open(file, dark, 1360, 860);
        h.View.GoToSlide(1);
        h.Settle();
        h.View.Choose(h.View.Scene!.Shapes[1].Shape.Id, false);
        h.View.Side = pane == "format" ? SidePane.Format : SidePane.Selection;
        h.Settle();
        h.Save($"side-{pane}{(dark ? "-dark" : "")}");
        Assert.NotNull(h.View.SideContent);
    });

    [Fact]
    public void Guides_are_put_dragged_copied_and_thrown_away() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Two]);
        h.View.RunCommand("slides.guide.vertical");
        Assert.Equal([(true, 480.0)], h.View.GuideLines);
        h.DragMouse(new Point(480, 30), new Point(300, 30));
        Assert.InRange(Assert.Single(h.View.GuideLines).At, 299, 301);
        h.DragMouse(new Point(300, 30), new Point(700, 30), ModifierKeys.Control);
        Assert.Equal(2, h.View.GuideLines.Count);
        // near the middle it sticks; the tab keeps them
        h.DragMouse(new Point(700, 30), new Point(482, 30));
        Assert.Contains((true, 480.0), h.View.GuideLines);
        var state = h.View.CaptureState();
        h.View.RunCommand("slides.guide.clear");
        Assert.Empty(h.View.GuideLines);
        h.View.RestoreState(state);
        Assert.Equal(2, h.View.GuideLines.Count);
        // off the slide: gone
        h.DragMouse(new Point(480, 30), new Point(-20, 30));
        Assert.Single(h.View.GuideLines);
        // nothing of this is an edit
        Assert.False(h.Editor.CanUndo);
    });

    [Fact]
    public void Fonts_of_the_deck_are_listed_and_replaced() => SlidesHarness.Run(() =>
    {
        if (SlidesHarness.Corpus("08") is not { } file) return;
        using var h = SlidesHarness.Open(file);
        Assert.True(FontsPane.Has("Arial") && FontsPane.Has("Segoe UI Semibold"));
        Assert.False(FontsPane.Has("No Such Font 77"));
        h.View.RunCommand("slides.fonts");
        h.Settle();
        var pane = Assert.IsType<FontsPane>(h.View.SideContent);
        Assert.NotEmpty(pane.Shown);
        h.Save("side-fonts");
        var old = pane.Shown[0].Name;
        h.View.PickFont(h.View.Surface, old);
        h.View.RunCommand("slides.fonts.with", "Georgia");
        h.Settle();
        Assert.DoesNotContain(pane.Shown, f => f.Name == old);
        Assert.Contains(pane.Shown, static f => f.Name == "Georgia");
    });

    [Fact]
    public void The_largest_pictures_are_named_and_ready_backgrounds_put_on() => SlidesHarness.Run(() =>
    {
        if (SlidesHarness.Corpus("18") is not { } file) return;
        using var h = SlidesHarness.Open(file);
        h.View.RunCommand("slides.filesize");
        h.Settle();
        Assert.True(Assert.IsType<SizePane>(h.View.SideContent).Shown > 0);
        h.Save("side-filesize");
        foreach (var c in h.View.Commands.Choices("slides.background.set")) h.View.RunCommand("slides.background.set", c.Value);
        Assert.NotNull(h.View.Front!.Background);
        Assert.Empty(h.Notices);
    });

    [Fact]
    public void Small_texts_are_marked_where_one_sees_them() => SlidesHarness.Run(() =>
    {
        const string red = "<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>";
        string Small(int id, double x) => Deck.Shape(id, x, 100, 200, 100, red, text: "Mały tekst").Replace("<a:r>", "<a:r><a:rPr sz=\"800\"/>", StringComparison.Ordinal);
        // free, under a box one sees through, under a filled one
        using var h = SlidesHarness.Of([Small(2, 50) + Small(3, 300) + Small(4, 550) + Deck.Shape(5, 440, 90, 80, 60, "<a:noFill/>") + Deck.Shape(6, 690, 90, 80, 60, red)]);
        h.View.Options = h.View.Options with { SmallTextMark = true };
        h.Settle();
        Assert.Equal([2, 3, 4], h.View.SmallTexts(h.View.Scene!).Select(static t => t.Shape));
        Assert.Equal([2, 3], h.View.SmallMarks);
        // that one goes to the back: the mark is there again
        h.View.SelectShapes([6]);
        h.View.RunCommand("slides.object.back.all");
        h.Settle();
        Assert.Equal([2, 3, 4], h.View.SmallMarks);
    });
}
