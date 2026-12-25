using System.Windows;
using System.Windows.Input;
using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View;

namespace BetterNotepad.Office.Tests.SlidesViews;

/// <summary>The rulers around the slide: measures, and indents and tab stops that are dragged.</summary>
public sealed class RulerTests
{
    private const double Cm = 72 / 2.54;

    private static readonly SlidesViewOptions On = new() { Ruler = true };

    private static readonly string One = Deck.Shape(2, 100, 100, 400, 120, text: "Pierwszy\nDrugi");

    private static void Drag(Ruler r, Point from, Point to)
    {
        r.Press(from, 1);
        for (var i = 1; i <= 5; i++) r.Pointer(from + (to - from) * i / 5, ModifierKeys.None);
        r.Release(true);
    }

    [Fact]
    public void They_measure_the_slide_from_its_middle_and_text_from_its_edge() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([One], options: On);
        var (across, down) = h.View.RulerStates;
        Assert.Equal((960, 480), (across!.PageLength, across.Zero));
        Assert.Equal((540, 270), (down!.PageLength, down.Zero));
        Assert.False(across.Editable);
        // it stands exactly over the slide
        Assert.Equal(h.View.Surface.Geometry.ToView(new Point(480, 0)).X, h.View.RulerAcross!.X(480), 1);

        h.View.WriteIn(2);
        h.Settle();
        (across, down) = h.View.RulerStates;
        // the usual room of 0.1 inch around the text
        Assert.Equal(107.2, across!.Start, 1);
        Assert.Equal(492.8, across.End, 1);
        Assert.Equal(107.2, across.Zero!.Value, 1);
        Assert.Equal(103.6, down!.Start, 1);
        Assert.True(across.Editable);
        h.Key(Key.Escape);
        h.Key(Key.Escape);
        h.Settle();
        Assert.False(h.View.RulerStates.Across!.Editable);

        // on and off by the command, which the app keeps
        SlidesViewOptions? kept = null;
        h.View.OptionsChanged += o => kept = o;
        h.View.RunCommand("slides.view.ruler", false);
        Assert.Null(h.View.RulerAcross);
        Assert.Equal(false, kept?.Ruler);
        h.Key(Key.F9, ModifierKeys.Alt | ModifierKeys.Shift);
        Assert.NotNull(h.View.RulerAcross);
        // the keys of the other marks: on, and off again
        foreach (var (mods, on) in new (ModifierKeys, Func<bool>)[] { (ModifierKeys.Shift, () => h.View.Options.Gridlines), (ModifierKeys.Alt, () => h.View.Options.Guides) })
            foreach (var expected in new[] { true, false })
            {
                h.Key(Key.F9, mods);
                Assert.Equal(expected, on());
            }
    });

    [Fact]
    public void Indents_and_tab_stops_are_dragged() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([One], options: On);
        h.View.WriteIn(2);
        h.Key(Key.Home, ModifierKeys.Control);
        h.Settle();
        var r = h.View.RulerAcross!;
        ParaProps P(int i) => ((AutoShape)h.Shape(2)).Text!.Paragraphs[i].Props;
        double At(double cm) => r.X(107.2 + cm * Cm);
        void Is(double left, double first)
        {
            h.Settle();
            Assert.Equal(left * Cm, P(0).Values.MarginLeft!.Value, 1);
            Assert.Equal(first * Cm, P(0).Values.Indent ?? 0, 1);
        }

        // the box below moves both, the lower triangle only the lines behind the first
        Drag(r, new Point(At(0), 22), new Point(At(2), 22));
        Is(2, 0);
        // only the paragraph with the caret
        Assert.Null(P(1).Values.MarginLeft);
        Drag(r, new Point(At(2), 13), new Point(At(3), 13));
        Is(3, -1);
        // the first line alone; it cannot leave the text
        Drag(r, new Point(At(2), 4), new Point(At(-4), 4));
        Is(3, -3);
        Assert.Null(P(0).Values.MarginRight);

        // a click makes a tab stop, dragging moves it, off the ruler it is gone
        Drag(r, new Point(At(6), 12), new Point(At(6), 12));
        h.Settle();
        Assert.Equal("left", Assert.Single(h.View.RulerStates.Across!.Tabs).Kind);
        Assert.Equal(6 * Cm, h.View.RulerStates.Across.Tabs[0].Position, 1);
        Drag(r, new Point(At(6), 12), new Point(At(8), 12));
        h.Settle();
        Assert.Equal(8 * Cm, Assert.Single(h.View.RulerStates.Across!.Tabs).Position, 1);
        h.Save("ruler-text");
        Drag(r, new Point(At(8), 12), new Point(At(8), 80));
        h.Settle();
        Assert.Empty(h.View.RulerStates.Across!.Tabs);
        // each drag is one step
        h.Editor.Undo();
        h.Settle();
        Assert.Single(h.View.RulerStates.Across!.Tabs);
        Assert.Empty(h.Notices);
    });

    [Fact]
    public void Turned_text_and_a_locked_deck_have_nothing_to_drag() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Deck.Shape(2, 100, 100, 400, 120, turn: "rot=\"1800000\"", text: "Skos")], options: On);
        h.View.WriteIn(2);
        h.Settle();
        Assert.Equal((480.0, false), (h.View.RulerStates.Across!.Zero!.Value, h.View.RulerStates.Across.Editable));
        using var locked = SlidesHarness.Of([One], options: On with { ReadOnly = true });
        locked.View.WriteIn(2);
        locked.Settle();
        Assert.False(locked.View.RulerStates.Across!.Editable);
    });

    [Theory, InlineData(false), InlineData(true)]
    public void Looks(bool dark) => SlidesHarness.Run(() =>
    {
        if (SlidesHarness.Corpus("01") is not { } file) return;
        using var h = SlidesHarness.Open(file, dark, options: On);
        h.View.GoToSlide(2);
        h.Settle();
        h.Save("ruler" + (dark ? "-dark" : ""));
        h.View.WriteIn(h.Editor.Page!.Shapes.OfType<AutoShape>().Where(static s => s.Text is { IsEmpty: false }).ElementAt(1).Id);
        h.Settle();
        h.Save("ruler-writing" + (dark ? "-dark" : ""));
    });

    /// <summary>With the app's own palettes, to look at.</summary>
    [Fact]
    public void Looks_in_every_theme() => SlidesHarness.Run(() =>
    {
        if (SlidesHarness.Corpus("01") is not { } file) return;
        using var h = SlidesHarness.Open(file, options: On, width: 1000, height: 640, dpi: 1);
        h.View.GoToSlide(2);
        h.View.WriteIn(h.Editor.Page!.Shapes.OfType<AutoShape>().Where(static s => s.Text is { IsEmpty: false }).ElementAt(1).Id);
        foreach (var theme in BetterNotepad.UI.Themes.Palettes.All)
        {
            h.Use(theme);
            h.Settle();
            h.Save("ruler-" + theme.Id.ToLowerInvariant());
        }
    });

    [Theory, InlineData(false), InlineData(true)]
    public void The_form_of_the_show(bool dark) => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([One, One]);
        h.View.RunCommand("slides.show.setup");
        var ground = new System.Windows.Controls.Border { Child = new BetterNotepad.Office.Wpf.Controls.FormPanel(h.View.LastForm!, h.View.Menu), Padding = new Thickness(16), Resources = dark ? BetterNotepad.Office.Tests.WordViews.TestTheme.Aurora() : BetterNotepad.Office.Tests.WordViews.TestTheme.Daylight() };
        ground.SetResourceReference(System.Windows.Controls.Border.BackgroundProperty, "Brush.Surface");
        ground.Measure(new Size(700, 700));
        ground.Arrange(new Rect(ground.DesiredSize));
        ground.UpdateLayout();
        SlidesHarness.SaveAs(ground, "form-show" + (dark ? "-dark" : ""));
    });

    /// <summary>Screens of 150 and 200 %: pictures to look at, and lines that lie on whole pixels there too.</summary>
    [Theory, InlineData(1.5, false), InlineData(2.0, false), InlineData(1.5, true), InlineData(2.0, true)]
    public void Looks_on_screens_of_a_high_scale(double dpi, bool dark) => SlidesHarness.Run(() =>
    {
        if (SlidesHarness.Corpus("02") is not { } file) return;
        using var h = SlidesHarness.Open(file, dark, 880, 580, On, dpi: dpi);
        var name = "scale-" + (int)(dpi * 100) + (dark ? "-dark-" : "-");
        h.View.GoToSlide(1);
        h.Settle();
        h.View.SelectShapes([.. h.Editor.Page!.Shapes.Where(static s => s.Placeholder is null).Take(2).Select(static s => s.Id)]);
        h.Save(name + "selected");
        h.View.WriteIn(h.Editor.Page!.Shapes.OfType<AutoShape>().First(static s => s.Text is { IsEmpty: false }).Id);
        h.Save(name + "writing");
        h.View.SelectShapes([]);
        h.View.RunCommand("slides.table.insert", new BetterNotepad.Office.Wpf.Ribbon.TableSize(3, 3));
        h.Save(name + "table");
        h.View.Mode = SlidesViewMode.Sorter;
        h.Save(name + "sorter");
        h.View.Mode = SlidesViewMode.Master;
        h.Save(name + "master");
        Assert.Null(h.Broken);
    });
}
