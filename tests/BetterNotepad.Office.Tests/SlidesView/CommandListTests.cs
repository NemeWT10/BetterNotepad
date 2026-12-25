using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Office.Wpf.Ribbon;

namespace BetterNotepad.Office.Tests.SlidesViews;

/// <summary>Which commands of the ribbon the view knows.</summary>
public sealed class CommandListTests
{
    /// <summary>Not done yet; the ribbon shows them grey. A command that gets connected has to leave this list.</summary>
    private static readonly string[] Open =
    [
        // printing and whole files are the app's
        "slides.print", "slides.export.pdf", "slides.export.png.all",
        "slides.show.check", "slides.show.screen", "slides.show.presenter",
    ];

    [Fact]
    public void Commands_of_the_ribbon() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([""]);
        Assert.Equal(Open.Order(), h.View.Connected.Missing(SlidesRibbon.Definition).Order());
    });

    [Fact]
    public void Entries_of_the_menus_do_something()
    {
        var dead = new SortedSet<string>();
        SlidesHarness.Run(() =>
        {
            using var h = SlidesHarness.Of([Deck.Shape(2, 100, 100, 200, 100, text: "Tekst")]);
            foreach (var id in TextTableTests.MenuEntries())
                if (!id.EndsWith(".menu", StringComparison.Ordinal) && !h.View.Connected.Has(id)) dead.Add(id);
        });
        Assert.Empty(dead);
    }
}
