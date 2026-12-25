using System.Windows;
using System.Windows.Input;
using BetterNotepad.Slides.Wpf.View;

namespace BetterNotepad.Office.Tests.SlidesViews;

/// <summary>Pictures of the view to look at (BN_SLIDES_PICTURES = the folder); they also show that nothing breaks on real decks.</summary>
public sealed class PictureTests
{
    [Theory, InlineData("01", false), InlineData("02", false), InlineData("02", true), InlineData("04", false), InlineData("13", true), InlineData("20", false)]
    public void Decks(string deck, bool dark) => SlidesHarness.Run(() =>
    {
        if (SlidesHarness.Corpus(deck) is not { } file) return;
        using var h = SlidesHarness.Open(file, dark);
        h.View.GoToSlide(Math.Min(1, h.Document.Slides.Length - 1));
        h.Settle();
        if (h.View.Scene is { Shapes.Count: > 0 } s) h.View.Choose(s.Shapes[^1].Shape.Id, false);
        h.Save($"{Path.GetFileNameWithoutExtension(file)}{(dark ? "-dark" : "")}");
    });

    [Fact]
    public void Sorter_masters_and_writing() => SlidesHarness.Run(() =>
    {
        if (SlidesHarness.Corpus("01") is not { } file) return;
        using var h = SlidesHarness.Open(file);
        h.View.Mode = SlidesViewMode.Sorter;
        h.Save("sorter");
        h.View.Mode = SlidesViewMode.Master;
        h.Save("master");
        h.View.Mode = SlidesViewMode.Normal;
        h.View.GoToSlide(1);
        h.Settle();
        var text = h.Editor.Page!.Shapes.OfType<BetterNotepad.Slides.Model.AutoShape>().Last(static x => x.Text is { IsEmpty: false });
        h.View.WriteIn(text.Id);
        for (var i = 0; i < 12; i++) h.Key(Key.Left, ModifierKeys.Shift);
        h.Save("writing");
    });
}
