using System.Text;
using System.Windows;
using System.Windows.Input;
using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf;
using BetterNotepad.Slides.Wpf.View;
using BetterNotepad.Slides.Wpf.View.Objects;

namespace BetterNotepad.Office.Tests.SlidesViews;

/// <summary>Equations, films and sounds, and the small bar over selected text.</summary>
public sealed class ObjectTests
{
    private static readonly string One = Deck.Shape(2, 100, 100, 400, 100, text: "Wzór: ");

    private static EquationObject? Equation(SlidesHarness h, int shape) => ((AutoShape)h.Shape(shape)).Text!.Paragraphs.SelectMany(static p => Enumerable.Range(0, p.Length).Select(p.ObjectAt)).OfType<EquationObject>().SingleOrDefault();

    [Fact]
    public void A_selected_box_with_nothing_but_an_equation_has_both_tabs() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([One]);
        h.View.Choose(2, false);
        Assert.Equal(["shape"], h.View.ContextNames);
        h.View.SelectShapes([]);
        h.View.RunCommand("slides.equation.insert", MathGallery.Equations.First());
        var box = h.Editor.Page!.Shapes[^1].Id;
        Assert.NotNull(Equation(h, box));
        h.View.SelectShapes([box]);
        Assert.Null(h.Editor.Selection.Text);
        Assert.Equal(["equation", "shape"], h.View.ContextNames.Order());
        // the tab works on it: a piece goes into this equation, not into a new box
        var count = h.Editor.Page!.Shapes.Length;
        h.View.RunCommand("slides.equation.symbol", "+");
        Assert.NotNull(h.View.MathBox);
        Assert.Equal(["equation", "shape"], h.View.ContextNames.Order());
        h.View.RunCommand("slides.equation.done");
        Assert.Equal(count, h.Editor.Page!.Shapes.Length);
        // with words beside it, it is a box of text
        h.Type(" tekst");
        h.View.SelectShapes([box]);
        Assert.Equal(["shape"], h.View.ContextNames);
    });

    [Fact]
    public void An_equation_is_written_in_the_text() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([One]);
        h.View.WriteIn(2);
        h.Key(Key.End);
        h.View.RunCommand("slides.equation");
        Assert.NotNull(h.View.MathBox);
        Assert.True(h.View.Contexts.HasFlag(SlidesContexts.Equation));
        h.View.MathBox!.Editor.Type("x");
        h.View.RunCommand("slides.equation.symbol", "+");
        h.View.MathBox!.Editor.Type("1");
        h.Settle();
        h.Save("equation");
        h.View.RunCommand("slides.equation.done");
        Assert.Null(h.View.MathBox);
        var made = Equation(h, 2);
        Assert.NotNull(made);
        Assert.Equal("x+1", string.Concat(made.Math!.Descendants().Where(static e => e.Name == "m:t").Select(static e => e.Text)));
        // in the line of its text
        Assert.False(made.Display);
        // the caret goes on behind it, and it is one step
        h.Type(" dalej");
        Assert.EndsWith(" dalej", h.TextOf(2), StringComparison.Ordinal);
        while (Equation(h, 2) is not null) Assert.True(h.Editor.Undo());
        Assert.Equal("Wzór: ", h.TextOf(2));

        // begun and left empty: nothing stays
        var before = h.TextOf(2);
        h.View.RunCommand("slides.equation");
        h.Key(Key.Escape);
        Assert.Null(h.View.MathBox);
        Assert.Equal(before, h.TextOf(2));
        Assert.Null(Equation(h, 2));
    });

    [Fact]
    public void Ready_equations_and_a_click_into_one() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([""]);
        var ready = MathGallery.Equations[0];
        h.View.RunCommand("slides.equation.insert", ready);
        var box = Assert.IsType<AutoShape>(h.Shape(Assert.Single(h.Selected)));
        Assert.True(Equation(h, box.Id)!.Display);
        h.View.RunCommand("slides.equation.inline");
        Assert.False(Equation(h, box.Id)!.Display);
        h.View.RunCommand("slides.equation.display");
        Assert.True(Equation(h, box.Id)!.Display);
        h.Key(Key.Escape);
        h.Key(Key.Escape);
        h.Settle();
        // a click opens it in place
        var piece = h.View.Scene!.Find(box.Id)!;
        var flow = piece.Text!.BoxesOf(new TextPoint(0, 0), new TextPoint(0, 1))[0];
        var at = Rect.Transform(flow, piece.TextToShape * piece.ToPage);
        h.Click(at.X + at.Width / 2, at.Y + at.Height / 2);
        SlidesHarness.Pump();
        Assert.NotNull(h.View.MathBox);
        // a click elsewhere takes it over; nothing was changed
        var before = h.Document;
        h.Click(900, 500);
        Assert.Null(h.View.MathBox);
        Assert.Same(before, h.Document);
    });

    [Fact]
    public void A_small_bar_stands_over_text_selected_with_the_mouse() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([Deck.Shape(2, 100, 100, 400, 100, text: "Zaznaczony tekst")]);
        h.DragMouse(new Point(110, 113), new Point(190, 113));
        Assert.False(h.Editor.Selection.Text!.Value.IsEmpty);
        Assert.True(h.View.HasMiniBar);
        h.Save("minibar");
        // its buttons keep it open
        h.View.RunCommand("slides.bold");
        SlidesHarness.Pump();
        Assert.True(h.View.HasMiniBar);
        h.Type("x");
        SlidesHarness.Pump();
        Assert.False(h.View.HasMiniBar);
        // with the keyboard there is none
        h.Key(Key.Left, ModifierKeys.Shift);
        SlidesHarness.Pump();
        Assert.False(h.View.HasMiniBar);
    });

    internal static byte[] Wave(int seconds)
    {
        const int rate = 8000;
        using var m = new MemoryStream();
        using var w = new BinaryWriter(m);
        w.Write(Encoding.ASCII.GetBytes("RIFF"));
        w.Write(36 + rate * seconds);
        w.Write(Encoding.ASCII.GetBytes("WAVEfmt "));
        w.Write(16);
        w.Write((short)1);
        w.Write((short)1);
        w.Write(rate);
        w.Write(rate);
        w.Write((short)1);
        w.Write((short)8);
        w.Write(Encoding.ASCII.GetBytes("data"));
        w.Write(rate * seconds);
        w.Write(new byte[rate * seconds]);
        return m.ToArray();
    }

    /// <summary>ftyp, moov with an mvhd: 1000 units a second, so many of them.</summary>
    private static byte[] Movie(uint length)
    {
        static byte[] Big(uint v) => [(byte)(v >> 24), (byte)(v >> 16), (byte)(v >> 8), (byte)v];
        static byte[] Box(string name, params byte[][] parts) => [.. Big((uint)(8 + parts.Sum(static p => p.Length))), .. Encoding.ASCII.GetBytes(name), .. parts.SelectMany(static p => p)];
        return [.. Box("ftyp", Encoding.ASCII.GetBytes("isom")), .. Box("mdat", new byte[100]), .. Box("moov", Box("mvhd", new byte[12], Big(1000), Big(length), new byte[80]))];
    }

    [Fact]
    public void The_length_is_read_from_the_file()
    {
        Assert.Equal(3000, MediaLength.Of(Wave(3), ".wav"));
        Assert.Equal(12345, MediaLength.Of(Movie(12345), ".mp4"));
        // MPEG 1 layer III, 128 kbit/s, 44.1 kHz: 16000 bytes are one second
        var mp3 = new byte[32000];
        (mp3[0], mp3[1], mp3[2]) = (0xFF, 0xFB, 0x90);
        Assert.Equal(2000, MediaLength.Of(mp3, ".MP3"));
        // broken, cut off, unknown
        Assert.Equal(0, MediaLength.Of([1, 2, 3], ".mp4"));
        Assert.Equal(0, MediaLength.Of(Movie(5)[..130], ".mp4"));
        Assert.Equal(0, MediaLength.Of(new byte[100], ".mp3"));
        Assert.Equal(0, MediaLength.Of(Wave(1), ".wmv"));
    }

    [Fact]
    public void A_sound_is_put_in_and_set() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([""]);
        h.Media = new PickedFile("Dźwięk.wav", Wave(2));
        h.View.RunCommand("slides.audio");
        var id = Assert.Single(h.Selected);
        Assert.False(Assert.IsType<PictureShape>(h.Shape(id)).Media!.IsVideo);
        Assert.True(h.View.Contexts.HasFlag(SlidesContexts.Media));
        foreach (var (command, values) in new[] { ("slides.media.volume.set", new[] { "low", "mute", "medium", "high" }), ("slides.media.start", new[] { "auto", "click", "sequence" }) })
            foreach (var v in values)
            {
                h.View.RunCommand(command, v);
                Assert.Equal(v, h.View.Commands.State(command).Value);
            }
        foreach (var command in new[] { "slides.media.loop", "slides.media.across", "slides.media.hide" })
        {
            Assert.Equal(false, h.View.Commands.State(command).Checked);
            h.View.RunCommand(command, true);
            Assert.Equal(true, h.View.Commands.State(command).Checked);
            h.Editor.Undo();
            Assert.Equal(false, h.View.Commands.State(command).Checked);
        }
        // a sound has no picture to fill the screen
        Assert.False(h.View.Commands.State("slides.media.fullscreen").Enabled);
        Assert.Empty(h.Notices);
    });

    /// <summary>The program is done with the films it wrote, and nothing of them is left on the disk.</summary>
    /// <param name="media">What played, taken while it did: right after its end there may be no file yet, for it is still being written.</param>
    private static void IsPutAway(SlidesHarness h, BetterNotepad.Slides.Wpf.Show.Media.ShowMedia media)
    {
        Assert.NotSame(media, h.View.Media);
        SlidesHarness.WaitFor(() => media.Gone.IsCompleted, "the program is done with the film", 180);
        SlidesShow.FilmFolder.IsEmpty(h.Films);
        SlidesShow.FilmFolder.Remove(h.Films);
    }

    [Fact]
    public void A_film_plays_on_the_slide_until_something_else_is_done() => SlidesHarness.Run(() =>
    {
        if (SlidesHarness.Corpus("16") is not { } file) return;
        using var h = SlidesHarness.Open(file);
        var i = h.Document.Slides.ToList().FindIndex(static s => s.AllShapes().Any(static x => x is PictureShape { Media.IsVideo: true }));
        h.View.GoToSlide(i);
        h.Settle();
        Assert.False(h.View.Commands.State("slides.media.play").Enabled);
        var film = h.View.FrontSlide!.AllShapes().First(static x => x is PictureShape { Media.IsVideo: true });
        h.View.Choose(film.Id, false);
        h.Settle();
        Assert.True(h.View.HasMediaBar);
        Assert.False(Directory.Exists(h.Films));
        var before = h.Document;

        h.View.RunCommand("slides.media.play");
        SlidesHarness.WaitFor(() => h.View.Media!.Films.Any(static f => f.Player.Position.TotalMilliseconds > 150), "it begins to play");
        Assert.Equal(true, h.View.Commands.State("slides.media.play").Checked);
        // only this one was written
        Assert.Single(Directory.GetFiles(h.Films));
        h.Save("film");
        h.Key(Key.P, ModifierKeys.Alt);
        Assert.Equal(false, h.View.Commands.State("slides.media.play").Checked);
        Assert.NotNull(h.View.Media);
        // the same is still selected; nothing selected: over
        var media = h.View.Media!;
        h.View.SelectShapes([]);
        Assert.Null(h.View.Media);
        Assert.False(h.View.HasMediaBar);
        IsPutAway(h, media);

        // another slide, and an edit
        foreach (var end in new Action[] { () => h.View.GoToSlide(i == 0 ? 1 : 0), () => h.Editor.SetName(film.Id, "Inaczej") })
        {
            h.View.GoToSlide(i);
            h.View.Choose(film.Id, false);
            h.View.RunCommand("slides.media.play");
            SlidesHarness.WaitFor(() => h.View.Media?.Films.Any() == true, "it opens");
            Assert.Same(before, h.Document);
            media = h.View.Media!;
            end();
            Assert.Null(h.View.Media);
            IsPutAway(h, media);
        }
    });

    [Fact]
    public void A_film_that_is_none_says_so_and_leaves_nothing() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([""]);
        h.Media = new PickedFile("Film.mp4", Encoding.ASCII.GetBytes("not a film at all"));
        h.View.RunCommand("slides.video");
        h.View.RunCommand("slides.media.play");
        var media = h.View.Media!;
        SlidesHarness.WaitFor(() => h.Notices.Count > 0, "something is said");
        Assert.StartsWith("Nie da się odtworzyć: ", Assert.Single(h.Notices), StringComparison.Ordinal);
        Assert.Null(h.View.Media);
        IsPutAway(h, media);
        // closed while it is still being written
        h.View.RunCommand("slides.media.play");
        media = h.View.Media!;
        h.View.Dispose();
        IsPutAway(h, media);
    });
}
