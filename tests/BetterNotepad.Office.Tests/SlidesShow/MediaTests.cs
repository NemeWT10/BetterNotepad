using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Writing;
using BetterNotepad.Slides.Wpf.Rendering;
using BetterNotepad.Slides.Wpf.Show;
using BetterNotepad.Slides.Wpf.Show.Media;
using BetterNotepad.Slides.Wpf.Typesetting;
using static BetterNotepad.Office.Tests.SlidesShow.EffectFiles;

namespace BetterNotepad.Office.Tests.SlidesShow;

/// <summary>Films and sounds: what is told before the show, what happens with those that do not play, files that are put away. Nothing is ever heard.</summary>
public sealed class MediaTests
{
    /// <summary>Half a second of silence.</summary>
    private static byte[] Wav()
    {
        const int rate = 8000, samples = rate / 2;
        using var ms = new MemoryStream();
        using var w = new BinaryWriter(ms);
        w.Write("RIFF"u8);
        w.Write(36 + samples * 2);
        w.Write("WAVEfmt "u8);
        w.Write(16);
        w.Write((short)1);
        w.Write((short)1);
        w.Write(rate);
        w.Write(rate * 2);
        w.Write((short)2);
        w.Write((short)16);
        w.Write("data"u8);
        w.Write(samples * 2);
        w.Write(new byte[samples * 2]);
        return ms.ToArray();
    }

    /// <summary>The beginning of an mp4 whose index names a compression.</summary>
    private static byte[] Mp4(string codec)
    {
        static byte[] Box(string name, params byte[][] inside)
        {
            var body = inside.SelectMany(static b => b).ToArray();
            var n = body.Length + 8;
            return [(byte)(n >> 24), (byte)(n >> 16), (byte)(n >> 8), (byte)n, .. System.Text.Encoding.ASCII.GetBytes(name), .. body];
        }
        return [.. Box("ftyp", "isom0000"u8.ToArray()), .. Box("mdat", new byte[5000]), .. Box("moov", Box("trak", Box("stsd", new byte[4], [0, 0, 0, 1], Box(codec, new byte[40]))))];
    }

    private static string Media(int id, string link, bool video = true) => Deck.Picture(id, 100, 100, 320, 180, "rIdPoster").Replace("<p:nvPr/>", $"<p:nvPr><a:{(video ? "video" : "audio")}File r:link=\"{link}\"/></p:nvPr>").Replace("name=\"Picture\"", $"name=\"Film {id}\"");

    private static (OfficePackage, Presentation) With(string shapes, string timing, params (string Rel, string Target, byte[]? Bytes)[] media)
    {
        var (package, _) = Deck.Make([shapes, Deck.Shape(2, 0, 0, 960, 540)]);
        package.SetPart("ppt/media/poster.png", RenderTests.Png(32, 18, Colors.Red), "image/png");
        package.AddRel("ppt/slides/slide1.xml", "image", "ppt/media/poster.png", false, "rIdPoster");
        foreach (var (rel, target, bytes) in media)
        {
            if (bytes is not null) package.SetPart(target, bytes, "video/mp4");
            package.AddRel("ppt/slides/slide1.xml", "video", target, !target.StartsWith("ppt/"), rel);
        }
        package.SetText("ppt/slides/slide1.xml", package.ReadText("ppt/slides/slide1.xml").Replace("</p:clrMapOvr></p:sld>", "</p:clrMapOvr>" + timing + "</p:sld>"));
        return (package, PresentationReader.Read(package));
    }

    private static string Folder() => FilmFolder.New("show-media");

    [Fact]
    public void Trouble_is_told_before_the_show()
    {
        var (package, p) = With(string.Concat(Enumerable.Range(3, 7).Select(static i => Media(i, "r" + i))), "", ("r3", "ppt/media/a.wav", Wav()), ("r4", "ppt/media/b.mp4", Mp4("hvc1")), ("r5", "ppt/media/c.mp4", Mp4("avc1")), ("r6", "ppt/media/d.mp4", "not a film at all"u8.ToArray()),
            ("r7", "ppt/media/gone.mp4", null), ("r8", "https://example.org/film.mp4", null), ("r9", @"\\server\share\film.mp4", null));
        using (package)
        {
            var found = MediaCheck.Look(p, package, null);
            Assert.Equal([(4, MediaTrouble.Codec), (6, MediaTrouble.Format), (7, MediaTrouble.Missing), (8, MediaTrouble.Missing), (9, MediaTrouble.Missing)], found.Select(static f => (f.Shape, f.Trouble)));
            Assert.Equal("hvc1", found[0].Detail);
            Assert.Equal(5, ShowChecks.Describe(found, ShowLabels.InPolish).Count(static s => s.StartsWith("Slajd 1: ")));
            Assert.Contains("“Film 6”", ShowChecks.Describe(found, new ShowLabels())[1]);
        }
    }

    [Fact]
    public void A_file_beside_the_presentation_is_only_linked()
    {
        var folder = Folder();
        Directory.CreateDirectory(folder);
        try
        {
            File.WriteAllBytes(Path.Combine(folder, "talk.wav"), Wav());
            var (package, p) = With(Media(3, "r3"), "", ("r3", "talk.wav", null));
            using (package)
            {
                Assert.Equal(MediaTrouble.Linked, Assert.Single(MediaCheck.Look(p, package, folder)).Trouble);
                Assert.Equal(MediaTrouble.Missing, Assert.Single(MediaCheck.Look(p, package, null)).Trouble);
            }
        }
        finally
        {
            FilmFolder.Remove(folder);
        }
    }

    [Theory, InlineData("missing"), InlineData("broken")]
    public void A_film_that_does_not_play_stops_nothing(string kind) => ShowHarness.Run(() =>
    {
        var folder = Folder();
        var (package, p) = With(Media(3, "r3"), TimingXml("", Effect(Command(3, "playFrom(0.0)"), kind: "mediacall")), ("r3", "ppt/media/a.mp4", kind == "missing" ? null : "not a film at all"u8.ToArray()));
        var host = new FakeShowHost();
        var show = new SlideShow(host, p, new SlideRenderer(package, new TextLayouter()), 0, new ShowOptions { Package = package, Silent = true, MediaFolder = folder });
        Assert.True(show.StartAsync().GetAwaiter().GetResult());
        var media = show.Session!.Media!;
        Assert.True(show.Press(Key.Right));
        // the speaker is told in a word, the picture stays where it was, and the talk goes on
        Assert.True(ShowHarness.Until(() => show.Audience!.Note.Text == "Cannot be played: Film 3"), "nothing was said: " + show.Audience!.Note.Text);
        Assert.Empty(media.All);
        Assert.Equal(Colors.Red, ShowHarness.Pixels(ShowHarness.Picture(show.Audience!))(0.25, 0.35));
        Assert.True(show.Press(Key.Right));
        Assert.Equal(1, show.Index);
        Assert.True(show.Press(Key.Escape));
        Assert.True(ShowHarness.Until(() => media.Gone.IsCompleted, 180000));
        FilmFolder.IsEmpty(folder);
        FilmFolder.Remove(folder);
        package.Dispose();
    });

    [Fact]
    public void A_film_plays_and_its_file_is_put_away()
    {
        if (SlideSamples.CorpusFiles().FirstOrDefault(static f => Path.GetFileName(f) == "16-sound-film.pptx") is not { } file) return;
        ShowHarness.Run(() =>
        {
            var folder = Folder();
            var (package, p) = SlideSamples.Open(file);
            var show = new SlideShow(new FakeShowHost(), p, new SlideRenderer(package, new TextLayouter()), 2, new ShowOptions { Package = package, Silent = true, MediaFolder = folder });
            Assert.True(show.StartAsync().GetAwaiter().GetResult());
            var media = show.Session!.Media!;
            Assert.True(show.Press(Key.Right));
            Assert.True(ShowHarness.Until(() => media.Films.Any(static f => f.Player.Position.TotalMilliseconds > 200)), "it did not begin to play");
            var film = media.Films.Single();
            Assert.Equal((640, 360, true), (film.Player.NaturalVideoWidth, film.Player.NaturalVideoHeight, film.Player.IsMuted));
            // the film paints itself: the show makes no pictures for it
            Assert.False(show.Session.IsLooping);
            // stands still with the show, goes on with it; should it have run out meanwhile, from the beginning
            if (!film.Runs) media.Toggle(film.Shape);
            Assert.True(show.Press(Key.S));
            Assert.False(film.Runs);
            Assert.True(show.Press(Key.S));
            Assert.True(film.Runs);
            Assert.True(ShowHarness.Until(() => !film.Runs), "it did not come to its end");
            Assert.True(show.Press(Key.Right));
            Assert.DoesNotContain(film, media.All);
            Assert.True(show.Press(Key.Escape));
            Assert.True(ShowHarness.Until(() => media.Gone.IsCompleted, 180000), "the file is still being held");
            FilmFolder.IsEmpty(folder);
            FilmFolder.Remove(folder);
            package.Dispose();
        });
    }

    /// <summary>A slide with a sound that was spoken for it and one that was not, both beginning with the slide, which goes on by itself after a second.</summary>
    [Theory, InlineData("showNarration=\"0\"", false), InlineData("", false), InlineData("showNarration=\"1\"", true)]
    public void The_file_says_whether_narration_is_heard(string setting, bool heard) => ShowHarness.Run(() =>
    {
        const string nodes = "<p:audio isNarration=\"1\"><p:cMediaNode vol=\"80000\" showWhenStopped=\"0\"><p:cTn id=\"30\" fill=\"hold\" display=\"0\"/><p:tgtEl><p:spTgt spid=\"3\"/></p:tgtEl></p:cMediaNode></p:audio>"
            + "<p:audio><p:cMediaNode vol=\"80000\"><p:cTn id=\"31\" fill=\"hold\" display=\"0\"/><p:tgtEl><p:spTgt spid=\"4\"/></p:tgtEl></p:cMediaNode></p:audio>";
        var folder = Folder();
        double now = 0;
        // the narration would last ten seconds
        var timing = "<p:transition advTm=\"1000\"/>" + TimingXml(nodes, Effect(Command(3, "playFrom(0.0)").Replace("dur=\"1\"", "dur=\"10000\""), "withEffect", "mediacall"), Effect(Command(4, "playFrom(0.0)"), "withEffect", "mediacall"));
        var (package, _) = With(Media(3, "r3", false) + Media(4, "r4", false).Replace("<a:off x=\"", "<a:off x=\"6"), timing, ("r3", "ppt/media/a.wav", Wav()), ("r4", "ppt/media/b.wav", Wav()));
        package.SetText("ppt/presProps.xml", $"<p:presentationPr xmlns:p=\"{Office.Xml.Namespaces.P}\"><p:showPr {setting}><p:present/></p:showPr></p:presentationPr>", "application/vnd.openxmlformats-officedocument.presentationml.presProps+xml");
        package.AddRel("ppt/presentation.xml", "presProps", "ppt/presProps.xml");
        var show = new SlideShow(new FakeShowHost(), PresentationReader.Read(package), new SlideRenderer(package, new TextLayouter()), 0, new ShowOptions { Package = package, Silent = true, MediaFolder = folder, Clock = () => now });
        Assert.True(show.StartAsync().GetAwaiter().GetResult());
        var media = show.Session!.Media!;
        Assert.Equal(heard ? [3, 4] : [4], media.All.Select(static p => p.Shape).Order());
        // its picture is only there while it speaks
        Assert.Equal(heard, show.Audience!.Board.Stage!.Actor(3)!.IsVisible);
        Assert.True(show.Audience.Board.Stage.Actor(4)!.IsVisible);
        if (!heard)
        {
            media.Toggle(3);
            Assert.DoesNotContain(media.All, static p => p.Shape == 3);
        }
        // and nobody waits for what is not heard
        now = 1500;
        show.Session.Refresh();
        Assert.Equal(heard ? 0 : 1, show.Index);
        show.End();
        Assert.True(ShowHarness.Until(() => media.Gone.IsCompleted, 180000));
        FilmFolder.Remove(folder);
        package.Dispose();
    });

    [Fact]
    public void A_file_that_is_held_is_deleted_as_soon_as_it_is_free()
    {
        var folder = Folder();
        var (package, _) = With("", "", ("r3", "ppt/media/a.wav", Wav()));
        using (package)
        {
            var files = new MediaFiles(package, folder);
            var path = files.Get(new MediaSource("ppt/media/a.wav", null)).GetAwaiter().GetResult()!;
            using (File.Open(path, FileMode.Open, FileAccess.Read, FileShare.None))
            {
                files.Dispose();
                Thread.Sleep(400);
                Assert.True(File.Exists(path) && !files.Gone.IsCompleted);
            }
            Assert.True(files.Gone.Wait(180000));
            Assert.False(File.Exists(path));
        }
        FilmFolder.Remove(folder);
    }

    [Fact]
    public void A_file_that_is_held_too_long_goes_with_the_next_film()
    {
        var folder = Folder();
        var (package, _) = With("", "", ("r3", "ppt/media/a.wav", Wav()));
        using (package)
        {
            var files = new MediaFiles(package, folder) { Patience = TimeSpan.Zero };
            var path = files.Get(new MediaSource("ppt/media/a.wav", null)).GetAwaiter().GetResult()!;
            using (File.Open(path, FileMode.Open, FileAccess.Read, FileShare.None))
            {
                files.Dispose();
                Assert.True(files.Gone.Wait(180000));
                Assert.True(File.Exists(path));
            }
            using var next = new MediaFiles(package, folder);
            Assert.True(SpinWait.SpinUntil(() => !File.Exists(path), 180000), "it was forgotten");
        }
        FilmFolder.Remove(folder);
    }

    [Fact]
    public void Half_a_film_is_not_left_behind()
    {
        var folder = Folder();
        // damaged in its middle (a sound is compressed, a film is not): reading breaks off when a part of it is written already
        var noise = new byte[900_000];
        new Random(5).NextBytes(noise);
        for (var i = 0; i < noise.Length; i++) noise[i] &= 15;
        var (package, p) = With(Media(3, "r3"), "", ("r3", "ppt/media/a.wav", noise));
        byte[] bytes;
        using (package) bytes = PresentationWriter.Save(p, package);
        var name = bytes.AsSpan().IndexOf("ppt/media/a.wav"u8);
        Assert.True(name > 0 && bytes.Length > 400_000, $"the film is not in the file: {name}, {bytes.Length}");
        bytes.AsSpan(name + 250_000, 60_000).Fill(0xFF);
        using var damaged = OfficePackage.Open(bytes);
        using var files = new MediaFiles(damaged, folder);
        Assert.Null(files.Get(new MediaSource("ppt/media/a.wav", null)).GetAwaiter().GetResult());
        FilmFolder.IsEmpty(folder);
        FilmFolder.Remove(folder);
    }

    [Fact]
    public void What_a_crash_has_left_is_swept_away()
    {
        var folder = Folder();
        Directory.CreateDirectory(folder);
        try
        {
            string old = Path.Combine(folder, "show-2147483000-abc-0.mp4"), own = Path.Combine(folder, $"show-{Environment.ProcessId}-abc-0.mp4"), other = Path.Combine(folder, "notes.txt");
            foreach (var f in new[] { old, own, other }) File.WriteAllText(f, "x");
            MediaFiles.Sweep(folder);
            Assert.Equal((false, true, true), (File.Exists(old), File.Exists(own), File.Exists(other)));
        }
        finally
        {
            FilmFolder.Remove(folder);
        }
    }

    [Fact]
    public void A_held_file_is_named_with_its_holder()
    {
        var folder = Folder();
        Directory.CreateDirectory(folder);
        var file = Path.Combine(folder, "a.mp4");
        using (File.Create(file)) Assert.Contains("a.mp4, 0 bytes, held by this process", Record.Exception(() => FilmFolder.IsEmpty(folder))!.Message);
        Assert.Contains("held by nobody", Record.Exception(() => FilmFolder.IsEmpty(folder))!.Message);
        FilmFolder.Remove(folder);
        FilmFolder.IsEmpty(folder);
        Assert.False(Directory.Exists(folder));
    }
}
