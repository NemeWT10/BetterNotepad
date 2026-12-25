using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Wpf;
using BetterNotepad.Slides.Wpf.Rendering;
using BetterNotepad.Slides.Wpf.Show;
using BetterNotepad.Slides.Wpf.Show.Engine;
using BetterNotepad.Slides.Wpf.Show.Windows;
using BetterNotepad.Slides.Wpf.Typesetting;
using BetterNotepad.Slides.Wpf.View;
using static BetterNotepad.Office.Tests.SlidesShow.EffectFiles;

namespace BetterNotepad.Office.Tests.SlidesShow;

/// <summary>A whole show with invented screens: the way through the slides, keys, both windows, screens that come and go, and that nothing is left of it.</summary>
public sealed class ShowTests
{
    /// <summary>Slides that are one color each, with what stands behind their shapes and before their timing.</summary>
    internal static (OfficePackage Package, Presentation Presentation) Slides(params (string Color, string After, string Attributes)[] slides)
    {
        var (package, _) = Deck.Make([.. slides.Select(static (s, i) => Deck.Shape(2, 0, 0, 960, 540, $"<a:solidFill><a:srgbClr val=\"{s.Color}\"/></a:solidFill>", text: "Slide " + (i + 1)))]);
        for (var i = 0; i < slides.Length; i++)
        {
            var part = $"ppt/slides/slide{i + 1}.xml";
            package.SetText(part, package.ReadText(part).Replace("</p:clrMapOvr></p:sld>", "</p:clrMapOvr>" + slides[i].After + "</p:sld>").Replace("<p:cSld>", "<p:cSld>").Replace(" ><p:cSld>", $" {slides[i].Attributes}><p:cSld>"));
        }
        return (package, PresentationReader.Read(package));
    }

    private static (string, string, string) Plain(string color, string after = "", string attributes = "") => (color, after, attributes);

    private static readonly (string, string, string)[] Four = [Plain("FF0000"), Plain("00FF00"), Plain("0000FF"), Plain("FFFF00")];

    private sealed class Talk : IDisposable
    {
        public Talk((OfficePackage Package, Presentation Presentation) deck, FakeShowHost? host = null, bool? presenter = null, int from = 0, Func<ShowOptions, ShowOptions>? options = null)
        {
            Host = host ?? new FakeShowHost();
            Package = deck.Package;
            var o = new ShowOptions { Package = Package, Silent = true, Clock = () => Now, OpenLink = Opened.Add };
            Show = new SlideShow(Host, deck.Presentation, new SlideRenderer(Package, new TextLayouter()), from, options?.Invoke(o) ?? o);
            Show.Ended += () => Ends++;
            Started = Show.StartAsync(presenter).GetAwaiter().GetResult();
        }

        public FakeShowHost Host { get; }
        public OfficePackage Package { get; }
        public SlideShow Show { get; }
        public bool Started { get; }
        public int Ends { get; private set; }
        public double Now { get; private set; }
        public List<string> Opened { get; } = [];
        public ShowSession Session => Show.Session!;

        public void Wait(double ms)
        {
            Now += ms;
            Session.Refresh();
        }

        public Talk Press(params Key[] keys)
        {
            foreach (var k in keys) Assert.True(Show.Press(k), k.ToString());
            return this;
        }

        public Color Seen(double x = 0.9, double y = 0.9) => ShowHarness.Pixels(ShowHarness.Picture(Show.Audience!))(x, y);

        public void Dispose()
        {
            Show.End();
            Package.Dispose();
        }
    }

    private static readonly Color Red = Color.FromRgb(255, 0, 0), Green = Color.FromRgb(0, 255, 0), Blue = Color.FromRgb(0, 0, 255), Yellow = Color.FromRgb(255, 255, 0);

    // ───────────── the way through ─────────────

    [Fact]
    public void Keys_walk_through_the_slides() => ShowHarness.Run(() =>
    {
        using var t = new Talk(Slides(Four));
        Assert.True(t.Started && t.Show.Runs);
        Assert.Equal(Red, t.Seen());
        t.Press(Key.Space);
        Assert.Equal((1, Green), (t.Show.Index, t.Seen()));
        t.Press(Key.N, Key.PageDown);
        Assert.Equal((3, Yellow), (t.Show.Index, t.Seen()));
        t.Press(Key.Left, Key.Back, Key.P);
        Assert.Equal((0, Red), (t.Show.Index, t.Seen()));
        t.Press(Key.End);
        Assert.Equal(3, t.Show.Index);
        t.Press(Key.Home);
        Assert.Equal(0, t.Show.Index);
        t.Press(Key.D3, Key.Enter);
        Assert.Equal((2, Blue), (t.Show.Index, t.Seen()));
        // there is no slide 9: nothing happens
        t.Press(Key.NumPad9, Key.Enter);
        Assert.Equal(2, t.Show.Index);
        Assert.Equal("There is no slide 9", t.Show.Audience!.Note.Text);
        t.Press(Key.Right, Key.Right);
        Assert.True(t.Session.Run.IsOver);
        Assert.Equal(Colors.Black, t.Seen());
        // back from the end, then out
        t.Press(Key.Left);
        Assert.Equal((3, Yellow), (t.Show.Index, t.Seen()));
        t.Press(Key.Right, Key.Right);
        Assert.False(t.Show.Runs);
        Assert.Equal((1, 0, 0, 0, 3), (t.Ends, t.Host.Open.Count, t.Host.Awake, t.Host.Listeners, t.Show.Index));
    });

    [Fact]
    public void Hidden_slides_are_left_out() => ShowHarness.Run(() =>
    {
        using var t = new Talk(Slides(Plain("FF0000", attributes: "show=\"0\""), Plain("00FF00"), Plain("0000FF", attributes: "show=\"0\""), Plain("FFFF00")));
        Assert.Equal(1, t.Show.Index);
        t.Press(Key.Right);
        Assert.Equal(3, t.Show.Index);
        t.Press(Key.Left, Key.H);
        Assert.Equal(2, t.Show.Index);
        // a hidden one can be asked for by its number, and one begins with it when it is in front
        t.Press(Key.D1, Key.Enter);
        Assert.Equal(0, t.Show.Index);
        using var here = new Talk(Slides(Plain("FF0000"), Plain("00FF00", attributes: "show=\"0\""), Plain("0000FF")), from: 1);
        Assert.Equal(1, here.Show.Index);
    });

    [Fact]
    public void Slides_that_go_on_by_themselves() => ShowHarness.Run(() =>
    {
        var timing = TimingXml("", Effect(FadeIn(2, 500)));
        using var t = new Talk(Slides(Plain("FF0000", "<p:transition advTm=\"2000\" advClick=\"0\"/>"), Plain("00FF00", "<p:transition advTm=\"1000\"/>" + timing), Plain("0000FF")));
        // no click goes on here, a key does
        t.Show.Audience!.Input.Click(new Point(500, 300));
        Assert.Equal(0, t.Show.Index);
        t.Wait(1999);
        Assert.Equal(0, t.Show.Index);
        t.Wait(1);
        Assert.Equal((1, 0), (t.Show.Index, t.Session.Run.Run.Done));
        // the click that is left is made when the time is over, then the slide goes
        t.Wait(1000);
        Assert.Equal((1, 1), (t.Show.Index, t.Session.Run.Run.Done));
        t.Wait(499);
        Assert.Equal(1, t.Show.Index);
        t.Wait(2);
        Assert.Equal(2, t.Show.Index);
        t.Wait(100000);
        Assert.Equal(2, t.Show.Index);
        // standing still it neither makes pictures nor waits for anything
        Assert.False(t.Session.IsLooping);
        Assert.Equal(double.PositiveInfinity, t.Session.Run.DueAt(t.Now));
    });

    // ───────────── what the file says about its show ─────────────

    /// <summary>The same slides with settings of the show (p:showPr in presProps.xml).</summary>
    private static (OfficePackage Package, Presentation Presentation) Set((OfficePackage Package, Presentation Presentation) deck, string attributes, string inside = "<p:present/>")
    {
        deck.Package.SetText("ppt/presProps.xml", $"<p:presentationPr xmlns:p=\"{Office.Xml.Namespaces.P}\" xmlns:a=\"{Office.Xml.Namespaces.A}\"><p:showPr {attributes}>{inside}</p:showPr></p:presentationPr>", "application/vnd.openxmlformats-officedocument.presentationml.presProps+xml");
        deck.Package.AddRel("ppt/presentation.xml", "presProps", "ppt/presProps.xml");
        return (deck.Package, PresentationReader.Read(deck.Package));
    }

    private static (OfficePackage, Presentation) Timed => Slides(Plain("FF0000", "<p:transition advTm=\"100\"/>"), Plain("00FF00", "<p:transition advTm=\"100\"/>"));

    [Fact]
    public void The_file_says_loop() => ShowHarness.Run(() =>
    {
        using var t = new Talk(Set(Slides(Four), "loop=\"1\""));
        t.Press(Key.Right, Key.Right, Key.Right, Key.Right);
        Assert.Equal((0, Red), (t.Show.Index, t.Seen()));
        Assert.True(t.Show.Runs);
    });

    [Fact]
    public void The_file_says_only_some_slides() => ShowHarness.Run(() =>
    {
        using var t = new Talk(Set(Slides(Four), "", "<p:present/><p:sldRg st=\"2\" end=\"3\"/>"));
        Assert.Equal((1, Green), (t.Show.Index, t.Seen()));
        t.Press(Key.Left);
        Assert.Equal(1, t.Show.Index);
        t.Press(Key.End);
        Assert.Equal((2, Blue), (t.Show.Index, t.Seen()));
        t.Press(Key.Right);
        Assert.True(t.Session.Run.IsOver);
    });

    /// <summary>The first slide has the number 5: the file still counts from the first slide (asked PowerPoint, see ShowSettingsTests).</summary>
    [Fact]
    public void The_range_is_counted_from_the_first_slide_whatever_its_number() => ShowHarness.Run(() =>
    {
        var (package, _) = Slides(Four);
        package.SetText("ppt/presentation.xml", package.ReadText("ppt/presentation.xml").Replace("<p:presentation ", "<p:presentation firstSlideNum=\"5\" ", StringComparison.Ordinal));
        using var t = new Talk(Set((package, PresentationReader.Read(package)), "", "<p:present/><p:sldRg st=\"2\" end=\"3\"/>"));
        Assert.Equal(6, t.Session.Presentation.NumberOf(1));
        Assert.Equal((1, Green), (t.Show.Index, t.Seen()));
        t.Press(Key.End);
        Assert.Equal((2, Blue), (t.Show.Index, t.Seen()));
    });

    [Fact]
    public void The_file_says_without_animations() => ShowHarness.Run(() =>
    {
        (string, string, string)[] slides = [Plain("FF0000", TimingXml("", Effect(FadeIn(2, 500)))), Plain("00FF00")];
        using var with = new Talk(Set(Slides(slides), "showAnimation=\"1\""));
        Assert.Equal(Colors.White, with.Seen());
        using var without = new Talk(Set(Slides(slides), "showAnimation=\"0\""));
        Assert.Equal(Red, without.Seen());
        without.Press(Key.Right);
        Assert.Equal(1, without.Show.Index);
    });

    [Fact]
    public void The_file_says_without_times() => ShowHarness.Run(() =>
    {
        using var t = new Talk(Set(Timed, "useTimings=\"0\""));
        t.Wait(100_000);
        Assert.Equal(0, t.Show.Index);
        using var with = new Talk(Set(Timed, "useTimings=\"1\""));
        with.Wait(101);
        Assert.Equal(1, with.Show.Index);
    });

    [Fact]
    public void The_file_says_in_a_window() => ShowHarness.Run(() =>
    {
        using var t = new Talk(Set(Slides(Four), "", "<p:browse/>"), TwoScreens(), presenter: false);
        var (role, window, _) = Assert.Single(t.Host.Open);
        Assert.Equal((ShowWindowRole.Window, null), (role, t.Host.Places[window]));
        t.Press(Key.Right);
        Assert.Equal(Green, t.Seen(0.5, 0.6));
        // a window of its own does not care which screens there are
        t.Host.Change(FakeShowHost.Laptop);
        Assert.True(t.Show.Runs && t.Host.Open.Count == 1);
    });

    [Theory]
    [InlineData("<a:srgbClr val=\"00B050\"/>", 0x00, 0xB0, 0x50), InlineData("<a:prstClr val=\"blue\"/>", 0, 0, 255), InlineData("<a:schemeClr val=\"accent2\"/>", 0xED, 0x7D, 0x31)]
    public void The_file_says_the_color_of_the_pen(string color, byte r, byte g, byte b) => ShowHarness.Run(() =>
    {
        using var t = new Talk(Set(Slides(Plain("FFFFFF"), Plain("000000")), "", $"<p:present/><p:penClr>{color}</p:penClr>"));
        Assert.True(t.Show.Press(Key.P, ModifierKeys.Control));
        var input = t.Show.Audience!.Input;
        input.Down(new Point(400, 384));
        input.Move(new Point(700, 384));
        input.Move(new Point(960, 384));
        input.Up(new Point(960, 384));
        Assert.Equal(Color.FromRgb(r, g, b), t.Seen(0.5, 0.5));
        // it can be chosen again after another one
        t.Show.Audience.Overlay.OpenTools(new Point(100, 100));
        Assert.True(t.Show.Audience.Overlay.IsOpen);
    });

    [Fact]
    public void The_file_says_kiosk() => ShowHarness.Run(() =>
    {
        using var kiosk = new Talk(Set(Timed, "", "<p:kiosk/>"));
        kiosk.Show.Audience!.Input.Click(new Point(5, 5));
        Assert.Equal(0, kiosk.Show.Index);
        kiosk.Wait(101);
        kiosk.Wait(101);
        Assert.Equal(0, kiosk.Show.Index);
        Assert.Equal(1, kiosk.Session.Run.LastViewed);
    });

    [Fact]
    public void A_transition_is_played_and_can_be_cut_short() => ShowHarness.Run(() =>
    {
        using var t = new Talk(Slides(Plain("FF0000"), Plain("0000FF", "<p:transition><p:push dir=\"l\"/></p:transition>"), Plain("00FF00", "<p:transition><p:fade/></p:transition>" + TimingXml("", Effect(FadeIn(2, 400), "afterEffect")))));
        t.Press(Key.Right);
        Assert.NotNull(t.Session.Run.Change);
        Assert.Equal((Red, Red), (t.Seen(0.02), t.Seen(0.98)));
        t.Wait(100);
        Assert.Equal((Red, Blue), (t.Seen(0.02), t.Seen(0.98)));
        t.Press(Key.Right);
        Assert.Null(t.Session.Run.Change);
        Assert.Equal((1, Blue), (t.Show.Index, t.Seen(0.02)));
        // what starts by itself waits until the slide is there
        t.Press(Key.Right);
        t.Wait(250);
        Assert.Equal(0, t.Session.Run.Run.Done);
        t.Wait(250);
        Assert.Equal(1, t.Session.Run.Run.Done);
        Assert.True(t.Session.IsLooping);
        t.Wait(401);
        Assert.Equal(Green, t.Seen());
        Assert.False(t.Session.IsLooping);
        // backwards there is no transition, and everything is on the slide
        t.Press(Key.Left);
        Assert.Equal((1, Blue), (t.Show.Index, t.Seen()));
    });

    [Fact]
    public void A_slow_computer_does_not_make_animations_longer() => ShowHarness.Run(() =>
    {
        double now = 0;
        using var t = new Talk(Slides(Plain("FF0000"), Plain("0000FF", "<p:transition spd=\"slow\"><p:fade/></p:transition>")), options: o => o with { Clock = () => now });
        t.Press(Key.Right);
        // the first pictures take long: the beginning is still seen
        now += 400;
        t.Session.Render();
        Assert.True(t.Session.Run.Change!.ShareAt(t.Session.Clock.Now) < 0.05);
        // then a picture comes only every 200 ms, and the second is over after a second
        var pictures = 0;
        for (; t.Session.Run.Change is not null && pictures < 100; pictures++)
        {
            now += 200;
            t.Session.Render();
        }
        Assert.InRange(pictures, 5, 7);
    });

    // ───────────── curtains, zoom, pen ─────────────

    [Fact]
    public void Black_white_pause_and_zoom() => ShowHarness.Run(() =>
    {
        using var t = new Talk(Slides(Four));
        t.Press(Key.B);
        Assert.Equal(Colors.Black, t.Seen());
        t.Press(Key.B);
        Assert.Equal(Red, t.Seen());
        t.Press(Key.W);
        Assert.Equal(Colors.White, t.Seen());
        // the first key only lifts the curtain
        t.Press(Key.Right);
        Assert.Equal((0, Red), (t.Show.Index, t.Seen()));
        t.Press(Key.S);
        Assert.True(t.Session.IsPaused);
        Assert.Equal("Paused", t.Show.Audience!.Note.Text);
        t.Press(Key.S);
        Assert.Equal("", t.Show.Audience.Note.Text);
        t.Press(Key.OemPlus);
        Assert.Equal(1.5, t.Session.Zoom.Scale);
        // the wheel with Ctrl keeps the place under the pointer
        var board = t.Show.Audience.Board;
        var at = new Point(300, 200);
        var before = board.ToSlide(at);
        t.Show.Audience.Input.Wheel(120, at, zoom: true);
        Assert.Equal(before.X, board.ToSlide(at).X, 0);
        Assert.Equal(before.Y, board.ToSlide(at).Y, 0);
        t.Press(Key.Escape);
        Assert.Equal(1, t.Session.Zoom.Scale);
        Assert.True(t.Show.Runs);
        t.Press(Key.Escape);
        Assert.False(t.Show.Runs);
    });

    [Fact]
    public void The_pen_draws_and_the_eraser_takes_away() => ShowHarness.Run(() =>
    {
        using var t = new Talk(Slides(Four));
        var input = t.Show.Audience!.Input;
        Assert.True(t.Show.Press(Key.P, ModifierKeys.Control));
        Assert.Equal(ShowTool.Pen, t.Session.Tool);
        t.Session.PenColor = Colors.White;
        input.Down(new Point(400, 384));
        for (var x = 410; x < 960; x += 10) input.Move(new Point(x, 384));
        input.Up(new Point(960, 384));
        // drawing does not go on to the next slide
        Assert.Equal(0, t.Show.Index);
        Assert.Equal(Colors.White, t.Seen(0.5, 0.5));
        t.Press(Key.Right);
        Assert.Equal(Green, t.Seen(0.5, 0.5));
        t.Press(Key.Left);
        Assert.Equal(Colors.White, t.Seen(0.5, 0.5));
        Assert.True(t.Show.Press(Key.M, ModifierKeys.Control));
        Assert.Equal(Red, t.Seen(0.5, 0.5));
        Assert.True(t.Show.Press(Key.M, ModifierKeys.Control));
        Assert.True(t.Show.Press(Key.E, ModifierKeys.Control));
        input.Down(new Point(600, 386));
        input.Up(new Point(600, 386));
        Assert.False(t.Session.Ink.Any);
        Assert.Equal(Red, t.Seen(0.5, 0.5));
        // Esc puts the tool down first
        t.Press(Key.Escape);
        Assert.True(t.Show.Runs && t.Session.Tool == ShowTool.Arrow);
        Assert.True(t.Show.Press(Key.L, ModifierKeys.Control));
        input.Move(new Point(683, 384));
        Assert.NotNull(t.Session.Laser);
        Assert.True(t.Seen(0.5, 0.5) is { G: > 200 });
    });

    [Fact]
    public void Links_and_actions() => ShowHarness.Run(() =>
    {
        static string Link(int id, double x, string link) => Deck.Shape(id, x, 10, 80, 60, Deck.Blue).Replace($"name=\"Shape {id}\"/>", $"name=\"Shape {id}\"><a:hlinkClick {link}/></p:cNvPr>");
        var (package, _) = Deck.Make([Link(3, 0, "r:id=\"\" action=\"ppaction://hlinkshowjump?jump=lastslide\"") + Link(4, 100, "r:id=\"rIdWeb\"") + Link(5, 200, "r:id=\"rIdSlide\" action=\"ppaction://hlinksldjump\"") + Link(6, 300, "r:id=\"\" action=\"ppaction://macro?name=Evil\"")
            + Deck.Shape(7, 0, 200, 500, 60, "", text: "<a:r><a:t>see </a:t></a:r><a:r><a:rPr><a:hlinkClick r:id=\"rIdWeb\"/></a:rPr><a:t>theaddress</a:t></a:r>"), "", ""]);
        package.AddRel("ppt/slides/slide1.xml", "hyperlink", "https://example.org/a", true, "rIdWeb");
        package.AddRel("ppt/slides/slide1.xml", "slide", "ppt/slides/slide2.xml", false, "rIdSlide");
        using var t = new Talk((package, PresentationReader.Read(package)));
        var input = t.Show.Audience!.Input;
        input.Click(new Point(140, 40));
        Assert.Equal(["https://example.org/a"], t.Opened);
        Assert.Equal(0, t.Show.Index);
        // a word with a link inside of a text
        var piece = t.Show.Audience.Board.Stage!.Slide.Piece(7)!;
        var word = piece.Text!.BoxesOf(new TextPoint(0, 5), new TextPoint(0, 9))[0];
        input.Click((piece.TextToShape * piece.ToPage).Transform(new Point(word.X + word.Width / 2, word.Y + word.Height / 2)));
        Assert.Equal(2, t.Opened.Count);
        input.Click(new Point(240, 40));
        Assert.Equal(1, t.Show.Index);
        t.Press(Key.Home);
        input.Click(new Point(40, 40));
        Assert.Equal(2, t.Show.Index);
        // a macro is nothing: the click goes on
        t.Press(Key.Home);
        input.Click(new Point(340, 40));
        Assert.Equal(1, t.Show.Index);
        // by keyboard
        t.Press(Key.Home, Key.Tab, Key.Tab, Key.Enter);
        Assert.Equal(3, t.Opened.Count);
    });

    [Fact]
    public void Swipes_and_wheel() => ShowHarness.Run(() =>
    {
        using var t = new Talk(Slides(Four));
        var input = t.Show.Audience!.Input;
        input.Down(new Point(700, 300));
        input.Move(new Point(500, 310));
        input.Up(new Point(500, 310), finger: true);
        Assert.Equal(1, t.Show.Index);
        input.Down(new Point(300, 300));
        input.Move(new Point(500, 310));
        input.Up(new Point(500, 310), finger: true);
        Assert.Equal(0, t.Show.Index);
        // many small turns of a fine wheel are one step
        for (var i = 0; i < 4; i++) input.Wheel(-30, default, false);
        Assert.Equal(1, t.Show.Index);
        input.Wheel(120, default, false);
        Assert.Equal(0, t.Show.Index);
    });

    [Fact]
    public void Escape_leads_out_of_every_state() => ShowHarness.Run(() =>
    {
        // what is done first, and how often Esc is needed: once out of what one is in the middle of, once out of the show
        (string Name, Action<Talk> Do, int Times)[] states =
        [
            ("standing", static _ => { }, 1), ("transition", static t => t.Press(Key.Right), 1), ("animation", static t => { t.Press(Key.Right, Key.Right, Key.Right); t.Wait(50); }, 1),
            ("menu", static t => t.Show.Audience!.Overlay.OpenMain(new Point(100, 100)), 2), ("pen menu", static t => t.Show.Audience!.Overlay.OpenTools(new Point(100, 100)), 2), ("keys", static t => t.Press(Key.F1), 2), ("all slides", static t => t.Press(Key.G), 2),
            ("menu in a transition", static t => { t.Press(Key.Right); t.Show.Audience!.Overlay.OpenMain(new Point(100, 100)); }, 2),
            ("zoom", static t => t.Press(Key.OemPlus), 2), ("pen", static t => t.Show.Press(Key.P, ModifierKeys.Control), 2), ("drawing", static t => { t.Session.Tool = ShowTool.Pen; t.Show.Audience!.Input.Down(new Point(50, 50)); }, 2),
            ("number", static t => t.Press(Key.D2), 2), ("paused", static t => t.Press(Key.S), 1), ("paused transition", static t => t.Press(Key.Right, Key.S), 1), ("black", static t => t.Press(Key.B), 1), ("white", static t => t.Press(Key.W), 1),
            ("end", static t => t.Press(Key.End, Key.Right), 1),
        ];
        foreach (var two in new[] { false, true })
            foreach (var (name, act, times) in states)
            {
                using var t = new Talk(Slides(Plain("FF0000"), Plain("00FF00", "<p:transition><p:fade/></p:transition>" + TimingXml("", Effect(FadeIn(2, 500)))), Plain("0000FF")), two ? TwoScreens() : null);
                act(t);
                for (var i = 1; i < times; i++)
                {
                    Assert.True(t.Show.Press(Key.Escape), name);
                    Assert.True(t.Show.Runs, name + ": the first Esc ended the show");
                }
                Assert.True(t.Show.Press(Key.Escape), name);
                Assert.False(t.Show.Runs, name);
                Assert.Equal((1, 0, 0, 0), (t.Ends, t.Host.Open.Count, t.Host.Awake, t.Host.Listeners));
            }
    });

    // ───────────── two screens ─────────────

    private static FakeShowHost TwoScreens(bool dark = true) => new() { Dark = dark, Now = { FakeShowHost.Projector } };

    [Fact]
    public void The_speaker_has_a_window_of_their_own() => ShowHarness.Run(() =>
    {
        using var t = new Talk(Slides(Four), TwoScreens());
        Assert.Equal([ShowWindowRole.Presenter, ShowWindowRole.Audience], t.Host.Open.Select(static o => o.Role));
        var p = t.Show.Presenter!;
        Assert.True(ShowHarness.Until(() => p.Next.Slide is not null));
        Assert.Equal((false, 1), (p.Next.IsStep, t.Session.Presentation.IndexOf(p.Next.Slide!.Part)));
        // the audience sees black, the speaker goes on seeing the slide
        t.Press(Key.B);
        Assert.Equal(Colors.Black, t.Seen());
        Assert.Equal("The audience sees a black screen", p.NoticeText);
        Assert.Equal(Red, ShowHarness.Pixels(ShowHarness.Picture(p.Board))(0.5, 0.6));
        t.Press(Key.B, Key.D4);
        // what is typed is not shown to the audience
        Assert.Equal(("Slide 4 – Enter", ""), (p.Note.Text, t.Show.Audience!.Note.Text));
        t.Press(Key.Enter);
        Assert.True(ShowHarness.Until(() => p.Next.IsEnd));
        Assert.Equal(3, t.Show.Index);
        // all slides open in the window the key was pressed in
        Assert.True(t.Show.Press(Key.G, atSpeaker: true));
        Assert.True(p.Overlay.IsOpen && !t.Show.Audience.Overlay.IsOpen);
        p.UpdateLayout();
        Assert.True(t.Show.Press(Key.Left, atSpeaker: true) && t.Show.Press(Key.Enter, atSpeaker: true));
        Assert.Equal((false, 2), (p.Overlay.IsOpen, t.Show.Index));
    });

    [Fact]
    public void Screens_are_swapped_with_one_key() => ShowHarness.Run(() =>
    {
        using var t = new Talk(Slides(Four), TwoScreens());
        Window own = t.Host.Open[0].Window, audience = t.Host.Open[1].Window;
        Assert.Equal((FakeShowHost.Laptop, FakeShowHost.Projector), (t.Host.Places[own], t.Host.Places[audience]));
        t.Press(Key.X);
        Assert.Equal((FakeShowHost.Projector, FakeShowHost.Laptop), (t.Host.Places[own], t.Host.Places[audience]));
        Assert.Equal(FakeShowHost.Laptop, t.Host.Remembered!.Audience);
        Assert.Equal(Red, t.Seen());
        // with a third screen the audience can get that one
        var third = new ShowScreen("third", "Third", new Int32Rect(3000, 0, 800, 600), 1, false);
        t.Host.Now.Add(third);
        t.Show.ShowOn(third);
        Assert.Equal((FakeShowHost.Projector, third), (t.Host.Places[own], t.Host.Places[audience]));
        t.Host.Now.Remove(third);
        t.Show.ShowOn(FakeShowHost.Projector);
        // without the presenter view, and with it again
        t.Show.TogglePresenter();
        Assert.False(t.Show.HasPresenter || t.Show.HasTwoWindows);
        Assert.False(t.Show.Press(Key.X));
        t.Show.TogglePresenter();
        Assert.True(t.Show.HasTwoWindows);
    });

    [Fact]
    public void A_projector_that_is_unplugged_does_not_end_the_talk() => ShowHarness.Run(() =>
    {
        using var t = new Talk(Slides(Four), TwoScreens());
        t.Press(Key.Right);
        t.Host.Change(FakeShowHost.Laptop);
        Assert.True(t.Show.Runs && t.Show.HasPresenter && t.Show.Audience is null);
        Assert.Equal("The audience's screen was unplugged", t.Show.Presenter!.NoticeText);
        t.Press(Key.Right);
        Assert.Equal(2, t.Show.Index);
        // plugged in again: the slides are back where they were
        t.Host.Change(FakeShowHost.Laptop, FakeShowHost.Projector);
        Assert.True(t.Show.HasTwoWindows);
        Assert.Equal((Blue, FakeShowHost.Projector), (t.Seen(), t.Host.Places[t.Host.Open.First(static o => o.Role == ShowWindowRole.Audience).Window]));
        Assert.Equal("", t.Show.Presenter.NoticeText);
        // the speaker's own screen goes
        t.Host.Change(FakeShowHost.Projector);
        Assert.True(t.Show.Runs && !t.Show.HasPresenter);
        Assert.Equal(Blue, t.Seen());

        // no presenter view: the slides move to the screen that is left
        using var alone = new Talk(Slides(Four), TwoScreens(), presenter: false);
        alone.Host.Change(FakeShowHost.Laptop);
        Assert.Equal(FakeShowHost.Laptop, alone.Host.Places[alone.Host.Open.Single().Window]);
        Assert.True(alone.Show.Runs);
    });

    [Fact]
    public void Practice_with_one_screen() => ShowHarness.Run(() =>
    {
        using var t = new Talk(Slides(Four), presenter: true);
        Assert.Equal((ShowWindowRole.Presenter, (ShowScreen?)null), (t.Host.Open.Single().Role, t.Host.Places[t.Host.Open[0].Window]));
        Assert.Equal("Practice: nobody else sees this", t.Show.Presenter!.NoticeText);
        t.Press(Key.Right);
        Assert.Equal(1, t.Show.Index);
        t.Wait(65_000);
        t.Session.Timer.Toggle();
        Assert.Equal(TimeSpan.FromSeconds(65), t.Session.Timer.Elapsed);
        t.Wait(5000);
        Assert.Equal(65, t.Session.Timer.Elapsed.TotalSeconds);
        t.Session.Timer.Reset();
        t.Session.Timer.Toggle();
        t.Wait(1000);
        Assert.Equal(1, t.Session.Timer.Elapsed.TotalSeconds);
    });

    [Fact]
    public void Without_a_window_there_is_no_show() => ShowHarness.Run(() =>
    {
        using var no = new Talk(Slides(Four), new FakeShowHost { Refuses = true });
        Assert.False(no.Started || no.Show.Runs);
        Assert.Equal((0, 0), (no.Host.Awake, no.Host.Listeners));
        using var up = new Talk(Slides(Four), new FakeShowHost { GivesUp = true });
        Assert.False(up.Started);
        Assert.Equal(0, up.Ends);
    });

    // ───────────── ahead of time, and afterwards ─────────────

    [Fact]
    public void The_speaker_never_waits_for_a_slide_that_is_still_being_made() => ShowHarness.Run(() =>
    {
        var deck = Slides(Four);
        var slow = new BusyRenderer(new SlideRenderer(deck.Package, new TextLayouter()));
        var show = new SlideShow(TwoScreens(), deck.Presentation, slow, 0, new ShowOptions { Package = deck.Package, Silent = true });
        Assert.True(show.StartAsync().GetAwaiter().GetResult());
        // it is being made and will not be ready before the gate opens; all the same this thread goes on
        Assert.True(ShowHarness.Until(() => slow.Waiting > 0));
        ShowHarness.Pump(60);
        Assert.False(slow.Gate.IsSet);
        Assert.Null(show.Presenter!.Next.Slide);
        // as soon as it is made it is shown, without anybody asking again
        slow.Gate.Set();
        Assert.True(ShowHarness.Until(() => show.Presenter.Next.Slide?.Part.EndsWith("slide2.xml") == true));
        show.End();
        deck.Package.Dispose();
    });

    [Fact]
    public void The_next_slide_is_ready_before_it_is_needed() => ShowHarness.Run(() =>
    {
        using var t = new Talk(Slides(Four));
        Assert.True(ShowHarness.Until(() => t.Session.Next is not null));
        var ahead = t.Session.Next!;
        t.Press(Key.Right);
        Assert.Same(ahead.Run, t.Session.Run.Run);
        Assert.Same(ahead.Slide, t.Show.Audience!.Board.Stage!.Slide);
        Assert.Equal(Green, t.Seen());
        Assert.True(ShowHarness.Until(() => t.Session.Next is { } n && n.Slide.Slide.Part.EndsWith("slide3.xml")));
        Assert.Equal(Green, t.Seen());
    });

    /// <summary>A computer so busy that whatever is drawn in the background is not ready before the show is over.</summary>
    private sealed class BusyRenderer(ISlideRenderer real) : ISlideRenderer
    {
        private readonly int _ui = Environment.CurrentManagedThreadId;

        public ManualResetEventSlim Gate { get; } = new(false);

        public int Waiting;

        public ISlideScene Create(Presentation presentation, SlidePage page, SceneOptions options)
        {
            if (Environment.CurrentManagedThreadId != _ui)
            {
                Interlocked.Increment(ref Waiting);
                Gate.Wait(300000);
            }
            return real.Create(presentation, page, options);
        }

        public void Release() => real.Release();

        public void Release(SceneUse use) => real.Release(use);
    }

    [Theory, InlineData(false), InlineData(true)]
    public void Nothing_is_left_of_a_show(bool busy) => ShowHarness.Run(() =>
    {
        var deck = Slides(Four);
        ISlideRenderer renderer = new SlideRenderer(deck.Package, new TextLayouter());
        var slow = busy ? new BusyRenderer(renderer) : null;
        if (slow is not null) renderer = slow;
        var host = TwoScreens();
        var gone = Play();
        ShowHarness.Until(() =>
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            return !gone.Any(static g => g.IsAlive);
        }, 60000);
        Assert.Equal([], gone.Select(static (g, i) => (g.IsAlive, i)).Where(static g => g.IsAlive).Select(static g => g.i));
        Assert.Equal((0, 0, 0), (host.Open.Count, host.Awake, host.Listeners));
        // the work was really still going on
        Assert.True(slow is null || slow.Waiting > 0 && !slow.Gate.IsSet);
        slow?.Gate.Set();

        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        List<WeakReference> Play()
        {
            var show = new SlideShow(host, deck.Presentation, renderer, 0, new ShowOptions { Package = deck.Package, Silent = true });
            Assert.True(show.StartAsync().GetAwaiter().GetResult());
            ShowHarness.Pump(50);
            if (!busy) show.Press(Key.Right);
            show.Press(Key.G);
            var grid = show.Audience!.Overlay;
            grid.UpdateLayout();
            ShowHarness.Arrange(show.Audience, 1280, 720);
            ShowHarness.Picture(show.Audience);
            ShowHarness.Pump(50);
            if (slow is not null) Assert.True(ShowHarness.Until(() => slow.Waiting > 0));
            show.Press(Key.Escape);
            ShowHarness.Pump(20);
            List<WeakReference> all = [new(show), new(show.Session), new(show.Audience), new(show.Presenter), new(show.Audience!.Board), new(show.Audience.Board.Stage), new(show.Audience.Board.Stage!.Slide.Scene), new(show.Session!.Run), new(host.Open[0].Window)];
            host.Places.Clear();
            show.End();
            return all;
        }
    });

    [Fact]
    public void A_preview_plays_once_and_says_so() => ShowHarness.Run(() =>
    {
        var (package, presentation) = Slides(Plain("FF0000"), Plain("0000FF", "<p:transition><p:fade/></p:transition>" + TimingXml("", Effect(FadeIn(2, 400)), Effect(FadeIn(2, 100), attributes: "repeatCount=\"indefinite\""))));
        double now = 0;
        var done = 0;
        var stage = (PreviewStage)new PreviewPlayer(new SlideRenderer(package, new TextLayouter()), () => now).Create(new SlidePreview(presentation, presentation.Slides[1]) { Transition = true, Animations = true }, () => done++);
        ShowHarness.Arrange(stage, 480, 270);
        stage.Start();
        Color At(double t)
        {
            now = t;
            stage.Step();
            return ShowHarness.Pixels(ShowHarness.Picture(stage))(0.9, 0.9);
        }
        Assert.Equal(Red, At(0));
        // the shape is not there yet: the change goes to an empty slide
        Assert.Equal(Colors.White, At(500));
        for (var t = 501.0; t < 1000; t += 16) At(t);
        Assert.Equal(Blue, At(1000));
        for (var t = 1001.0; t < 4000 && done == 0; t += 16) At(t);
        Assert.Equal((1, true, false), (done, stage.IsOver, stage.Plays));
    });

    // ───────────── pictures ─────────────

    [Theory, InlineData(true), InlineData(false)]
    public void Both_windows_look_right(bool dark)
    {
        var file = SlideSamples.CorpusFiles().FirstOrDefault(static f => Path.GetFileName(f) == "12-notes-comments.pptx");
        if (file is null) return;
        ShowHarness.Run(() =>
        {
            using var t = new Talk(SlideSamples.Open(file), TwoScreens(dark), options: o => o with { Labels = dark ? ShowLabels.InPolish : new ShowLabels() });
            var name = dark ? "dark" : "light";
            t.Press(Key.Right);
            t.Wait(2000);
            ShowHarness.Pump(300);
            var p = t.Show.Presenter!;
            p.UpdateLayout();
            Assert.True(p.NotesText.Trim().Length > 20);
            Assert.Contains(dark ? "Slajd 2 z 4" : "Slide 2 of 4", All<System.Windows.Controls.TextBlock>(p).Select(static x => x.Text));
            ShowHarness.Save(ShowHarness.Picture(p), "presenter-" + name);
            t.Session.Tool = ShowTool.Pen;
            var input = p.Input;
            input.Down(new Point(200, 200));
            for (var i = 0; i < 60; i++) input.Move(new Point(200 + i * 4, 200 + 30 * Math.Sin(i / 6.0)));
            input.Up(new Point(440, 200));
            p.Overlay.OpenTools(new Point(150, 640));
            p.UpdateLayout();
            ShowHarness.Save(ShowHarness.Picture(p), "presenter-tools-" + name);
            p.Overlay.OpenMain(new Point(500, 200));
            p.UpdateLayout();
            ShowHarness.Save(ShowHarness.Picture(p), "presenter-menu-" + name);
            p.Overlay.OpenKeys();
            p.UpdateLayout();
            ShowHarness.Save(ShowHarness.Picture(p), "presenter-keys-" + name);
            p.Overlay.OpenSlides();
            p.UpdateLayout();
            ShowHarness.Picture(p);
            p.Overlay.Slides!.WhenDrawn().Wait(20000);
            ShowHarness.Pump(100);
            ShowHarness.Save(ShowHarness.Picture(p), "grid-" + name);
            p.Overlay.Close();
            // the audience's screen when there is no presenter view: the quiet bar and the menu of the right button
            t.Show.TogglePresenter();
            var a = t.Show.Audience!;
            a.Pose();
            a.Overlay.OpenMain(new Point(620, 180));
            a.UpdateLayout();
            Assert.True(a.IsBarShown);
            ShowHarness.Save(ShowHarness.Picture(a), "audience-" + name);
        });

        static IEnumerable<T> All<T>(DependencyObject d) where T : DependencyObject
        {
            for (var i = 0; i < VisualTreeHelper.GetChildrenCount(d); i++)
            {
                var c = VisualTreeHelper.GetChild(d, i);
                if (c is T t) yield return t;
                foreach (var x in All<T>(c)) yield return x;
            }
        }
    }
}
