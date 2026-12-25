using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Threading;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Office.Tests.WordViews;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.Rendering;
using BetterNotepad.Slides.Wpf.Typesetting;
using BetterNotepad.Slides.Wpf.View;
using Xunit.Abstractions;
using DeckView = BetterNotepad.Slides.Wpf.View.SlidesView;

namespace BetterNotepad.Office.Tests.SlidesViews;

/// <summary>
/// The view in a real window with keyboard, mouse and focus, and how fast it is there. Only on a desktop nobody sees:
/// BN_HIDDEN_DESKTOP=1 HiddenDesktopRunner -- dotnet test … --filter SlidesViews.LiveTests. Input comes as window messages, never
/// through the real mouse and keyboard.
/// </summary>
public sealed class LiveTests(ITestOutputHelper output)
{
    private const long Pt = 12700;

    [DllImport("user32.dll", EntryPoint = "PostMessageW")]
    private static extern bool PostMessage(nint window, int message, nint w, nint l);

    [DllImport("user32.dll")]
    private static extern uint GetDoubleClickTime();

    [DllImport("user32.dll")]
    private static extern bool GetKeyboardState(byte[] keys);

    [DllImport("user32.dll")]
    private static extern bool SetKeyboardState(byte[] keys);

    private static bool Hidden => Environment.GetEnvironmentVariable("BN_HIDDEN_DESKTOP") == "1";

    /// <summary>A window with a view in it, and the messages a hand would cause.</summary>
    private sealed class Live : IDisposable
    {
        private readonly OfficePackage _package;
        private readonly Window _window;
        private readonly nint _handle;

        public Live(OfficePackage package, Presentation p)
        {
            _package = package;
            var text = new TextLayouter();
            View = new DeckView(new PresentationEditor(p, package) { Language = "pl-PL" }, new SlidesViewServices { Renderer = new SlideRenderer(package, text), Layouter = text, Labels = SlidesViewLabels.InPolish, Author = static () => "Anna Nowak" });
            _window = new Window { Content = View, Width = 1280, Height = 860, Resources = TestTheme.Daylight(), ShowInTaskbar = false, WindowStartupLocation = WindowStartupLocation.Manual, Left = 0, Top = 0 };
            _window.Show();
            _window.Activate();
            View.FocusDocument();
            _handle = new WindowInteropHelper(_window).Handle;
            Pump(12);
        }

        public DeckView View { get; }
        public Shape Shape(int id) => View.Editor.Page!.Find(id)!;
        public string TextOf(int id) => ((AutoShape)Shape(id)).Text!.PlainText;

        public static void Pump(int rounds = 4)
        {
            for (var i = 0; i < rounds; i++)
            {
                Thread.Sleep(15);
                SlidesHarness.Pump();
            }
        }

        public void Type(string text)
        {
            foreach (var c in text) PostMessage(_handle, 0x0102, c, 1);
            Pump();
        }

        public void Key(int key)
        {
            PostMessage(_handle, 0x0100, key, 1);
            PostMessage(_handle, 0x0101, key, unchecked((nint)0xC0000001));
            Pump();
        }

        /// <param name="page">A place of the slide, points.</param>
        public void Mouse(Point page, int message, int buttons)
        {
            var at = View.Surface.TranslatePoint(View.Surface.Geometry.ToView(page), _window);
            var t = ((HwndSource)PresentationSource.FromVisual(_window)).CompositionTarget!.TransformToDevice.Transform(at);
            nint place = (int)t.Y << 16 | (int)t.X;
            // a posted message does not say that the button is down: this thread's own table of keys does
            var keys = new byte[256];
            GetKeyboardState(keys);
            (keys[1], keys[2]) = ((byte)(buttons == 1 ? 0x80 : 0), (byte)(buttons == 2 ? 0x80 : 0));
            SetKeyboardState(keys);
            PostMessage(_handle, 0x0200, buttons, place);
            if (message != 0x0200) PostMessage(_handle, message, buttons, place);
        }

        public void Click(double x, double y)
        {
            Mouse(new Point(x, y), 0x0201, 1);
            Pump();
            Mouse(new Point(x, y), 0x0202, 0);
            Pump();
        }

        public void Dispose()
        {
            View.Dispose();
            _window.Close();
            _package.Dispose();
        }
    }

    [Fact]
    public void Keyboard_mouse_and_focus_in_a_window()
    {
        if (!Hidden) return;
        SlidesHarness.Run(() =>
        {
            var (package, p) = Deck.Of(Deck.Shape(2, 100, 100, 200, 100, text: "Pierwszy") + Deck.Shape(3, 500, 250, 150, 120, text: "Drugi"), Deck.Shape(2, 50, 50, 100, 100));
            using var l = new Live(package, p);
            var v = l.View;
            Assert.True(v.Surface.IsKeyboardFocused, "the slide has the keyboard");

            // click, drag with several moves, arrow keys
            l.Click(280, 180);
            Assert.Equal([2], v.Editor.Selection.Shapes.ToArray());
            // later than a double click
            Thread.Sleep((int)GetDoubleClickTime() + 200);
            l.Mouse(new Point(280, 180), 0x0201, 1);
            Live.Pump();
            for (var i = 1; i <= 8; i++)
            {
                l.Mouse(new Point(280 + 8 * i, 180 + 11 * i), 0x0200, 1);
                Live.Pump(1);
            }
            l.Mouse(new Point(344, 268), 0x0202, 0);
            Live.Pump();
            output.WriteLine($"dragged to {l.Shape(2).OwnBox!.Value.X / Pt}, {l.Shape(2).OwnBox!.Value.Y / Pt}");
            Assert.InRange(l.Shape(2).OwnBox!.Value.X, 158 * Pt, 170 * Pt);
            Assert.InRange(l.Shape(2).OwnBox!.Value.Y, 182 * Pt, 194 * Pt);
            var x = l.Shape(2).OwnBox!.Value.X;
            l.Key(0x27);
            Assert.Equal(x + Pt, l.Shape(2).OwnBox!.Value.X);
            Assert.True(v.Surface.IsKeyboardFocused);

            // letters go into the selected shape, also Polish ones; F2 and Esc
            l.Type(" ąŻ");
            Assert.Equal("Pierwszy ąŻ", l.TextOf(2));
            l.Key(0x08);
            Assert.Equal("Pierwszy ą", l.TextOf(2));
            l.Key(0x0D);
            l.Type("dalej");
            Assert.Equal("Pierwszy ą\ndalej", l.TextOf(2));
            l.Key(0x1B);
            Assert.Null(v.Editor.Selection.Text);
            l.Key(0x09);
            Assert.Equal([3], v.Editor.Selection.Shapes.ToArray());
            l.Key(0x71);
            Assert.NotNull(v.Editor.Selection.Text);
            l.Key(0x1B);

            // menus and forms open over the slide and give the keyboard back
            l.Mouse(new Point(630, 350), 0x0204, 2);
            l.Mouse(new Point(630, 350), 0x0205, 0);
            Live.Pump();
            Assert.True(v.Menu.Popups.IsOpen, "the context menu is open");
            v.Menu.Popups.CloseAll();
            Live.Pump();
            v.RunCommand("slides.link");
            Live.Pump();
            Assert.True(v.Menu.Popups.IsOpen, "the form is open");
            v.Menu.Popups.CloseAll();
            Live.Pump();
            Assert.True(v.Surface.IsKeyboardFocused, "the slide has the keyboard after a form");

            // the find bar has its own field; Esc goes back
            v.RunCommand("slides.find");
            Live.Pump();
            Assert.False(v.Surface.IsKeyboardFocused);
            l.Type("al");
            Assert.Equal("al", v.Finder!.Pattern);
            l.Key(0x1B);
            Assert.Null(v.Finder);
            Assert.True(v.Surface.IsKeyboardFocused);

            // a comment is written in the panel
            v.RunCommand("slides.comment.new");
            Live.Pump();
            l.Type("uwaga");
            l.Key(0x0D);
            Assert.Equal("uwaga", Assert.Single(v.FrontSlide!.Comments).Text);
            v.Side = SidePane.None;
            v.FocusDocument();
            Live.Pump();

            // an equation takes the keyboard and gives it back
            v.WriteIn(3);
            l.Key(0x23);
            v.RunCommand("slides.equation");
            Live.Pump();
            Assert.True(v.MathBox!.IsKeyboardFocused, "the equation has the keyboard");
            l.Type("x/y ");
            Assert.Contains("<m:f>", v.MathBox.Omml, StringComparison.Ordinal);
            l.Key(0x0D);
            Assert.Null(v.MathBox);
            Assert.True(v.Surface.IsKeyboardFocused, "the slide has the keyboard after an equation");
            l.Type("z");
            Assert.EndsWith("z", l.TextOf(3), StringComparison.Ordinal);

            // Page Down goes on, Delete takes a shape away
            l.Key(0x22);
            Assert.Equal(1, v.FrontIndex);
            l.Click(100, 100);
            l.Key(0x2E);
            Assert.Empty(v.Editor.Page!.Shapes);
        });
    }

    [Theory, InlineData("18"), InlineData("04"), InlineData("02")]
    public void Dragging_keeps_up_with_the_hand(string deck)
    {
        if (!Hidden || SlidesHarness.Corpus(deck) is not { } file) return;
        SlidesHarness.Run(() =>
        {
            var (package, p) = SlideSamples.Open(file);
            using var l = new Live(package, p);
            var v = l.View;
            // the slide with the most on it
            var most = Enumerable.Range(0, p.Slides.Length).MaxBy(i => p.Slides[i].AllShapes().Count());
            v.GoToSlide(most);
            Live.Pump(60);
            while (v.Scene?.IsLoading == true) Live.Pump();
            v.RunCommand("slides.select.all");
            Live.Pump();
            var box = v.SelectionBounds;
            var from = v.Surface.Geometry.ToView(new Point(box.X + 1, box.Y + 1));
            var piece = v.Scene!.Shapes.First(s => v.Editor.Selection.Shapes.Contains(s.Shape.Id));
            from = v.Surface.Geometry.ToView(piece.ToPage.Transform(new Point(piece.Width * 0.97, piece.Height * 0.95)));
            v.Press(from, 1, System.Windows.Input.ModifierKeys.None);
            var times = new List<double>();
            for (var i = 1; i <= 60; i++)
            {
                var watch = Stopwatch.StartNew();
                v.Pointer(from + new Vector(i * 1.5, i), System.Windows.Input.ModifierKeys.None);
                // until the frame is drawn
                Dispatcher.CurrentDispatcher.Invoke(static () => { }, DispatcherPriority.Loaded);
                times.Add(watch.Elapsed.TotalMilliseconds);
            }
            v.Release(from + new Vector(90, 60), System.Windows.Input.ModifierKeys.None);
            times.Sort();
            output.WriteLine($"{Path.GetFileName(file)}: slide {most + 1}, {v.Editor.Selection.Shapes.Length} objects; per move median {times[30]:0.0} ms, 95 % {times[56]:0.0} ms, longest {times[^1]:0.0} ms");
        });
    }
}
