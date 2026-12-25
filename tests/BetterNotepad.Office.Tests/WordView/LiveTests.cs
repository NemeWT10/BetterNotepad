using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Wpf.View;
using PageView = BetterNotepad.Word.Wpf.View.WordView;

namespace BetterNotepad.Office.Tests.WordViews;

/// <summary>
/// The view in a real window with keyboard, mouse and focus, and how fast it is there. Only on a desktop nobody sees:
/// BN_HIDDEN_DESKTOP=1 HiddenDesktopRunner -- dotnet test … --filter LiveTests. Input comes as window messages, never through the
/// real mouse and keyboard.
/// </summary>
public class LiveTests(Xunit.Abstractions.ITestOutputHelper output)
{
    [DllImport("user32.dll", EntryPoint = "PostMessageW")]
    private static extern bool PostMessage(nint window, int message, nint w, nint l);

    private static bool Hidden => Environment.GetEnvironmentVariable("BN_HIDDEN_DESKTOP") == "1";

    private static (Window Window, PageView View) Show(string docx, double width = 1200, double height = 900)
    {
        var p = OfficePackage.Open(File.ReadAllBytes(docx));
        var v = new PageView(new DocumentEditor(WordReader.Read(p), p), new WordViewServices { Labels = WordViewLabels.InPolish });
        var w = new Window { Content = v, Width = width, Height = height, Resources = TestTheme.Daylight(), ShowInTaskbar = false, WindowStartupLocation = WindowStartupLocation.Manual, Left = 0, Top = 0 };
        w.Show();
        w.Activate();
        v.FocusDocument();
        return (w, v);
    }

    private static void Settle(PageView v)
    {
        var done = v.WhenLaidOut();
        while (!done.IsCompleted) ViewHarness.Pump();
        ViewHarness.Pump();
    }

    [Fact]
    public void Keyboard_mouse_and_focus_in_a_window()
    {
        if (!Hidden || ViewHarness.Corpus() is not { } corpus) return;
        ViewHarness.Run(() =>
        {
            var (w, v) = Show(Path.Combine(corpus, "01-letter.docx"));
            Settle(v);
            var hwnd = new WindowInteropHelper(w).Handle;
            Assert.True(v.Surface.IsKeyboardFocused, "the page has the keyboard");
            Assert.True(v.Surface.Caret.Opacity > 0);

            // letters arrive as WM_CHAR, also those typed with AltGr
            var start = v.Editor.Caret;
            foreach (var c in "ąB") PostMessage(hwnd, 0x0102, c, 1);
            Pump();
            Assert.StartsWith("ąB", v.Editor.Document.ParagraphAt(start).Text);
            Down(hwnd, 0x25); // left
            Down(hwnd, 0x08); // backspace
            Pump();
            Assert.StartsWith("B", v.Editor.Document.ParagraphAt(start).Text);
            Down(hwnd, 0x2E); // delete
            Pump();

            // a click into the fifth line
            var line = v.Shown!.Pages[0].Lines.Where(l => l.End > l.Start + 12).ElementAt(1);
            var at = v.Surface.TranslatePoint(v.Surface.ToSurface(0, new Point(line.XOf(line.Start + 8) + 1, line.Top + line.Height / 2)), w);
            Mouse(hwnd, w, at, 0x0201, 1);
            Pump();
            Mouse(hwnd, w, at, 0x0202, 0);
            Pump();
            output.WriteLine($"click: {v.Editor.Caret} in {line.Paragraph.Path}, line from {line.Start}");
            Assert.Equal(line.Paragraph.Path, v.Editor.Caret.Path);
            Assert.InRange(v.Editor.Caret.Offset, line.Start + 7, line.Start + 9);

            // the equation editor takes the keyboard and gives it back
            v.InsertEquation();
            Pump();
            Assert.NotNull(v.MathBox);
            Assert.True(v.MathBox!.IsKeyboardFocused, "the equation has the keyboard");
            foreach (var c in "x/y ") PostMessage(hwnd, 0x0102, c, 1);
            Pump();
            output.WriteLine("equation: " + v.MathBox.Omml);
            Assert.Contains("<m:f>", v.MathBox.Omml);
            Down(hwnd, 0x0D);
            Pump();
            Assert.Null(v.MathBox);
            Assert.True(v.Surface.IsKeyboardFocused, "the page has the keyboard again");

            // menus and forms open over the page and give the keyboard back
            Mouse(hwnd, w, at, 0x0204, 2);
            Mouse(hwnd, w, at, 0x0205, 0);
            Pump();
            Assert.True(v.Menu.Popups.IsOpen, "the context menu is open");
            v.Menu.Popups.CloseAll();
            Pump();
            v.RunCommand("word.link");
            Pump();
            Assert.True(v.Menu.Popups.IsOpen, "the form is open");
            v.Menu.Popups.CloseAll();
            Pump();
            Assert.True(v.Surface.IsKeyboardFocused, "the page has the keyboard after a form");

            // a style tried out with the arrow keys is gone after Esc
            v.RunCommand("word.styles.pane");
            Pump();
            Down(hwnd, 0x28);
            Down(hwnd, 0x28);
            Pump();
            Assert.True(v.IsPreviewing, "the style shows on the page");
            Down(hwnd, 0x1B);
            Pump();
            Assert.False(v.IsPreviewing);
            Assert.Same(v.Editor.Document, v.Shown!.Document);

            // the find bar has its own field; Esc goes back
            v.RunCommand("word.find");
            Pump();
            Assert.False(v.Surface.IsKeyboardFocused);
            foreach (var c in "an") PostMessage(hwnd, 0x0102, c, 1);
            Pump();
            Assert.Equal("an", v.Finder!.Pattern);
            Down(hwnd, 0x1B);
            Pump();
            Assert.Null(v.Finder);
            Assert.True(v.Surface.IsKeyboardFocused);

            // a text box is written in place
            v.RunCommand("word.textbox");
            Pump();
            Pump();
            Assert.True(v.InBox, "the caret is in the new text box");
            Assert.True(v.Surface.IsKeyboardFocused, "the page keeps the keyboard");
            foreach (var c in "pole") PostMessage(hwnd, 0x0102, c, 1);
            Pump();
            Assert.Equal("pole", v.Editor.Document.ParagraphAt(v.Editor.Caret).Text);
            Down(hwnd, 0x1B); // Esc: the box itself
            Pump();
            Assert.False(v.InBox);
            Assert.NotNull(v.SelectedObject);
            Down(hwnd, 0x71); // F2: into the text again
            Pump();
            foreach (var c in " A") PostMessage(hwnd, 0x0102, c, 1);
            Pump();
            Assert.Equal("pole A", v.Editor.Document.ParagraphAt(v.Editor.Caret).Text);
            Down(hwnd, 0x1B);
            Down(hwnd, 0x1B);
            Pump();
            Assert.False(v.InBox);
            Assert.Null(v.SelectedObject);
            Assert.True(v.Surface.IsKeyboardFocused);

            // a comment
            v.Editor.Select(start);
            v.RunCommand("word.comment.new");
            Pump();
            foreach (var c in "uwaga") PostMessage(hwnd, 0x0102, c, 1);
            Pump();
            Down(hwnd, 0x0D);
            Pump();
            Assert.Single(v.Editor.Document.Comments);

            // the caret stops blinking by itself: nothing runs in a document nobody types in
            v.Dispose();
            Assert.False(v.Surface.Caret.IsBlinking);
            w.Close();
        });
    }

    private static void Pump()
    {
        for (var i = 0; i < 4; i++)
        {
            Thread.Sleep(15);
            ViewHarness.Pump();
        }
    }

    private static void Down(nint hwnd, int key)
    {
        PostMessage(hwnd, 0x0100, key, 1);
        PostMessage(hwnd, 0x0101, key, unchecked((nint)0xC0000001));
    }

    private static void Mouse(nint hwnd, Window w, Point at, int message, int buttons)
    {
        var t = ((HwndSource)PresentationSource.FromVisual(w)).CompositionTarget!.TransformToDevice.Transform(at);
        nint place = (int)t.Y << 16 | (int)t.X;
        PostMessage(hwnd, 0x0200, buttons, place);
        PostMessage(hwnd, message, buttons, place);
    }

    [Fact]
    public void Text_boxes_are_written_in_with_real_keys_and_clicks()
    {
        if (!Hidden) return;
        ViewHarness.Run(() =>
        {
            var p = Word.Samples.Boxes();
            var v = new PageView(new DocumentEditor(WordReader.Read(p), p), new WordViewServices { Labels = WordViewLabels.InPolish });
            var w = new Window { Content = v, Width = 1100, Height = 1000, Resources = TestTheme.Daylight(), ShowInTaskbar = false, WindowStartupLocation = WindowStartupLocation.Manual, Left = 0, Top = 0 };
            w.Show();
            w.Activate();
            v.FocusDocument();
            Settle(v);
            var hwnd = new WindowInteropHelper(w).Handle;
            string Text() => string.Join('|', v.Editor.Document.Paragraphs(v.Editor.Caret.Story).Select(static x => x.Paragraph.Text));

            void Click(Point surface)
            {
                var at = v.Surface.TranslatePoint(surface, w);
                Mouse(hwnd, w, at, 0x0201, 1);
                Pump();
                Mouse(hwnd, w, at, 0x0202, 0);
                Pump();
            }

            foreach (var name in new[] { "Pole pierwsze", "Obrócone pole", "Pionowy tekst" })
            {
                var box = v.Shown!.Pages[0].Boxes.First(b => b.Text.Lines[0].ToString() == name);
                var line = box.Text.Lines[0];
                var middle = new Point(line.XOf(4) + 0.3, line.Top + line.Height / 2);
                Click(v.Surface.ToSurface(0, line.Paragraph.Map is { } m ? m.Transform(middle) : middle));
                Assert.Equal((box.Story, 4), (v.Editor.Caret.Story, v.Editor.Caret.Offset));
                Assert.True(v.Surface.IsKeyboardFocused && v.Surface.Caret.Opacity > 0, "the caret blinks in the box");
                foreach (var c in "ąŻ") PostMessage(hwnd, 0x0102, c, 1);
                Pump();
                Assert.Equal(name.Insert(4, "ąŻ"), Text());
                Down(hwnd, 0x0D); // Enter
                Pump();
                Assert.Equal(name[..4] + "ąŻ|" + name[4..], Text());
                Down(hwnd, 0x08); // Backspace joins them again
                Down(hwnd, 0x25); // left
                Down(hwnd, 0x2E); // Delete
                Pump();
                Assert.Equal(name.Insert(4, "ą"), Text());
                Down(hwnd, 0x1B); // Esc: the box
                Pump();
                Assert.Equal(box.Host, v.SelectedObject!.Value.At);
                Down(hwnd, 0x71); // F2: the text, at its end
                Pump();
                Assert.Equal(name.Length + 1, v.Editor.Caret.Offset);
                Down(hwnd, 0x1B);
                Down(hwnd, 0x09); // Tab: the next box
                Pump();
                Assert.NotEqual(box.Host, v.SelectedObject!.Value.At);
                foreach (var c in "x") PostMessage(hwnd, 0x0102, c, 1); // letters go into it
                Pump();
                Assert.True(v.InBox);
                Assert.EndsWith("x", Text());
                v.Editor.Undo();
                Pump();
            }
            v.Dispose();
            w.Close();
        });
    }

    [Fact]
    public void Speed_and_memory()
    {
        if (!Hidden || ViewHarness.Corpus() is not { } corpus) return;
        ViewHarness.Run(() =>
        {
            var file = Path.Combine(corpus, "18-long.docx");
            // once for nothing: compiling and font files are the start of the program, not of a document
            var (w0, v0) = Show(Path.Combine(corpus, "01-letter.docx"));
            Settle(v0);
            w0.Close();
            v0.Dispose();
            for (var round = 0; round < 3; round++)
            {
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                using var me = Process.GetCurrentProcess();
                long managed = GC.GetTotalMemory(true), before = me.PrivateMemorySize64;
                var t = Stopwatch.StartNew();
                var (w, v) = Show(file);
                while (v.Surface.ShownPages == 0) ViewHarness.Pump(DispatcherPriority.Render);
                ViewHarness.Pump(DispatcherPriority.Loaded);
                var first = t.Elapsed.TotalMilliseconds;
                Settle(v);
                var all = t.Elapsed.TotalMilliseconds;
                var pages = v.Status.Pages;

                // typing in the first third, where most pages lie behind the caret
                var at = v.Shown!.Pages[pages / 3].Paragraphs.First(p => p.Paragraph.Text.Length > 200 && p.HasStart);
                v.GoTo(at.At(100));
                Settle(v);
                var keys = new List<double>();
                for (var i = 0; i < 60; i++)
                {
                    t.Restart();
                    v.Type(i % 6 == 5 ? " " : "a");
                    var shown = ReferenceEquals(v.Shown!.Document, v.Editor.Document);
                    v.UpdateLayout();
                    keys.Add(shown ? t.Elapsed.TotalMilliseconds : 999);
                    ViewHarness.Pump(DispatcherPriority.Background);
                }
                var enter = new List<double>();
                for (var i = 0; i < 12; i++)
                {
                    t.Restart();
                    v.HandleKey(Key.Enter, ModifierKeys.None);
                    var shown = ReferenceEquals(v.Shown!.Document, v.Editor.Document);
                    enter.Add(shown ? t.Elapsed.TotalMilliseconds : 999);
                    Settle(v);
                }
                // scrolling through everything, a third of a page per frame
                var frames = new List<double>();
                for (var y = 0.0; y < v.Surface.MaxY; y += 320)
                {
                    t.Restart();
                    v.Surface.MoveTo(0, y);
                    frames.Add(t.Elapsed.TotalMilliseconds);
                    if (frames.Count % 20 == 0) ViewHarness.Pump(DispatcherPriority.Render);
                }
                GC.Collect();
                GC.WaitForPendingFinalizers();
                me.Refresh();
                output.WriteLine($"{pages} pages: first page {first:0} ms, all {all:0} ms; key {Of(keys)}; Enter {Of(enter)}; scroll frame {Of(frames)}; managed +{(GC.GetTotalMemory(true) - managed) / 1048576.0:0.0} MB, private +{(me.PrivateMemorySize64 - before) / 1048576.0:0} MB; pages holding drawings {v.Surface.ShownPages}");
                v.ReleaseHeavyContent();
                output.WriteLine($"released: managed +{(GC.GetTotalMemory(true) - managed) / 1048576.0:0.0} MB");
                w.Close();
                v.Dispose();
            }
        });

        static string Of(List<double> ms)
        {
            ms.Sort();
            return $"median {ms[ms.Count / 2]:0.0} / 95 % {ms[(int)(ms.Count * 0.95)]:0.0} / max {ms[^1]:0.0} ms";
        }
    }

    [Fact]
    public void A_closed_view_is_let_go()
    {
        if (ViewHarness.Corpus() is not { } corpus) return;
        ViewHarness.Run(() =>
        {
            var list = new List<WeakReference>();
            void Open()
            {
                var h = ViewHarness.Open(Path.Combine(corpus, "10-comments.docx"));
                h.View.OpenFind(true);
                h.View.Options = h.View.Options with { Navigation = true, Marks = true };
                h.Settle();
                h.View.InsertPictures([(ObjectTests.Picture(60, 40), "")]);
                h.Settle();
                list.Add(new WeakReference(h.View));
                list.Add(new WeakReference(h.View.Shown));
                h.Dispose();
            }
            Open();
            Open();
            ViewHarness.Pump();
            // background work that was under way ends within moments
            for (var i = 0; i < 400 && list.Exists(static r => r.IsAlive); i++)
            {
                Thread.Sleep(50);
                GC.Collect();
                GC.WaitForPendingFinalizers();
                ViewHarness.Pump();
            }
            Assert.All(list, r => Assert.False(r.IsAlive));
        });
    }
}
