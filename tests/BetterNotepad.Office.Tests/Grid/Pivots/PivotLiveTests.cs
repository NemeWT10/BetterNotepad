using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.Pivoting;
using Xunit.Abstractions;

namespace BetterNotepad.Office.Tests.Grid.Pivots;

/// <summary>
/// Reports in a real window with keyboard, mouse and focus, and how fast large ones are. Only on a desktop nobody sees:
/// BN_HIDDEN_DESKTOP=1 HiddenDesktopRunner -- dotnet test … --filter PivotLiveTests. Input comes as window messages, never through the
/// real mouse and keyboard.
/// </summary>
public sealed class PivotLiveTests(ITestOutputHelper output)
{
    [DllImport("user32.dll", EntryPoint = "PostMessageW")]
    private static extern bool PostMessage(nint window, int message, nint w, nint l);

    [DllImport("user32.dll")]
    private static extern bool GetKeyboardState(byte[] keys);

    [DllImport("user32.dll")]
    private static extern bool SetKeyboardState(byte[] keys);

    private static bool Hidden => Environment.GetEnvironmentVariable("BN_HIDDEN_DESKTOP") == "1";

    private sealed class Live : IDisposable
    {
        private readonly Window _window;
        private readonly nint _handle;

        public Live(PivotHarness h)
        {
            H = h;
            _window = new Window { Content = h.Sheet, Width = 1280, Height = 860, Resources = PivotSales.Theme("Daylight"), ShowInTaskbar = false, WindowStartupLocation = WindowStartupLocation.Manual, Left = 0, Top = 0 };
            _window.Show();
            _window.Activate();
            h.Sheet.Focus();
            _handle = new WindowInteropHelper(_window).Handle;
            Pump(10);
        }

        public PivotHarness H { get; }

        /// <summary>How far a test came, for one that does not end.</summary>
        public static void Log(string what, [System.Runtime.CompilerServices.CallerLineNumber] int line = 0)
        {
            Directory.CreateDirectory(GridHarness.Output);
            File.AppendAllText(Path.Combine(GridHarness.Output, "live.log"), $"{DateTime.Now:HH:mm:ss.fff} {line} {what}\n");
        }

        public static void Pump(int rounds = 4)
        {
            Log("Pump");
            for (var i = 0; i < rounds; i++)
            {
                Thread.Sleep(15);
                GridHarness.Pump();
            }
        }

        private static nint WindowOf(Visual v, nint fallback) => PresentationSource.FromVisual(v) is HwndSource s ? s.Handle : fallback;

        public void Type(string text)
        {
            Log("Type");
            var to = Keyboard.FocusedElement is Visual v ? WindowOf(v, _handle) : _handle;
            foreach (var c in text) PostMessage(to, 0x0102, c, 1);
            Pump();
        }

        public void Key(int key, int held = 0)
        {
            Log("Key");
            var to = Keyboard.FocusedElement is Visual v ? WindowOf(v, _handle) : _handle;
            var keys = new byte[256];
            GetKeyboardState(keys);
            if (held != 0) keys[held] = 0x80;
            SetKeyboardState(keys);
            var system = held == 0x12; // Alt
            PostMessage(to, system ? 0x0104 : 0x0100, key, system ? 0x20000001 : 1);
            PostMessage(to, system ? 0x0105 : 0x0101, key, unchecked((nint)0xC0000001));
            Pump();
            if (held == 0) return;
            keys[held] = 0;
            SetKeyboardState(keys);
        }

        public void Mouse(FrameworkElement el, Point at, int message, bool down)
        {
            var source = (HwndSource)PresentationSource.FromVisual(el);
            var t = source.CompositionTarget!.TransformToDevice.Transform(el.TranslatePoint(at, (UIElement)source.RootVisual));
            nint place = (int)t.Y << 16 | (int)t.X & 0xFFFF;
            var keys = new byte[256];
            GetKeyboardState(keys);
            keys[1] = (byte)(down ? 0x80 : 0);
            SetKeyboardState(keys);
            PostMessage(source.Handle, 0x0200, down ? 1 : 0, place);
            if (message != 0x0200) PostMessage(source.Handle, message, down ? 1 : 0, place);
        }

        public void Click(FrameworkElement el, Point at)
        {
            Log("Click");
            Mouse(el, at, 0x0201, true);
            Pump();
            Mouse(el, at, 0x0202, false);
            Pump();
        }

        public void Drag(FrameworkElement el, Point from, Point to)
        {
            Log("Drag");
            Mouse(el, from, 0x0201, true);
            Pump();
            for (var i = 1; i <= 6; i++)
            {
                Mouse(el, from + (to - from) * i / 6, 0x0200, true);
                Pump(1);
            }
            Mouse(el, to, 0x0202, false);
            Pump();
        }

        public void Dispose()
        {
            _window.Content = null;
            _window.Close();
        }
    }

    private static FrameworkElement Container(ListBox list, int index) => (FrameworkElement)list.ItemContainerGenerator.ContainerFromIndex(index);

    [Fact]
    public void ThePaneWithMouseAndKeyboard()
    {
        if (!Hidden) return;
        GridHarness.OnUi(() =>
        {
            using var h = new PivotHarness(arrange: PivotHarness.Usual);
            h.AtValue();
            using var l = new Live(h);
            var pane = h.Sheet.Pane!;

            // a click on a check mark
            var row = Container(pane.FieldList, PivotSales.Pieces);
            l.Click(row, new Point(24, row.ActualHeight / 2));
            Assert.Equal(2, h.Table.ValueFields.Count);

            // a field dragged from the list into a box: no check mark changes on the way
            row = Container(pane.FieldList, PivotSales.Seller);
            var page = pane.Area(PivotAxis.Page).List;
            l.Drag(pane, row.TranslatePoint(new Point(60, 12), pane), page.TranslatePoint(new Point(40, 20), pane));
            Assert.Equal(["Sprzedawca"], pane.NamesIn(PivotAxis.Page));
            // out of the box again
            var chip = Container(page, 0);
            l.Drag(pane, chip.TranslatePoint(new Point(30, 10), pane), new Point(120, 200));
            Assert.Empty(pane.NamesIn(PivotAxis.Page));

            // a plain click on a field in a box opens its menu
            chip = Container(pane.Area(PivotAxis.Row).List, 0);
            l.Click(chip, new Point(30, 10));
            Assert.Contains(PresentationSource.CurrentSources.OfType<HwndSource>(), static s => s.RootVisual is FrameworkElement { Parent: System.Windows.Controls.Primitives.Popup });
            l.Key(0x1B);

            // the keyboard: F6 in, down, space, F6 out
            h.Sheet.Focus();
            l.Key(0x75);
            Assert.True(pane.IsKeyboardFocusWithin, "F6 goes into the pane");
            var before = pane.FieldList.SelectedIndex;
            l.Key(0x28);
            Assert.Equal(before + 1, pane.FieldList.SelectedIndex);
            var field = pane.Rows[pane.FieldList.SelectedIndex];
            var was = field.IsChecked;
            l.Key(0x20);
            Assert.Equal(!was, pane.Rows[pane.FieldList.SelectedIndex].IsChecked);
            Assert.True(pane.FieldList.IsKeyboardFocusWithin, "the keyboard stays on the field");
            l.Key(0x20);
            l.Key(0x75);
            Assert.True(h.Sheet.IsKeyboardFocused, "F6 goes back to the sheet");
        });
    }

    [Fact]
    public void TheFilterListWithMouseAndKeyboard()
    {
        if (!Hidden) return;
        GridHarness.OnUi(() =>
        {
            using var h = new PivotHarness(arrange: PivotHarness.Usual);
            h.AtValue();
            using var l = new Live(h);
            var cell = h.Find(static c => c is { HasFilterButton: true, Axis: PivotAxis.Row });
            var button = h.Sheet.Surface.ToDips(CellMarks.FilterButtonRect(h.Pixels(cell), h.Sheet.Surface.Scale));
            l.Click(h.Sheet.Surface, PivotHarness.Middle(button));
            var popup = h.Sheet.PivotFilterWindow!;
            Assert.True(popup.Window.IsOpen);
            Assert.True(Keyboard.FocusedElement is TextBox, "the search field has the keyboard");
            l.Type("Ws");
            Assert.Equal(["Wschód"], popup.Shown.Select(static e => e.Text));
            l.Key(0x0D);
            Assert.Null(h.Sheet.PivotFilterWindow);
            Assert.True(h.Table.IsFiltered(PivotSales.Region));
            Assert.True(h.Sheet.IsKeyboardFocused, "the sheet has the keyboard again");
            // typing a label
            h.AtItem(PivotSales.Region, "Wschód");
            l.Type("Dal");
            l.Key(0x0D);
            Assert.Equal("Dal", h.Table.ItemText(PivotSales.Region, h.Table.Fields[PivotSales.Region].Items.First(static i => i.Caption is not null).Item));
        });
    }

    /// <summary>Popups as they really open, over the sheet: their own visual trees drawn into files.</summary>
    [Theory, InlineData("Daylight", true), InlineData("Aurora", true), InlineData("Graphite", false)]
    public void PopupsAsPictures(string theme, bool polish)
    {
        if (!Hidden) return;
        GridHarness.OnUi(() =>
        {
            using var h = new PivotHarness(arrange: PivotHarness.Usual, polish: polish, theme: theme);
            h.AtValue();
            using var l = new Live(h);
            void Save(string name)
            {
                Live.Pump(20);
                foreach (var (s, i) in PresentationSource.CurrentSources.OfType<HwndSource>().Where(static s => s.RootVisual is FrameworkElement { Parent: System.Windows.Controls.Primitives.Popup, ActualWidth: > 30 }).Select(static (s, i) => (s, i)))
                {
                    var root = (FrameworkElement)s.RootVisual;
                    var b = new System.Windows.Media.Imaging.RenderTargetBitmap((int)(root.ActualWidth * 1.5), (int)(root.ActualHeight * 1.5), 144, 144, PixelFormats.Pbgra32);
                    b.Render(root);
                    GridHarness.Save(b, $"pivot-live-{name}{(i > 0 ? "-" + i : "")}-{theme}");
                }
            }
            h.Sheet.OpenPivotFilter([PivotSales.Region, PivotSales.City], h.Sheet, new Rect(100, 100, 10, 10));
            Save("filter");
            h.Sheet.PivotFilterWindow!.Close();
            h.Sheet.OpenPivotValue(0, 1, PivotShowAs.PercentOf);
            Save("value");
            l.Key(0x1B);
            h.Sheet.ShowSheet(h.Data);
            h.Sheet.Selection!.Select(new CellRef(3, 3));
            h.Run("sheet.pivot.recommended");
            Save("recommended");
            l.Key(0x1B);
        });
    }

    /// <summary>100,000 rows of source, a report of some thousand lines: changing, scrolling and opening lists.</summary>
    [Fact]
    public void LargeReportsAnswerAtOnce()
    {
        if (!Hidden) return;
        GridHarness.OnUi(() =>
        {
            using var h = new PivotHarness(100_000, static t => t.Place(PivotSales.Date, PivotAxis.Row).Place(PivotSales.City, PivotAxis.Row).Place(PivotSales.Seller, PivotAxis.Row).Place(PivotSales.Product, PivotAxis.Column).AddValue(PivotSales.Amount));
            Live.Log("made");
            h.AtValue();
            Live.Log("selected");
            using var l = new Live(h);
            Live.Log("window");
            output.WriteLine($"{h.Lines.Rows.Count} lines");
            double Time(Action act)
            {
                var w = Stopwatch.StartNew();
                Live.Log("begin");
                act();
                Live.Log("drawing");
                Dispatcher.CurrentDispatcher.Invoke(static () => { }, DispatcherPriority.Loaded);
                return w.Elapsed.TotalMilliseconds;
            }
            var steps = Enumerable.Range(0, 60).Select(_ => Time(() => h.Sheet.ScrollBy(h.Sheet.Surface.Layout.MainRows, -120, sideways: false))).Order().ToArray();
            output.WriteLine($"scrolling, a notch: median {steps[30]:0.0} ms, 95 % {steps[56]:0.0} ms");
            Live.Pump();
            output.WriteLine($"stepping the selection: {Time(() => h.Sheet.Selection!.Select(new CellRef(h.Lines.Body.Top + 40, h.Lines.Body.Left)))} ms");
            output.WriteLine($"context menu: {Time(() => h.Sheet.PivotMenu())} ms");
            output.WriteLine($"filter list of a field: {Time(() => h.Sheet.OpenPivotFilter([PivotSales.Date], h.Sheet, default))} ms");
            h.Sheet.PivotFilterWindow?.Close();
            output.WriteLine($"another field: {Time(() => h.Sheet.Pane!.Change(static t => t.Tick(PivotSales.Pieces, true)))} ms");
            output.WriteLine($"folding all: {Time(() => h.Sheet.ChangePivot(static t => t.ExpandAll(PivotSales.Date, false)))} ms");
            output.WriteLine($"refresh: {Time(h.Sheet.RefreshPivot)} ms");
            Assert.InRange(steps[56], 0, 60);
        });
    }
}
