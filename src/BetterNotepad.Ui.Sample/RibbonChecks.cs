using System.Diagnostics;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Automation.Provider;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;

namespace BetterNotepad.Ui.Sample;

/// <summary>What needs a real window ("ribbon-check", "ribbon-perf"): keys, focus, popups, typing in fields, letting go of the window, speed and doing nothing while idle.</summary>
internal static class RibbonChecks
{
    [ModuleInitializer]
    internal static void Register() => Program.Extra.Add(static async only =>
    {
        if (only == "ribbon-check") await Check();
        if (only == "ribbon-check-slides") await EveryPopup(SlidesRibbon.Definition);
        if (only == "ribbon-perf") await Speed("word", WordRibbon.Definition);
        if (only == "ribbon-perf-slides") await Speed("slides", SlidesRibbon.Definition);
    });

    private sealed class Document : TextBox
    {
        public Document() => AcceptsReturn = true;
    }

    private static async Task Idle() => await Application.Current.Dispatcher.InvokeAsync(static () => { }, DispatcherPriority.ContextIdle);

    private static void Press(Window w, Key key)
    {
        foreach (var down in new[] { true, false })
        {
            var source = PresentationSource.FromVisual(w)!;
            InputManager.Current.ProcessInput(new KeyEventArgs(Keyboard.PrimaryDevice, source, Environment.TickCount, key) { RoutedEvent = down ? Keyboard.PreviewKeyDownEvent : Keyboard.PreviewKeyUpEvent });
        }
    }

    private static (Window Window, RibbonView Ribbon, RibbonDemo Demo, Document Doc) Open(RibbonDefinition definition, double width = 1500)
    {
        var labels = RibbonDemo.LabelsOf("en");
        var demo = new RibbonDemo(labels);
        var ribbon = new RibbonView(definition, demo, labels);
        TextOptions.SetTextFormattingMode(ribbon, TextFormattingMode.Display);
        var doc = new Document { Text = "document" };
        var dock = new DockPanel();
        DockPanel.SetDock(ribbon, Dock.Top);
        dock.Children.Add(ribbon);
        dock.Children.Add(doc);
        return (Program.Host(dock, width, 600), ribbon, demo, doc);
    }

    private static IItemView Item(RibbonView r, string id) => r.Body!.Items.First(i => i.Item.Id == id);

    private static async Task Check()
    {
        AppTheme.Use("aurora");
        OfficeMotion.Enabled = static () => false;
        var (w, r, demo, doc) = Open(WordRibbon.Definition);
        await Idle();
        doc.Focus();
        await Idle();
        Program.Check(doc.IsKeyboardFocused, "the document has the keyboard");

        // buttons leave the keyboard in the document
        ((PressElement)Item(r, "word.italic")).Activate();
        await Idle();
        Program.Check(demo.Ran is [("word.italic", null)] && doc.IsKeyboardFocused, "a button runs its command, the keyboard stays in the document");
        Program.Check(UIElementAutomationPeer.CreatePeerForElement((UIElement)Item(r, "word.italic")).GetPattern(PatternInterface.Toggle) is IToggleProvider { ToggleState: System.Windows.Automation.ToggleState.On }, "after the command the button is on, and a screen reader is told so");

        // Alt, letters, Esc
        Press(w, Key.LeftAlt);
        await Idle();
        // the state of Ctrl and Shift is that of the real keyboard: somebody typing on this computer can get in the way
        Program.Check(r.ShownTips is { Count: > 0 } && r.IsKeyboardFocusWithin, $"Alt shows the key tips (modifiers held: {Keyboard.Modifiers}, window active: {w.IsActive})");
        if (r.ShownTips is null) r.ShowKeyTips();
        demo.Ran.Clear();
        var insert = r.ShownTips!.First(static t => t.El is TabHeader { Tab.Id: "word.tab.insert" }).Text;
        foreach (var c in insert) Press(w, Key.A + (c - 'A'));
        await Idle();
        Program.Check(r.SelectedTab == "word.tab.insert" && r.ShownTips is { } body && body.All(static t => t.El is not TabHeader), "the letter of a tab opens it and shows the tips of its tools");
        var link = r.ShownTips!.First(static t => t.El is ButtonView { Item.Id: "word.link" }).Text;
        foreach (var c in link) Press(w, char.IsAsciiDigit(c) ? Key.D0 + (c - '0') : Key.A + (c - 'A'));
        await Idle();
        Program.Check(demo.Ran is [("word.link", null)] && doc.IsKeyboardFocused && r.ShownTips is null && doc.Text == "document", "the letters of a tool run it, nothing is typed into the document, the keyboard is back there");
        Press(w, Key.LeftAlt);
        await Idle();
        Press(w, Key.Escape);
        await Idle();
        Program.Check(r.ShownTips is null && doc.IsKeyboardFocused, "Esc leaves the key tips");
        Press(w, Key.LeftAlt);
        Press(w, Key.LeftAlt);
        await Idle();
        Program.Check(r.ShownTips is null && doc.IsKeyboardFocused, "a second Alt leaves them too");

        // arrows
        Press(w, Key.LeftAlt);
        Press(w, Key.Down);
        await Idle();
        Program.Check(r.Body!.IsKeyboardFocusWithin, "Down goes from the tabs into the tools");
        var first = Keyboard.FocusedElement;
        Press(w, Key.Right);
        Program.Check(!ReferenceEquals(first, Keyboard.FocusedElement) && r.Body.IsKeyboardFocusWithin, "Right goes to the next tool");
        Press(w, Key.Up);
        Program.Check(Keyboard.FocusedElement is TabHeader, "Up goes back to the tabs");
        Press(w, Key.Escape);
        await Idle();
        Program.Check(doc.IsKeyboardFocused, "Esc goes back to the document");

        // popups
        r.SelectedTab = "word.tab.home";
        await Idle();
        var color = (PressElement)Item(r, "word.font.color");
        color.Activate(1);
        await Idle();
        Program.Check(r.Host.Popups.Depth == 1 && color.IsOpen && !doc.IsKeyboardFocused, "the arrow of a color button opens the palette and gives it the keyboard");
        Press(w, Key.Escape);
        await Idle();
        Program.Check(!r.Host.Popups.IsOpen && !color.IsOpen && doc.IsKeyboardFocused, "Esc closes it, the keyboard is back in the document");
        color.Activate(1);
        await Idle();
        doc.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, Environment.TickCount, MouseButton.Left) { RoutedEvent = Mouse.PreviewMouseDownEvent });
        await Idle();
        Program.Check(!r.Host.Popups.IsOpen, "a click into the document closes it");
        demo.Ran.Clear();
        color.Activate(1);
        await Idle();
        Press(w, Key.Down);
        Press(w, Key.Right);
        Press(w, Key.Enter);
        await Idle();
        Program.Check(demo.Ran is [("word.font.color", RibbonColor { ThemeSlot: "dk1" })] && !r.Host.Popups.IsOpen && doc.IsKeyboardFocused, "arrows and Enter pick a theme color: " + string.Join(", ", demo.Ran));
        demo.Ran.Clear();
        color.Activate(0);
        await Idle();
        Program.Check(demo.Ran is [("word.font.color", RibbonColor { ThemeSlot: "dk1" })], "the button applies the color picked last");
        ((PressElement)Item(r, "word.underline")).Activate(1);
        await Idle();
        Press(w, Key.Up);
        Press(w, Key.Right);
        await Idle();
        Program.Check(r.Host.Popups.Depth == 2, "Right opens a submenu");
        Press(w, Key.Escape);
        await Idle();
        Program.Check(r.Host.Popups.Depth == 1 && Keyboard.FocusedElement is MenuRow, "Esc closes only the submenu, its row has the keyboard");
        r.Host.Popups.CloseAll();
        await Idle();

        // fields
        demo.Ran.Clear();
        var size = (FieldView)Item(r, "word.font.size");
        size.Edit();
        await Idle();
        var box = (TextBox)Keyboard.FocusedElement;
        box.Text = "13,5";
        Press(w, Key.Enter);
        await Idle();
        Program.Check(demo.Ran is [("word.font.size", 13.5)] && doc.IsKeyboardFocused && size.Shown == "13.5", "a typed size runs the command, the field shows it: " + size.Shown);
        size.Edit();
        await Idle();
        ((TextBox)Keyboard.FocusedElement).Text = "big";
        Press(w, Key.Enter);
        await Idle();
        Program.Check(demo.Ran.Count == 1 && size.Shown == "13.5" && doc.IsKeyboardFocused, "nonsense is not passed on");
        size.Edit();
        await Idle();
        ((TextBox)Keyboard.FocusedElement).Text = "40";
        Press(w, Key.Escape);
        await Idle();
        Program.Check(demo.Ran.Count == 1 && size.Shown == "13.5" && doc.IsKeyboardFocused && !r.Host.Popups.IsOpen, "Esc puts the old value back");
        FontCatalog.Source = static () => ["Arial", "Calibri", "Cambria", "Consolas", "Georgia"];
        await FontCatalog.All();
        demo.Ran.Clear();
        var font = (FieldView)Item(r, "word.font");
        font.Edit();
        await Idle();
        box = (TextBox)Keyboard.FocusedElement;
        box.SelectAll();
        foreach (var c in "Geo") InputManager.Current.ProcessInput(new TextCompositionEventArgs(Keyboard.PrimaryDevice, new TextComposition(InputManager.Current, box, c.ToString())) { RoutedEvent = TextCompositionManager.TextInputEvent });
        await Idle();
        Program.Check(box.Text == "Georgia" && box.SelectedText == "rgia" && r.Host.Popups.IsOpen, "typing a font name completes it and opens the list: " + box.Text);
        Press(w, Key.Enter);
        await Idle();
        Program.Check(demo.Ran is [("word.font", "Georgia")] && !r.Host.Popups.IsOpen && doc.IsKeyboardFocused, "Enter takes it: " + string.Join(", ", demo.Ran));
        // an equation piece arrives as the gallery's item
        r.SetContexts(["equation"], open: "equation");
        await Idle();
        demo.Ran.Clear();
        ((PressElement)Item(r, "word.equation.fraction")).Activate(1);
        await Idle();
        Press(w, Key.Right);
        Press(w, Key.Enter);
        await Idle();
        Program.Check(demo.Ran is [("word.equation.piece", BetterNotepad.Office.Equations.MathGalleryItem { Key: "math.frac.skewed" })] && doc.IsKeyboardFocused, "an equation piece is picked with the arrows: " + string.Join(", ", demo.Ran));
        r.SetContexts([]);
        r.SelectedTab = "word.tab.layout";
        await Idle();
        demo.Ran.Clear();
        var after = (FieldView)Item(r, "word.space.after");
        after.Edit();
        await Idle();
        Press(w, Key.Up);
        await Idle();
        Program.Check(demo.Ran is [("word.space.after", 12.0)] && ((TextBox)Keyboard.FocusedElement).Text == "12 pt", "Up in a number field goes to the next step and stays in the field");
        Press(w, Key.Escape);
        await Idle();

        // one pass however often it is asked for
        var counting = new Counting(demo);
        var (w2, r2, _, _) = OpenWith(counting);
        await Idle();
        counting.Asked = 0;
        for (var i = 0; i < 500; i++) r2.Refresh();
        Program.Check(counting.Asked == 0, "Refresh itself asks nothing");
        await Idle();
        var once = counting.Asked;
        Program.Check(once is > 20 and < 120, $"500 refreshes become one pass ({once} questions)");
        await Task.Delay(400);
        Program.Check(counting.Asked == once, "nothing is asked while idle");
        w2.Close();

        // collapsed: tools over the document, gone after a command
        r.IsCollapsed = true;
        await Idle();
        var height = doc.ActualHeight;
        r.TabPressed(r.Definition.Tabs[0]);
        await Idle();
        Program.Check(r.Body is not null && doc.ActualHeight == height, "collapsed, the tools open over the document");
        ((PressElement)Item(r, "word.bold")).Activate();
        await Idle();
        Program.Check(r.Body is null && !r.IsOverlayOpen, "and go after a command");
        r.IsCollapsed = false;

        // theme and language on the fly
        AppTheme.Use("daylight");
        await Idle();
        Program.Check(((SolidColorBrush)Skin.Of(r.Body!).Text).Color == ((SolidColorBrush)Application.Current.FindResource("Brush.Text")).Color, "a theme switch reaches the tools");
        r.Labels = RibbonDemo.LabelsOf("pl");
        await Idle();
        Program.Check(r.Strip.Tabs[0].Label == "Narzędzia główne" && r.Body!.Items.OfType<PressElement>().Any(static p => p.Label == "Pogrubienie"), "a new language too");
        // with animations: everything ends where it would be without them, nothing stays on the clock
        OfficeMotion.Enabled = static () => true;
        r.SelectedTab = "word.tab.home";
        r.SelectedTab = "word.tab.review";
        r.SetContexts(["picture"], open: "picture");
        await Task.Delay(120);
        ((PressElement)Item(r, "word.object.wrap")).Activate(1);
        var frame = r.Host.Popups.FrameAt(0);
        await Task.Delay(600);
        Program.Check(Still(r.Body!) && Still(r.Strip.Tabs[^1]) && ((Grid)frame).Children.Cast<UIElement>().All(Still), "animations end at rest");
        r.Host.Popups.CloseAll();
        r.SetContexts([]);
        OfficeMotion.Enabled = static () => false;
        await Idle();
        w.Close();
        foreach (var id in AppTheme.Ids) Contrast(id);
        AppTheme.Use("aurora");
        await Leaks();
    }

    /// <summary>Every tab with its key tips and every popup of a ribbon, drawn in every theme.</summary>
    private static async Task EveryPopup(RibbonDefinition definition)
    {
        OfficeMotion.Enabled = static () => false;
        RenderOptions.ProcessRenderMode = System.Windows.Interop.RenderMode.SoftwareOnly; // nothing is shown, so there is nothing to wait for
        FontCatalog.Source = static () => ["Arial", "Calibri", "Cambria", "Consolas", "Georgia"];
        foreach (var theme in AppTheme.Ids)
        {
            AppTheme.Use(theme);
            var (w, r, _, _) = Open(definition);
            await Idle();
            var opened = 0;
            foreach (var tab in definition.Tabs)
            {
                r.SetContexts(tab.Context is { } c ? [c] : []);
                r.SelectedTab = tab.Id;
                await Idle();
                r.ShowKeyTips();
                Draw(r);
                Press(w, Key.Escape);
                foreach (var item in r.Body!.Items.Where(static i => i.Item.Popup is not null).ToList())
                {
                    if (item is FieldView field) field.ToggleList();
                    else if (item is GalleryView gallery) gallery.OpenAll();
                    else ((PressElement)item).Activate(1);
                    await Idle();
                    if (r.Host.Popups.Depth != 1) Program.Fail($"{theme}: {item.Item.Id} does not open");
                    else
                    {
                        Draw(r.Host.Popups.FrameAt(0));
                        opened++;
                    }
                    r.Host.Popups.CloseAll();
                    await Idle();
                }
            }
            Program.Check(opened > 40, $"{theme}: {definition.Tabs.Length} tabs and {opened} popups drawn");
            w.Close();
        }

        static void Draw(FrameworkElement el) => new System.Windows.Media.Imaging.RenderTargetBitmap((int)el.ActualWidth, (int)el.ActualHeight, 96, 96, PixelFormats.Pbgra32).Render(el);
    }

    private static bool Still(UIElement el) => el.Opacity == 1 && el.RenderTransform.Value.IsIdentity;

    /// <summary>Every text color of the ribbon on every ground it stands on: at least 4.5 : 1.</summary>
    private static void Contrast(string theme)
    {
        AppTheme.Use(theme);
        var el = new FrameworkElement();
        Skin.Follow(el);
        var s = Skin.Of(el);
        static Color C(Brush b) => Skin.ColorOf(b);
        static Color Over(Color top, Color below) => TextLook.Mix(below, Color.FromRgb(top.R, top.G, top.B), top.A / 255.0);
        Color strip = C(s.Strip), panel = Over(C(s.Panel), C(s.Desk)), page = Over(C(s.Panel), Colors.White);
        var low = new List<string>();
        void Pair(string what, Color ink, Color ground, double atLeast = 4.5)
        {
            var c = TextLook.Contrast(ink, ground);
            if (c < atLeast) low.Add($"{what} {c:0.0}");
        }
        Pair("text on strip", C(s.Text), strip);
        Pair("group and tab names", C(s.Dim), strip);
        Pair("text on hover", C(s.Text), Over(C(s.Hover), strip));
        Pair("accent text on switched on", C(s.AccentText), Over(C(s.AccentSoft), strip));
        Pair("field text", C(s.Text), C(s.Field));
        Pair("panel text", C(s.Text), panel);
        Pair("panel notes", C(s.Dim), panel);
        Pair("panel notes over a white page", C(s.Dim), page);
        Pair("marked cell", C(s.Text), Over(C(s.AccentSoft), panel));
        Pair("error", C(s.Danger), panel);
        Pair("accent lines of icons", C(s.AccentText), strip, 3);
        Program.Check(low.Count == 0, $"contrast in {theme}: {(low.Count == 0 ? "all fine" : string.Join(", ", low))}");
    }

    private static (Window, RibbonView, RibbonDemo?, Document) OpenWith(IRibbonCommands commands)
    {
        var ribbon = new RibbonView(WordRibbon.Definition, commands, RibbonDemo.LabelsOf("en"));
        var doc = new Document();
        var dock = new DockPanel();
        DockPanel.SetDock(ribbon, Dock.Top);
        dock.Children.Add(ribbon);
        dock.Children.Add(doc);
        return (Program.Host(dock, 1500, 500), ribbon, null, doc);
    }

    private sealed class Counting(IRibbonCommands inner) : IRibbonCommands
    {
        public int Asked;

        public RibbonState State(string id)
        {
            Asked++;
            return inner.State(id);
        }

        public void Execute(string id, object? value) => inner.Execute(id, value);
        public IReadOnlyList<RibbonChoice> Choices(string id) => inner.Choices(id);
        public void Preview(string id, object? value) => inner.Preview(id, value);
    }

    /// <summary>A document tab was closed but its window lives on: nothing of its ribbon may stay.</summary>
    private static async Task Leaks()
    {
        var host = new Grid();
        var window = Program.Host(host, 1500, 600);
        var refs = await Use(host);
        for (var i = 0; i < 6; i++)
        {
            await Idle();
            await Task.Delay(60);
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
        Program.Check(refs.All(static x => !x.Ref.IsAlive), "everything of a removed ribbon is collected; still alive: " + string.Join(", ", refs.Where(static x => x.Ref.IsAlive).Select(static x => x.Name)));
        window.Close();
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static async Task<List<(string Name, WeakReference Ref)>> Use(Grid host)
    {
        var refs = new List<(string, WeakReference)>();
        var labels = RibbonDemo.LabelsOf("pl");
        var ribbon = new RibbonView(WordRibbon.Definition, new RibbonDemo(labels), labels);
        host.Children.Add(ribbon);
        await Idle();
        foreach (var id in new[] { "word.font.color", "word.underline", "word.bullets", "word.spacing" })
        {
            ((PressElement)Item(ribbon, id)).Activate(1);
            await Idle();
            refs.Add(("popup of " + id, new WeakReference(ribbon.Host.Popups.ContentAt(0))));
            ribbon.Host.Popups.CloseAll();
            await Idle();
        }
        ((FieldView)Item(ribbon, "word.font")).ToggleList();
        await Idle();
        refs.Add(("font list", new WeakReference(ribbon.Host.Popups.ContentAt(0))));
        ribbon.Host.Popups.CloseAll();
        ribbon.ShowKeyTips();
        await Idle();
        ribbon.SelectedTab = "word.tab.insert";
        await Idle();
        ribbon.OpenForm("word.link", new FormSpec("x", [new FormText("a", "a")], "ok", static _ => { }));
        await Idle();
        refs.Add(("form", new WeakReference(ribbon.Host.Popups.ContentAt(0))));
        refs.Add(("tools", new WeakReference(ribbon.Body)));
        refs.Add(("ribbon", new WeakReference(ribbon)));
        host.Children.Clear(); // with the form still open
        await Idle();
        Keyboard.ClearFocus();
        return refs;
    }

    /// <summary>Time from nothing to the painted first tab, further tabs, a refresh, popups; processor time while nothing happens.</summary>
    private static async Task Speed(string name, RibbonDefinition first)
    {
        AppTheme.Use("aurora");
        OfficeMotion.Enabled = static () => false;
        // a hidden desktop shows nothing, and the graphics card's "present" then waits 100 ms at a time: only our own work is of interest
        RenderOptions.ProcessRenderMode = System.Windows.Interop.RenderMode.SoftwareOnly;
        FontCatalog.Source = static () => ["Arial", "Calibri", "Cambria", "Consolas", "Georgia", "Tahoma", "Times New Roman", "Verdana"];
        // a window with a text box first: what the app has done long before a document opens
        var host = new Grid();
        host.Children.Add(new TextBox { Text = "warm" });
        var window = Program.Host(host, 1500, 600);
        await Idle();
        var bmp = new System.Windows.Media.Imaging.RenderTargetBitmap(1500, 140, 96, 96, PixelFormats.Pbgra32);
        var labels = RibbonDemo.LabelsOf("pl");
        var warm = Environment.GetEnvironmentVariable("RIBBON_COLD") != "1";
        if (warm)
        {
            var w = Stopwatch.GetTimestamp();
            await RibbonWarmUp.Start(first, labels);
            Program.Note($"warm-up on another thread: {Stopwatch.GetElapsedTime(w).TotalMilliseconds:0} ms");
        }
        var start = Stopwatch.GetTimestamp();
        string Lap(string what)
        {
            var ms = Stopwatch.GetElapsedTime(start).TotalMilliseconds;
            start = Stopwatch.GetTimestamp();
            return $"{what} {ms:0.0}";
        }
        if (Environment.GetEnvironmentVariable("RIBBON_PARTS") == "1")
        {
            var parts = new List<string>();
            _ = RibbonTexts.All.Count;
            parts.Add(Lap("texts"));
            _ = BetterNotepad.Office.Wpf.Icons.IconArt.Has("bold");
            parts.Add(Lap("icon data"));
            _ = first.Tabs[0].Groups;
            parts.Add(Lap("definition"));
            var d = new RibbonDemo(labels);
            _ = ((IRibbonCommands)d).Choices("word.style");
            Lap("");
            var x = new RibbonView(first, d, labels);
            parts.Add(Lap("constructor"));
            host.Children.Add(x);
            x.Measure(new Size(1500, 600));
            parts.Add(Lap("measure"));
            host.UpdateLayout();
            parts.Add(Lap("arrange + render"));
            bmp.Render(x);
            parts.Add(Lap("paint"));
            host.Children.Remove(x);
            Program.Note("first ever, ms: " + string.Join(", ", parts));
        }
        for (var round = 0; round < 6; round++)
        {
            var own = round % 2 == 0;
            var demo = new RibbonDemo(labels);
            var t = Stopwatch.GetTimestamp();
            var r = new RibbonView(own ? first : SheetRibbon.Definition, demo, labels);
            host.Children.Add(r);
            host.UpdateLayout();
            var laid = Stopwatch.GetElapsedTime(t).TotalMilliseconds;
            bmp.Render(r);
            var painted = Stopwatch.GetElapsedTime(t).TotalMilliseconds;
            await Idle();
            t = Stopwatch.GetTimestamp();
            foreach (var tab in r.Definition.Tabs.Where(static x => x.Context is null)) { r.SelectedTab = tab.Id; host.UpdateLayout(); }
            var tabs = Stopwatch.GetElapsedTime(t).TotalMilliseconds;
            r.SelectedTab = r.Definition.Tabs[0].Id;
            host.UpdateLayout();
            t = Stopwatch.GetTimestamp();
            for (var i = 0; i < 100; i++) r.RefreshNow();
            var refresh = Stopwatch.GetElapsedTime(t).TotalMilliseconds / 100;
            var button = (ButtonView)Item(r, own ? name + ".font.color" : "sheet.fill");
            t = Stopwatch.GetTimestamp();
            var content = PopupContent.Make(button.Item.Popup!, r.Host, 0);
            var made = Stopwatch.GetElapsedTime(t).TotalMilliseconds;
            r.Host.Popups.Open(content, button, focus: false);
            var opened = Stopwatch.GetElapsedTime(t).TotalMilliseconds;
            PopupStack.FocusFirst(content);
            var palette = Stopwatch.GetElapsedTime(t).TotalMilliseconds;
            r.Host.Popups.CloseAll();
            // an empty popup of the same kind: what Windows and WPF take for the window itself
            t = Stopwatch.GetTimestamp();
            var bare = new System.Windows.Controls.Primitives.Popup { AllowsTransparency = true, PlacementTarget = button, Child = new Border { Width = 260, Height = 360, Background = Brushes.Gray }, IsOpen = true };
            var empty = Stopwatch.GetElapsedTime(t).TotalMilliseconds;
            bare.IsOpen = false;
            Program.Note($"  palette: made {made:0.0}, opened {opened:0.0}, focused {palette:0.0} ms; an empty popup {empty:0.0} ms");
            Program.Note($"round {round} {(own ? name : "sheet")}: first tab laid out {laid:0.0} ms, painted {painted:0.0} ms; {r.Definition.Tabs.Count(static x => x.Context is null)} tabs {tabs:0.0} ms; refresh {refresh:0.000} ms; palette {palette:0.0} ms");
            if (own && name == "slides")
                foreach (var id in new[] { "slides.shape", "slides.style" })
                {
                    t = Stopwatch.GetTimestamp();
                    var all = PopupContent.Make(((ButtonView)Item(r, id)).Item.Popup!, r.Host, 0);
                    all.Measure(new Size(2000, 2000));
                    all.Arrange(new Rect(all.DesiredSize));
                    new System.Windows.Media.Imaging.RenderTargetBitmap(460, 540, 96, 96, PixelFormats.Pbgra32).Render(all);
                    Program.Note($"  {id} made and painted in {Stopwatch.GetElapsedTime(t).TotalMilliseconds:0.0} ms");
                }
            if (own)
            {
                t = Stopwatch.GetTimestamp();
                foreach (var part in new[] { "math.nary", "" }) PopupContent.Make(new RibbonPopup(new EquationsPart(name + ".equation.piece", part)), r.Host, 0).Measure(new Size(2000, 2000));
                Program.Note($"  two equation galleries made and measured in {Stopwatch.GetElapsedTime(t).TotalMilliseconds:0.0} ms");
            }
            if (round == 0 && warm) Program.Check(painted < 50, $"after the warm-up the first tab of the first ribbon is there in under 50 ms ({painted:0.0})");
            if (round < 5) host.Children.Remove(r);
            await Idle();
        }
        // everything that moves has moved once: a clock left running would show below as work
        OfficeMotion.Enabled = static () => true;
        var last = host.Children.OfType<RibbonView>().Single();
        foreach (var tab in last.Definition.Tabs.Where(static x => x.Context is null))
        {
            last.SelectedTab = tab.Id;
            await Task.Delay(60);
        }
        last.SetContexts([last.Definition.Tabs[^1].Context!], open: last.Definition.Tabs[^1].Context);
        last.ShowKeyTips();
        await Task.Delay(300);
        // the runtime compiles hot methods again in the background for some seconds: only after that idle means idle
        var me = Process.GetCurrentProcess();
        var used = new List<double>();
        for (var s = 0; s < 8; s++)
        {
            me.Refresh();
            var before = me.TotalProcessorTime;
            await Task.Delay(1000);
            me.Refresh();
            used.Add((me.TotalProcessorTime - before).TotalMilliseconds);
        }
        Program.Note("processor time per second with a ribbon on screen, ms: " + string.Join(" ", used.Select(static u => u.ToString("0"))));
        Program.Check(used[^3..].Min() < 5, "nothing runs while idle");
        window.Close();
    }
}
