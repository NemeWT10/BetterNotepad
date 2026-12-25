using System.Diagnostics;
using System.IO;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf;

namespace BetterNotepad.Ui.Sample;

/// <summary>The Excel view with its ribbon in a real window on the hidden desktop: keyboard and focus as WPF delivers them, popups, frame times.</summary>
internal static class SheetScenarios
{
    [ModuleInitializer]
    internal static void Register() => Program.Extra.Add(Run);

    private static async Task Run(string only)
    {
        if (only is not ("sheet" or "all")) return;
        var corpus = Environment.GetEnvironmentVariable("OFFICE_CORPUS") ?? Path.Combine(Program.Root, "artifacts", "office-corpus");
        await Typing();
        foreach (var theme in new[] { "daylight", "aurora" }) await Forms(theme);
        foreach (var theme in new[] { "daylight", "aurora" }) await Comforts(theme);
        foreach (var theme in new[] { "daylight", "aurora" }) await Reach(theme);
        foreach (var theme in new[] { "daylight", "aurora" }) await Objects(theme);
        await ClosedWithAMenu();
        if (!Directory.Exists(Path.Combine(corpus, "xlsx")))
        {
            Program.Note("no generated workbooks here: pictures and frame times left out");
            return;
        }
        foreach (var theme in new[] { "daylight", "aurora" }) await Pictures(theme, Path.Combine(corpus, "xlsx"));
        await EmptyFrames();
        await Frames(Path.Combine(corpus, "xlsx", "13-big.xlsx"));
    }

    /// <summary>The same loop with a window that shows one moving square: what this desktop can do at all.</summary>
    private static async Task EmptyFrames()
    {
        var square = new Border { Width = 40, Height = 40, Background = Brushes.Teal, HorizontalAlignment = HorizontalAlignment.Left };
        var w = Program.Host(new Grid { Children = { square } }, 1280, 800);
        await Task.Delay(300);
        var gaps = new List<double>();
        long last = 0;
        var start = Stopwatch.GetTimestamp();
        var end = new TaskCompletionSource();
        void Step(object? sender, EventArgs e)
        {
            var now = Stopwatch.GetTimestamp();
            if (last != 0) gaps.Add(Stopwatch.GetElapsedTime(last, now).TotalMilliseconds);
            last = now;
            square.Margin = new Thickness(gaps.Count % 800, 0, 0, 0);
            if (Stopwatch.GetElapsedTime(start).TotalSeconds < 2) return;
            CompositionTarget.Rendering -= Step;
            end.SetResult();
        }
        CompositionTarget.Rendering += Step;
        await end.Task;
        gaps.Sort();
        Program.Note($"control: an almost empty window, {gaps.Count} frames in 2 s; time between frames median {gaps[gaps.Count / 2]:0.0} ms");
        w.Close();
    }

    private static (Window Window, WorkbookView View, RibbonView Ribbon) Show(Workbook book, bool animated, IDataObject?[] clipboard)
    {
        OfficeMotion.Enabled = () => animated;
        var view = new WorkbookView(new WorkbookViewOptions { Labels = SheetLabels.In(polish: true), Animated = () => animated, SetClipboard = d => clipboard[0] = d,
            GetClipboard = () => clipboard[0], Spelling = new Words() }) { Book = book };
        var ribbon = new RibbonView(SheetRibbon.Definition, SheetCommands.Connect(view), RibbonDemo.LabelsOf("pl"));
        view.SelectionChanged += () =>
        {
            ribbon.SetContexts(view.Info is { } i ? i.Drawing is { Kind: DrawingKind.Chart } ? ["chart"] : i.Drawing is { Kind: DrawingKind.Picture } ? ["picture"] : i.Drawing is not null ? ["shape"] : i.Table is not null ? ["table"] : [] : []);
            ribbon.Refresh();
        };
        var dock = new DockPanel();
        DockPanel.SetDock(ribbon, Dock.Top);
        dock.Children.Add(ribbon);
        dock.Children.Add(view);
        var w = Program.Host(dock, 1280, 800);
        w.Activate(); // on the hidden desktop: the user's windows are on another one
        view.Focus();
        return (w, view, ribbon);
    }

    /// <summary>A dictionary that misses one word.</summary>
    private sealed class Words : ISheetSpelling
    {
        public IReadOnlyList<(int Start, int Length)> Check(string text) => text.IndexOf("sprzedarz", StringComparison.Ordinal) is >= 0 and var at ? [(at, 9)] : [];

        public IReadOnlyList<string> Suggest(string word, string text) => ["sprzedaż", "sprzedasz", "sprzedawaj"];

        public void AddToDictionary(string word, string text) { }

        public void Ignore(string word) { }
    }

    private static async Task Idle() => await Application.Current.Dispatcher.InvokeAsync(static () => { }, DispatcherPriority.ContextIdle);

    private static void Press(Window w, Key key, UIElement? within = null)
    {
        // popups are windows of their own
        if (PresentationSource.FromVisual(within ?? w) is not { } source) return;
        foreach (var e in new[] { Keyboard.PreviewKeyDownEvent, Keyboard.PreviewKeyUpEvent }) InputManager.Current.ProcessInput(new KeyEventArgs(Keyboard.PrimaryDevice, source,
            Environment.TickCount, key) { RoutedEvent = e });
    }

    private static async Task Write(string text)
    {
        foreach (var c in text)
        {
            if (Keyboard.FocusedElement is not { } target) return;
            TextCompositionManager.StartComposition(new TextComposition(InputManager.Current, target, c.ToString()));
            await Idle();
        }
    }

    private static async Task Typing()
    {
        AppTheme.Use("daylight");
        using var book = Workbook.New(SheetCulture.Polish);
        var (w, view, _) = Show(book, animated: true, new IDataObject?[1]);
        await Program.WaitFor(() => view.Sheet!.State == LoadState.Ready);
        string Text(string cell) => CellRef.Parse(cell) is { } c ? view.Sheet!.Text(c.Row, c.Column).Text : "";
        Program.Check(view.IsKeyboardFocused, "sheet: the view takes the keyboard");
        await Write("12");
        Program.Check(view.IsEditing && view.EditorBox.IsKeyboardFocused, "sheet: typing opens the editor and moves the keyboard into it");
        await Write("5");
        Press(w, Key.Enter);
        await Idle();
        Program.Check(Text("A1") == "125" && view.Selection!.Active.ToString() == "A2" && view.IsKeyboardFocused, "sheet: Enter takes the value and gives the keyboard back");
        await Write("=su");
        Program.Check(view.SuggestionTexts.Contains("SUMA"), "sheet: functions are suggested while typing");
        Snapshot(w, view, "sheet-suggest.png");
        Press(w, Key.Down);
        Press(w, Key.Up);
        while (view.SuggestionTexts.Any() && view.SelectedSuggestion != "SUMA") Press(w, Key.Down);
        Press(w, Key.Tab);
        await Idle();
        Program.Check(view.EditorBox.Text == "=SUMA(" && view.HintShown, "sheet: Tab takes the function, its arguments are explained");
        Press(w, Key.Up);
        await Idle();
        Program.Check(view.EditorBox.Text == "=SUMA(A1", "sheet: an arrow key points at a cell");
        Snapshot(w, view, "sheet-hint.png");
        Press(w, Key.Enter);
        await Idle();
        Program.Check(Text("A2") == "125", "sheet: the formula is computed");
        Press(w, Key.Up);
        Press(w, Key.F2);
        await Idle();
        Program.Check(view.IsEditing && view.EditorBox.Text == "=SUMA(A1)", "sheet: F2 opens the formula in the user's language");
        Press(w, Key.Escape);
        await Idle();
        Program.Check(!view.IsEditing && view.IsKeyboardFocused, "sheet: Esc leaves it as it was");
        w.Close();
        view.Dispose();
    }

    private static readonly (string Name, string Select)[] FormPictures =
    [
        ("format.number", "B2"), ("format.align", "B2"), ("format.font", "B2"), ("format.border", "A1:B3"), ("pageSetup", "A1"), ("pageSetup.header", "A1"), ("validation", "B2:B4"),
            ("sortDialog", "A2"), ("insertFunction", "C2"), ("cf.new", "B2:B4"), ("cf.manage", "B2"), ("names", "A1:B4"), ("link", "A2"), ("comment", "A3"), ("duplicates", "A2"),
    ];

    /// <summary>Forms in a real window: where the keyboard goes, what Esc closes, lists and palettes inside of a form, and their looks.</summary>
    private static async Task Forms(string theme)
    {
        AppTheme.Use(theme);
        using var book = Workbook.New(SheetCulture.Polish);
        var (w, view, _) = Show(book, animated: false, new IDataObject?[1]);
        await Program.WaitFor(() => view.Sheet!.State == LoadState.Ready);
        book.Editor.SetInputs(view.Sheet!, new CellRef(0, 0), new[,] { { "Miasto", "Sprzedaż" }, { "Gdańsk", "1250,5" }, { "Kraków", "980" }, { "Poznań", "1410,25" } });
        view.Selection!.Select(CellRange.Parse("B2:B4")!.Value);
        view.AddRule(new ConditionalFormat(RuleKind.CellIs, default) { Operator = CompareOp.Greater, Formulas = new[] { "1000" }, Style = new DiffStyle { Bold = true } });
        view.AddRule(new ConditionalFormat(RuleKind.AboveAverage, default) { Style = new DiffStyle { Italic = true } });
        foreach (var (name, select) in FormPictures)
        {
            view.Selection.Select(CellRange.Parse(select)!.Value);
            view.RequestDialog(name);
            await Task.Delay(60);
            await Idle();
            var frame = view.OpenFormFrame;
            Program.Check(frame is { IsKeyboardFocusWithin: true }, $"sheet form {name}: open and has the keyboard");
            if (frame is not null) Program.Check(frame.ActualHeight < 700, $"sheet form {name}: not higher than a small window ({frame.ActualHeight:0})");
            Snapshot(w, view, $"form-{name}-{theme}.png");
            Press(w, Key.Escape, frame);
            await Idle();
            Program.Check(view.OpenFormFrame is null && view.IsKeyboardFocused, $"sheet form {name}: Esc closes it, the sheet has the keyboard again");
        }

        // a drop-down list inside of a form
        view.RequestDialog("format.align");
        await Idle();
        var combo = (ComboBox)((FormCustom)view.LastForm!.AllFields.First(static f => f.Key == "horizontal")).Element;
        combo.Focus();
        combo.IsDropDownOpen = true;
        await Task.Delay(120);
        await Idle();
        Program.Check(combo.IsDropDownOpen && view.OpenFormFrame is not null, "sheet form: a list opens without closing the form");
        Press(w, Key.Escape, Keyboard.FocusedElement as UIElement ?? combo);
        await Idle();
        Program.Check(!combo.IsDropDownOpen && view.OpenFormFrame is not null, "sheet form: Esc closes the list first");
        combo.IsDropDownOpen = true;
        await Idle();
        Press(w, Key.Down, Keyboard.FocusedElement as UIElement ?? combo);
        Press(w, Key.Down, Keyboard.FocusedElement as UIElement ?? combo);
        Press(w, Key.Enter, Keyboard.FocusedElement as UIElement ?? combo);
        await Idle();
        Program.Check(combo.SelectedIndex == 2 && view.OpenFormFrame is not null, $"sheet form: Enter in the list takes the entry ({combo.SelectedIndex}) and leaves the form open");
        Press(w, Key.Enter, combo);
        await Idle();
        Program.Check(view.OpenFormFrame is null && view.Sheet!.Style(1, 0).Alignment.Horizontal != HorizontalAlign.General, "sheet form: Enter accepts the form");

        // the palette inside of a form
        view.RequestDialog("format.font");
        await Idle();
        var ink = (Sheet.Wpf.Controls.ColorField)((FormCustom)view.LastForm!.AllFields.First(static f => f.Key == "ink")).Element;
        ink.RaiseEvent(new RoutedEventArgs(System.Windows.Controls.Primitives.ButtonBase.ClickEvent));
        await Task.Delay(100);
        await Idle();
        Program.Check(ink.IsPaletteOpen && view.OpenFormFrame is not null, "sheet form: the palette opens over the form");
        ink.Take(new RibbonColor(new Office.Drawing.Rgba(0xFFC00000)));
        await Idle();
        Program.Check(!ink.IsPaletteOpen && view.OpenFormFrame is not null && ink.Value.Color is { Value: 0xFFC00000 }, "sheet form: a color closes only the palette");
        Press(w, Key.Escape, view.OpenFormFrame);
        await Idle();

        view.OpenFind(replace: true);
        view.Finder!.Pattern = "a";
        view.Finder.With = "o";
        view.Finder.Now();
        await Task.Delay(80);
        await Idle();
        Program.Check(view.Finder.IsKeyboardFocusWithin && view.Found.Count > 0, "sheet: the find bar has the keyboard and counts");
        Snapshot(w, view, $"find-{theme}.png");
        Press(w, Key.Escape, view.Finder);
        await Idle();
        Program.Check(view.Finder is null && view.IsKeyboardFocused, "sheet: Esc closes the find bar");
        w.Close();
        view.Dispose();
    }

    /// <summary>The small notes over the sheet: they come beside their cell, never take the keyboard, and go with the next input.</summary>
    private static async Task Comforts(string theme)
    {
        AppTheme.Use(theme);
        using var book = Workbook.New(SheetCulture.Polish);
        var (w, view, _) = Show(book, animated: true, new IDataObject?[1]);
        await Program.WaitFor(() => view.Sheet!.State == LoadState.Ready);
        var sheet = view.Sheet!;
        for (var i = 0; i < 6; i++) book.Editor.SetValue(sheet, i + 1, 3, CellValue.Of($"1 {i}50,00 zł"));
        book.Editor.SetValue(sheet, 0, 3, CellValue.Of("Kwota"));
        view.ShowSheet(book.Editor.AddSheet(1));
        view.ShowSheet(sheet);
        view.Focus();
        Program.Check(await Program.WaitFor(() => view.ColumnChip is not null, 3000), "sheet notes: numbers stored as text are found by themselves");
        await Write("1.5.2026");
        Press(w, Key.Enter);
        await Task.Delay(260);
        await Idle();
        Program.Check(view.CurrentChip is not null && view.IsKeyboardFocused && view.Selection!.Active.ToString() == "A2", "sheet notes: a conversion is told, typing goes on in the next cell");
        Snapshot(w, view, $"notes-{theme}.png");
        await Write("x");
        Program.Check(view.CurrentChip is null && view.IsEditing, "sheet notes: gone with the next input");
        Press(w, Key.Escape);
        await Idle();
        book.Editor.SetInputs(sheet, new CellRef(9, 0), new[,] { { "10", "0", "=A10/B10", "=C10+1" } });
        view.Selection.Select(new CellRef(9, 3));
        view.ShowCardAt(new CellRef(9, 3));
        await Task.Delay(260);
        await Idle();
        Program.Check(view.OpenPopups.Any() && view.IsKeyboardFocused, "sheet notes: an error explains itself and leaves the keyboard alone");
        Snapshot(w, view, $"error-{theme}.png");
        w.Close();
        view.Dispose();
    }

    /// <summary>What only the mouse reached before: notes, tabs, the list of a filter; and the newer forms.</summary>
    private static async Task Reach(string theme)
    {
        AppTheme.Use(theme);
        using var book = Workbook.New(SheetCulture.Polish);
        var (w, view, _) = Show(book, animated: false, new IDataObject?[1]);
        await Program.WaitFor(() => view.Sheet!.State == LoadState.Ready);
        var sheet = view.Sheet!;
        view.AddSheet();
        view.ShowSheet(sheet);
        view.Focus();
        view.ExcelLikeInput = true;
        await Write("1-2");
        Press(w, Key.Enter);
        await Idle();
        Press(w, Key.F6);
        await Idle();
        Program.Check(view.CurrentChip is { IsKeyboardFocusWithin: true }, "sheet keyboard: F6 goes to the note beside the cell");
        Snapshot(w, view, $"reach-note-{theme}.png");
        Press(w, Key.F6);
        await Idle();
        Program.Check(view.Tabs.IsKeyboardFocused && view.Tabs.KeyboardTab == "Arkusz1", "sheet keyboard: F6 again goes to the tabs");
        Press(w, Key.Right);
        await Idle();
        Snapshot(w, view, $"reach-tabs-{theme}.png");
        Press(w, Key.F6);
        await Idle();
        Program.Check(view.IsKeyboardFocused, "sheet keyboard: and then back to the sheet");
        Press(w, Key.F6);
        await Idle();
        Press(w, Key.Enter, view.CurrentChip);
        await Idle();
        Program.Check(view.IsKeyboardFocused && sheet.Text(0, 0).Text == "1-2", "sheet keyboard: Enter on the note takes the change back, the sheet has the keyboard");

        book.Editor.SetInputs(sheet, new CellRef(0, 2),
            new[,] { { "Data", "Miasto" }, { "2024-01-05", "Gdańsk" }, { "2024-01-20", "Kraków" }, { "2024-03-07", "sprzedarz" }, { "2023-12-31", "Łódź" } });
        view.Selection!.Select(new CellRef(0, 2));
        view.ToggleFilter();
        view.ShowFilterAt(new CellRef(0, 2));
        await view.FilterCollecting;
        await Task.Delay(80);
        await Idle();
        var popup = view.OpenPopups.First();
        foreach (var key in new[] { Key.Down, Key.Right, Key.Down, Key.Right, Key.Down, Key.Space })
        {
            Press(w, key, popup.Child);
            await Idle();
        }
        Snapshot(w, view, $"filter-dates-{theme}.png");
        Press(w, Key.Enter, popup.Child);
        await Idle();
        Program.Check(sheet.IsRowHidden(1) && !sheet.IsRowHidden(2) && !sheet.IsRowHidden(4), "sheet keyboard: a day is unchecked in the filter without the mouse");
        Program.Check(view.IsKeyboardFocused, "sheet keyboard: and the sheet has the keyboard again");
        view.Undo();

        book.Editor.AddComment(sheet, new CellRef(6, 0), "Czy ta kwota jest już po korekcie?", "Ola Nowak");
        book.Editor.Reply(sheet, sheet.ThreadAt(6, 0)[0].Id, "Tak, z wtorku.", "Jan");
        foreach (var (name, cell) in new[] { ("comment", "A7"), ("statistics", "A1"), ("style.new", "C1") })
        {
            view.Selection!.Select(CellRef.Parse(cell)!.Value);
            view.RequestDialog(name);
            await Task.Delay(120);
            await Idle();
            Program.Check(view.OpenFormFrame is { IsKeyboardFocusWithin: true }, $"sheet form {name}: open and has the keyboard");
            if (name == "comment")
                Program.Check(((FormCustom)view.LastForm!.AllFields.First(static f => f.Key == "answer")).Element.IsKeyboardFocusWithin, "sheet form comment: typing answers at once");
            Snapshot(w, view, $"form-{name}-new-{theme}.png");
            Press(w, Key.Escape, view.OpenFormFrame);
            await Idle();
        }
        view.Selection!.Select(new CellRef(0, 0));
        Press(w, Key.F7);
        Program.Check(await Program.WaitFor(() => view.OpenFormFrame is not null, 3000), "sheet: F7 finds an unknown word");
        await Task.Delay(80);
        await Idle();
        Snapshot(w, view, $"form-spelling-{theme}.png");
        Press(w, Key.Enter, view.OpenFormFrame);
        await Idle();
        Program.Check(sheet.Text(3, 3).Text == "sprzedaż", "sheet: Enter takes the suggestion");
        w.Close();
        view.Dispose();
    }

    /// <summary>A turned picture with its handle, cropping, the forms of a chart.</summary>
    private static async Task Objects(string theme)
    {
        AppTheme.Use(theme);
        using var book = Workbook.New(SheetCulture.Polish);
        var (w, view, _) = Show(book, animated: false, new IDataObject?[1]);
        await Program.WaitFor(() => view.Sheet!.State == LoadState.Ready);
        var v = new DrawingVisual();
        using (var dc = v.RenderOpen())
        {
            dc.DrawRectangle(new LinearGradientBrush(Colors.SkyBlue, Colors.MidnightBlue, 90), null, new Rect(0, 0, 300, 200));
            dc.DrawEllipse(Brushes.Gold, null, new Point(210, 60), 32, 32);
            dc.DrawGeometry(Brushes.SeaGreen, null, Geometry.Parse("M0,200 L90,90 L150,160 L210,110 L300,200 Z"));
        }
        var b = new System.Windows.Media.Imaging.RenderTargetBitmap(300, 200, 96, 96, PixelFormats.Pbgra32);
        b.Render(v);
        var enc = new System.Windows.Media.Imaging.PngBitmapEncoder();
        enc.Frames.Add(System.Windows.Media.Imaging.BitmapFrame.Create(b));
        using var ms = new MemoryStream();
        enc.Save(ms);
        view.Selection!.Select(CellRef.Parse("B4")!.Value);
        view.InsertPicture(ms.ToArray(), "png", 300, 200);
        view.RotateObject(20);
        await Task.Delay(400);
        await Idle();
        Program.Check(view.IsKeyboardFocused, "sheet objects: a new picture leaves the keyboard with the sheet");
        Snapshot(w, view, $"object-turned-{theme}.png");
        view.CropObject();
        await Task.Delay(400);
        await Idle();
        Snapshot(w, view, $"object-crop-{theme}.png");
        Press(w, Key.Escape);
        await Idle();
        Program.Check(!view.IsCropping && view.SelectedObjectState is not null, "sheet objects: Esc ends cropping and keeps the picture selected");
        view.DeleteObject(view.Info!.Drawing!);

        book.Editor.SetInputs(view.Sheet!, new CellRef(0, 0), new[,] { { "Miesiąc", "Sklep", "Internet" }, { "sty", "5", "3" }, { "lut", "7", "4" }, { "mar", "6", "9" } });
        view.Selection.Select(CellRange.Parse("A1:C4")!.Value);
        view.InsertChart("column.clustered");
        foreach (var page in new[] { "chartData", "chartData.axes", "chartData.colors" })
        {
            view.RequestDialog(page);
            await Task.Delay(80);
            await Idle();
            Snapshot(w, view, $"form-{page}-{theme}.png");
            Press(w, Key.Escape, view.OpenFormFrame);
            await Idle();
        }
        w.Close();
        view.Dispose();
    }

    /// <summary>The app may close a tab while a menu of the view asks something: nothing may stay open or keep the mouse.</summary>
    private static async Task ClosedWithAMenu()
    {
        AppTheme.Use("daylight");
        using var book = Workbook.New(SheetCulture.Polish);
        var (w, view, _) = Show(book, animated: false, new IDataObject?[1]);
        await Program.WaitFor(() => view.Sheet!.State == LoadState.Ready);
        view.Selection!.Select(CellRange.Parse("B2:B3")!.Value);
        view.DeleteSelected();
        await Idle();
        var menu = view.CurrentMenu;
        Program.Check(menu is { IsOpen: true }, "sheet: the question where cells should move is open");
        view.Dispose();
        await Idle();
        Program.Check(menu is { IsOpen: false } && Mouse.Captured is null, "sheet: closing the view closes its menu and frees the mouse");
        w.Close();
    }

    private static void Snapshot(Window w, WorkbookView view, string name)
    {
        // popups are windows of their own: drawn into the picture where they stand
        w.UpdateLayout();
        var root = (FrameworkElement)w.Content;
        const double scale = 1.25;
        var v = new DrawingVisual();
        var pictures = new List<(System.Windows.Media.Imaging.RenderTargetBitmap Image, Point At)>();
        foreach (var child in view.OpenPopups.Select(static p => (FrameworkElement)p.Child).Concat(view.OpenFormFrame is { } form ? [form] : []))
        {
            child.UpdateLayout();
            var size = new Size(child.ActualWidth + 24, child.ActualHeight + 24);
            var b = new System.Windows.Media.Imaging.RenderTargetBitmap((int)(size.Width * scale), (int)(size.Height * scale), 96 * scale, 96 * scale, PixelFormats.Pbgra32);
            b.Render(child);
            pictures.Add((b, root.PointFromScreen(child.PointToScreen(default)) - new Vector(child.Margin.Left, child.Margin.Top)));
        }
        var ground = new System.Windows.Media.Imaging.RenderTargetBitmap((int)(root.ActualWidth * scale), (int)(root.ActualHeight * scale), 96 * scale, 96 * scale, PixelFormats.Pbgra32);
        ground.Render(root);
        using (var dc = v.RenderOpen())
        {
            dc.DrawRectangle((Brush)Application.Current.FindResource("Brush.Bg"), null, new Rect(root.RenderSize));
            dc.DrawImage(ground, new Rect(root.RenderSize));
            foreach (var (image, at) in pictures) dc.DrawImage(image, new Rect(at, new Size(image.Width, image.Height)));
        }
        var all = new System.Windows.Media.Imaging.RenderTargetBitmap(ground.PixelWidth, ground.PixelHeight, 96 * scale, 96 * scale, PixelFormats.Pbgra32);
        all.Render(v);
        Program.SavePng(all, name);
    }

    private static async Task Pictures(string theme, string folder)
    {
        AppTheme.Use(theme);
        async Task One(string file, string sheet, string select, string name, Func<WorkbookView, Task>? then = null)
        {
            using var book = Workbook.Open(OfficePackage.Open(File.ReadAllBytes(Path.Combine(folder, file))), SheetCulture.Polish);
            await book.LoadAllAsync();
            var (w, view, _) = Show(book, animated: false, new IDataObject?[1]);
            if (book.Sheet(sheet) is { } s) view.ShowSheet(s);
            view.Selection!.Select(CellRange.Parse(select)!.Value);
            await Idle();
            if (then is not null) await then(view);
            await Task.Delay(150);
            await Idle();
            Snapshot(w, view, $"sheet-{name}-{theme}.png");
            w.Close();
            view.Dispose();
        }
        await One("06-filter-table.xlsx", "Tabela", "D8", "table-filter", async v =>
        {
            v.ShowFilterAt(CellRef.Parse("C2")!.Value);
            await v.FilterCollecting;
        });
        await One("08-validation-comments.xlsx", "Formularz", "B3", "note", v =>
        {
            v.GoToNote(1);
            return Task.CompletedTask;
        });
        await One("09-charts.xlsx", "Dane", "B2:D7", "charts", v =>
        {
            v.SelectDrawing(v.Sheet!.Drawings[0]);
            return Task.CompletedTask;
        });
    }

    /// <summary>Scrolls for two seconds as fast as frames come and looks at the time between them.</summary>
    private static async Task Frames(string file)
    {
        if (!File.Exists(file)) return;
        AppTheme.Use("daylight");
        using var book = Workbook.Open(OfficePackage.Open(File.ReadAllBytes(file)), SheetCulture.Polish);
        var (w, view, _) = Show(book, animated: true, new IDataObject?[1]);
        await Program.WaitFor(() => view.Sheet!.State == LoadState.Ready, 30000);
        await Task.Delay(500);
        var rows = view.Surface.Layout.MainRows;
        var gaps = new List<double>();
        var work = new List<double>();
        long last = 0;
        var end = new TaskCompletionSource();
        var start = Stopwatch.GetTimestamp();
        void Step(object? sender, EventArgs e)
        {
            var now = Stopwatch.GetTimestamp();
            if (last != 0) gaps.Add(Stopwatch.GetElapsedTime(last, now).TotalMilliseconds);
            last = now;
            rows.ScrollTo(rows.Scroll + 90); // four and a half rows a frame: a fast flick
            view.Surface.ScrollMoved();
            view.UpdateLayout();
            work.Add(Stopwatch.GetElapsedTime(now).TotalMilliseconds);
            if (Stopwatch.GetElapsedTime(start).TotalSeconds < 2) return;
            CompositionTarget.Rendering -= Step;
            end.SetResult();
        }
        CompositionTarget.Rendering += Step;
        await end.Task;
        gaps.Sort();
        work.Sort();
        Program.Note($"sheet: 100 000 rows, {gaps.Count} frames in 2 s; time between frames median {gaps[gaps.Count / 2]:0.0} ms, 95 % {gaps[gaps.Count * 95 / 100]:0.0} ms, "
            + $"worst {gaps[^1]:0.0} ms; our work per frame median {work[work.Count / 2]:0.00} ms, 95 % {work[work.Count * 95 / 100]:0.00} ms, worst {work[^1]:0.0} ms; "
            + $"render tier {RenderCapability.Tier >> 16}");
        Program.Check(work[work.Count * 95 / 100] < 16, "sheet: scrolling 100 000 rows leaves time in every frame");
        // idle: nothing may run when nothing happens (the first seconds still belong to the runtime: compiling, collecting)
        for (var i = 0; i < 4; i++)
        {
            var before = Process.GetCurrentProcess().TotalProcessorTime;
            await Task.Delay(1500);
            Program.Note($"sheet: processor time in 1.5 s of doing nothing {(Process.GetCurrentProcess().TotalProcessorTime - before).TotalMilliseconds:0} ms");
        }
        w.Close();
        view.Dispose();
    }
}
