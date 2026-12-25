using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Icons;
using BetterNotepad.Office.Wpf.Ribbon;

namespace BetterNotepad.Ui.Sample;

/// <summary>Pictures of the Word and Excel ribbon ("ribbon-icons", "ribbon"): drawn off-screen from the visual tree.</summary>
internal static class RibbonScenarios
{
    [ModuleInitializer]
    internal static void Register() => Program.Extra.Add(Run);

    private static async Task Run(string only)
    {
        if (!only.StartsWith("ribbon", StringComparison.Ordinal)) return;
        // well-known fonts by name: the list of what is installed on this computer is nobody's business in a picture
        FontCatalog.Source = static () => ["Arial", "Arial Black", "Bahnschrift", "Calibri", "Calibri Light", "Cambria", "Candara", "Cascadia Mono", "Comic Sans MS", "Consolas", "Constantia", "Corbel", "Courier New", "Franklin Gothic Medium", "Georgia", "Impact", "Lucida Console", "Palatino Linotype", "Segoe UI", "Segoe UI Light", "Sylfaen", "Tahoma", "Times New Roman", "Trebuchet MS", "Verdana", "Wingdings"];
        if (only == "ribbon-icons") Icons();
        if (only == "ribbon-table")
        {
            // command id, type of its value, label in both languages: what a module has to connect
            foreach (var (name, d) in new[] { ("word", WordRibbon.Definition), ("sheet", SheetRibbon.Definition), ("slides", SlidesRibbon.Definition) })
                System.IO.File.WriteAllLines(System.IO.Path.Combine(Program.Out, $"commands-{name}.tsv"), d.Commands().Select(static c =>
                {
                    var t = RibbonTexts.All.GetValueOrDefault(RibbonTexts.Prefix + c.Id);
                    return $"{c.Id}\t{(c.Value.Length == 0 ? "-" : c.Value)}\t{t.Pl}\t{t.En}";
                }));
        }
        if (only == "ribbon-first")
        {
            await Tabs("aurora", "pl", 1920, 1, "word");
            await Tabs("aurora", "pl", 1920, 1, "sheet");
        }
        if (only.StartsWith("ribbon-tabs_", StringComparison.Ordinal))
        {
            // ribbon-tabs_theme_language_width_scale_word|sheet|slides
            var a = only.Split('_');
            await Tabs(a[1], a[2], double.Parse(a[3], System.Globalization.CultureInfo.InvariantCulture), double.Parse(a[4], System.Globalization.CultureInfo.InvariantCulture), a[5]);
        }
        if (only.StartsWith("ribbon-popups_", StringComparison.Ordinal))
        {
            // ribbon-popups_theme_language_scale_set
            var a = only.Split('_');
            await Popups(a[1], a[2], double.Parse(a[3], System.Globalization.CultureInfo.InvariantCulture), a[4]);
        }
        if (only.StartsWith("ribbon-states_", StringComparison.Ordinal))
        {
            var a = only.Split('_');
            await States(a[1], a[2], double.Parse(a[3], System.Globalization.CultureInfo.InvariantCulture));
        }
    }

    /// <summary>The ribbon over a page: key tips, hover and pressed, collapsed, opened over the document, narrow with a group's popup, forms.</summary>
    private static async Task States(string theme, string language, double dpi)
    {
        AppTheme.Use(theme);
        OfficeMotion.Enabled = static () => false;
        var labels = RibbonDemo.LabelsOf(language);
        var ribbon = new RibbonView(WordRibbon.Definition, new RibbonDemo(labels), labels);
        TextOptions.SetTextFormattingMode(ribbon, TextFormattingMode.Display);
        ribbon.Memory.Fonts.AddRange(["Georgia", "Consolas"]);
        var page = new Page();
        var dock = new System.Windows.Controls.DockPanel { UseLayoutRounding = true };
        System.Windows.Controls.DockPanel.SetDock(ribbon, System.Windows.Controls.Dock.Top);
        dock.Children.Add(ribbon);
        dock.Children.Add(page);
        var window = Program.Host(dock, 1280, 460);
        page.Focus();
        var pictures = new List<BitmapSource>();
        async Task Shot(params int[] levels)
        {
            await Idle();
            for (var i = 0; i < 6; i++) await Idle();
            pictures.Add(Compose(dock, ribbon, dpi));
        }

        var items = ribbon.Body!.Items.ToDictionary(static i => i.Item.Id, static i => (FrameworkElement)i);
        ((PressElement)items["word.paste"]).Pose(0);
        ((PressElement)items["word.copy"]).Pose(0);
        ((PressElement)items["word.italic"]).Pose(0, down: true);
        ((PressElement)items["word.bold"]).Pose(0);
        ((PressElement)items["word.font.color"]).Pose(1);
        ((PressElement)items["word.numbering"]).Pose(0);
        ((PressElement)items["word.replace"]).Pose(0, down: true);
        ribbon.Strip.Tabs[2].Pose(0);
        await Shot();
        foreach (var i in items.Values.OfType<PressElement>()) i.Pose(-1);
        ribbon.Strip.Tabs[2].Pose(-1);

        ribbon.ShowKeyTips();
        await Shot();
        ribbon.TypeTip(ribbon.ShownTips![0].Text[0]);
        if (ribbon.ShownTips!.Any(static t => t.El is TabHeader)) ribbon.TypeTip(ribbon.ShownTips![0].Text[^1]);
        await Shot();
        ribbon.IsCollapsed = true;
        await Shot();
        ribbon.TabPressed(ribbon.Definition.Tabs[1]);
        await Idle();
        ((PressElement)ribbon.Body!.Items.First(static i => i.Item.Id == "word.table")).Activate(1);
        await Idle();
        Descendants(ribbon.Host.Popups.ContentAt(0)).OfType<TableSizeGrid>().First().Mark(4, 3);
        await Shot();
        ribbon.IsCollapsed = false;
        ribbon.SelectedTab = "word.tab.home";
        await Idle();
        ((PressElement)ribbon.Body!.Items.First(static i => i.Item.Id == "word.font.color")).Activate(1);
        await Shot();
        ribbon.Host.Popups.CloseAll();
        ribbon.SelectedTab = "word.tab.insert";
        await Idle();
        var pl = language == "pl";
        ribbon.OpenForm("word.link", new FormSpec(pl ? "Wstaw link" : "Insert link",
        [
            new FormText("text", pl ? "Tekst" : "Text", pl ? "strona projektu" : "project page"), new FormText("address", pl ? "Adres" : "Address", "https://example.com"),
            new FormChoice("target", pl ? "Prowadzi do" : "Leads to", pl ? ["strona", "miejsce w dokumencie"] : ["web page", "place in the document"], 0), new FormCheck("tip", pl ? "Pokaż adres po najechaniu" : "Show the address on hover", true),
        ], pl ? "Wstaw" : "Insert", static _ => { }) { Other = (pl ? "Usuń link" : "Remove link", static () => { }) });
        await Shot();
        ribbon.OpenForm("word.table", new FormSpec(pl ? "Wstaw tabelę" : "Insert table",
        [
            new FormNumber("columns", pl ? "Kolumny" : "Columns", 3, RibbonUnit.None, 1, 63), new FormNumber("width", pl ? "Szerokość kolumny" : "Column width", 72, RibbonUnit.Centimeters, 0.5, 55),
        ], "OK", static _ => { }));
        var box = Descendants(ribbon.Host.Popups.ContentAt(0)).OfType<System.Windows.Controls.TextBox>().First();
        box.Text = "99";
        ((FormPanel)ribbon.Host.Popups.ContentAt(0)).Accept();
        await Shot();
        ribbon.Host.Popups.CloseAll();
        window.Width = 700;
        ribbon.SelectedTab = "word.tab.home";
        await Idle();
        ribbon.Body!.Groups.Select(static g => g.Children.First().El).OfType<GroupButton>().First().Activate();
        await Shot();
        window.Close();
        SaveColumn(pictures, $"states-{theme}-{language}@{dpi * 100:0}.png", dpi);
    }

    /// <summary>A white page on the desk with a few lines, so one sees what lies over what.</summary>
    private sealed class Page : FrameworkElement
    {
        public Page() => Focusable = true;

        protected override void OnRender(DrawingContext dc)
        {
            dc.DrawRectangle((Brush)FindResource("Brush.Bg"), null, new Rect(RenderSize));
            double w = Math.Min(620, ActualWidth - 60), x = (ActualWidth - w) / 2;
            dc.DrawRectangle(Brushes.White, null, new Rect(x, 24, w, ActualHeight));
            for (var i = 0; i < 12; i++) dc.DrawRectangle(Brushes.Silver, null, new Rect(x + 60, 80 + i * 20, w - 120 - (i % 4 == 3 ? 140 : 0), 2));
        }
    }

    /// <summary>The window with its popups where they are on the desktop.</summary>
    private static BitmapSource Compose(FrameworkElement root, RibbonView ribbon, double dpi)
    {
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen())
        {
            var picture = Picture(root, dpi);
            dc.DrawImage(picture, new Rect(0, 0, picture.Width, picture.Height));
            var origin = root.PointToScreen(new Point(0, 0));
            for (var i = 0; i < ribbon.Host.Popups.Depth; i++)
            {
                var frame = ribbon.Host.Popups.FrameAt(i);
                var at = frame.PointToScreen(new Point(0, 0)) - origin;
                var bmp = Picture(frame, dpi, PopupStack.ShadowRoom);
                dc.DrawImage(bmp, new Rect(at.X - PopupStack.ShadowRoom.Left, at.Y - PopupStack.ShadowRoom.Top, bmp.Width, bmp.Height));
            }
        }
        var result = new RenderTargetBitmap((int)(root.ActualWidth * dpi), (int)(root.ActualHeight * dpi), 96 * dpi, 96 * dpi, PixelFormats.Pbgra32);
        result.Render(visual);
        return result;
    }

    private static RibbonDefinition DefinitionOf(string name) => name.StartsWith("word", StringComparison.Ordinal) ? WordRibbon.Definition : name.StartsWith("slides", StringComparison.Ordinal) ? SlidesRibbon.Definition : SheetRibbon.Definition;

    /// <summary>"command" or "command&gt;row of its menu&gt;…"; by picture.</summary>
    private static readonly Dictionary<string, string[]> PopupSets = new()
    {
        ["word1"] = ["word.paste", "word.font", "word.font.size", "word.case", "word.underline", "word.highlight", "word.font.color", "word.font.color!", "word.bullets", "word.numbering", "word.multilevel", "word.spacing", "word.borders", "word.style", "word.select"],
        ["word2"] = ["word.table", "word.shape", "word.chart", "word.header", "word.pagenumber", "word.pagenumber>pagenumber.bottom", "word.date", "word.equation", "word.symbol", "word.margins", "word.orientation", "word.paper", "word.columns", "word.breaks", "word.hyphenation", "word.object.position", "word.object.wrap"],
        ["word3"] = ["word.toc", "word.language", "word.zoom", "word.table.style", "word.table.delete", "word.object.outline", "word.object.outline>outline.width", "word.object.outline>outline.dash", ],
        ["wordmath"] = ["word.equation", "word.equation.fraction", "word.equation.script", "word.equation.radical", "word.equation.integral", "word.equation.operator", "word.equation.bracket", "word.equation.function", "word.equation.accent", "word.equation.limit", "word.equation.relation", "word.equation.matrix", "word.equation.symbols"],
        ["slides1"] = ["slides.paste", "slides.copy", "slides.new", "slides.layout", "slides.section", "slides.spacing.chars", "slides.case", "slides.highlight", "slides.bullets", "slides.numbering", "slides.spacing", "slides.columns", "slides.direction", "slides.valign", "slides.fit", "slides.replace", "slides.select", "slides.export", "slides.export>print.handouts"],
        ["slides2"] = ["slides.shape", "slides.arrange", "slides.arrange>slides.object.align", "slides.arrange>slides.object.rotate", "slides.style", "slides.object.fill", "slides.object.fill>slides.object.fill.gradients", "slides.object.fill>slides.object.fill.patterns", "slides.object.outline", "slides.object.outline>outline.ends", "slides.object.effects",
            "slides.object.effects>effect.shadow", "slides.object.effects>effect.reflection", "slides.object.effects>effect.glow", "slides.object.effects>effect.soft"],
        ["slides3"] = ["slides.table", "slides.picture", "slides.wordart", "slides.date", "slides.number", "slides.symbol", "slides.theme", "slides.variant", "slides.colors", "slides.themefonts", "slides.background", "slides.size"],
        ["slides4"] = ["slides.transition", "slides.transition.options", "slides.anim", "slides.anim.options", "slides.anim.start", "slides.anim.preview", "slides.show.screen", "slides.language", "slides.language>slides.language.selection", "slides.comment.delete", "slides.zoom"],
        ["slides5"] = ["slides.master.placeholder", "slides.master.theme", "slides.shape.edit", "slides.shape.style", "slides.wordart.styles", "slides.wordart.effects", "slides.object.front", "slides.object.group", "slides.picture.corrections", "slides.picture.color", "slides.picture.opacity", "slides.picture.style", "slides.picture.crop", "slides.picture.crop>slides.picture.crop.ratio"],
        ["slides6"] = ["slides.table.style", "slides.table.borders", "slides.table.delete", "slides.table.margins", "slides.chart.type", "slides.chart.title", "slides.chart.legend", "slides.media.volume", "slides.media.start", "slides.equation.fraction"],
        ["sheet1"] = ["sheet.paste", "sheet.borders", "sheet.fill", "sheet.rotate", "sheet.merge", "sheet.numfmt", "sheet.numfmt.currency", "sheet.cf", "sheet.cf>cf.highlight", "sheet.cf>cf.top", "sheet.cf>cf.bars", "sheet.cf>cf.scales", "sheet.cf>cf.icons", "sheet.table.format"],
        ["sheet2"] = ["sheet.styles", "sheet.cells.insert", "sheet.cells.format", "sheet.sum", "sheet.fillrange", "sheet.clear", "sheet.sortfilter", "sheet.findselect", "sheet.chart.column", "sheet.chart.line", "sheet.chart.pie", "sheet.chart.bar", "sheet.chart.area", "sheet.chart.scatter", "sheet.fn.logical", "sheet.freeze", "sheet.scale.width"],
    };

    /// <summary>Opens popups one after the other and puts their pictures side by side.</summary>
    private static async Task Popups(string theme, string language, double dpi, string set)
    {
        AppTheme.Use(theme);
        OfficeMotion.Enabled = static () => false;
        var labels = RibbonDemo.LabelsOf(language);
        var definition = DefinitionOf(set);
        var ribbon = new RibbonView(definition, new RibbonDemo(labels), labels) { VerticalAlignment = VerticalAlignment.Top };
        ribbon.Memory.Fonts.AddRange(["Georgia", "Consolas"]);
        ribbon.Memory.Colors.AddRange([new BetterNotepad.Office.Drawing.Rgba(0xFF7C5CFF), new BetterNotepad.Office.Drawing.Rgba(0xFF0EA5E9)]);
        TextOptions.SetTextFormattingMode(ribbon, TextFormattingMode.Display);
        var window = Program.Host(ribbon, 1900, 900);
        await Idle();
        var pictures = new List<(string Name, BitmapSource Bmp)>();
        foreach (var path in PopupSets[set])
        {
            var steps = path.TrimEnd('!').Split('>');
            var tab = definition.Tabs.First(t => definition.Items(t).Any(i => i.Id == steps[0]));
            ribbon.SetContexts(tab.Context is { } c ? [c] : []);
            ribbon.SelectedTab = tab.Id;
            await Idle();
            var item = ribbon.Body!.Items.First(i => i.Item.Id == steps[0]);
            if (item is FieldView field) field.ToggleList();
            else if (item is GalleryView gallery) gallery.OpenAll();
            else ((PressElement)item).Activate(1);
            await Idle();
            for (var level = 1; level < steps.Length; level++)
            {
                Descendants(ribbon.Host.Popups.ContentAt(level - 1)).OfType<MenuRow>().First(r => r.Entry.Id == steps[level]).OpenSub(false);
                await Idle();
            }
            if (path.EndsWith('!')) Descendants(ribbon.Host.Popups.ContentAt(0)).OfType<ColorPanel>().First().ShowMixer();
            // the faces of a font list are opened in idle moments
            for (var i = 0; i < 12; i++) await Idle();
            Program.Check(ribbon.Host.Popups.Depth == steps.Length, path + " opens");
            pictures.Add((path, Picture(ribbon.Host.Popups.FrameAt(steps.Length - 1), dpi, PopupStack.ShadowRoom)));
            ribbon.Host.Popups.CloseAll();
            await Idle();
        }
        window.Close();
        Flow(pictures, $"popups-{set}-{theme}-{language}@{dpi * 100:0}.png", dpi, 1500);
    }

    private static IEnumerable<DependencyObject> Descendants(DependencyObject d)
    {
        for (var i = 0; i < VisualTreeHelper.GetChildrenCount(d); i++)
        {
            var c = VisualTreeHelper.GetChild(d, i);
            yield return c;
            foreach (var x in Descendants(c)) yield return x;
        }
    }

    private static void Flow(List<(string Name, BitmapSource Bmp)> pictures, string file, double dpi, double width)
    {
        // tallest first, so the rows fill well
        var rows = new List<(double Y, double Height)>();
        var at = new List<(BitmapSource Bmp, string Name, Point P)>();
        double x = 8, y = 8, h = 0;
        foreach (var (name, bmp) in pictures.OrderByDescending(static p => p.Bmp.Height))
        {
            if (x + bmp.Width > width)
            {
                x = 8;
                y += h + 14;
                h = 0;
            }
            at.Add((bmp, name, new Point(x, y)));
            x += bmp.Width + 4;
            h = Math.Max(h, bmp.Height);
        }
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen())
        {
            dc.DrawRectangle((Brush)Application.Current.FindResource("Brush.Bg"), null, new Rect(0, 0, width, y + h + 20));
            foreach (var (bmp, name, p) in at)
            {
                dc.DrawImage(bmp, new Rect(p, new Size(bmp.Width, bmp.Height)));
                dc.DrawText(Txt.Make(name, 9, (Brush)Application.Current.FindResource("Brush.TextFaint"), new TextScale(dpi, TextFormattingMode.Ideal)), new Point(p.X + 16, p.Y + bmp.Height - 13));
            }
        }
        var result = new RenderTargetBitmap((int)(width * dpi), (int)((y + h + 20) * dpi), 96 * dpi, 96 * dpi, PixelFormats.Pbgra32);
        result.Render(visual);
        Program.SavePng(result, file);
    }

    /// <summary>All tabs of one ribbon below each other, as they look in a window of that width.</summary>
    private static async Task Tabs(string theme, string language, double width, double dpi, string which)
    {
        AppTheme.Use(theme);
        OfficeMotion.Enabled = static () => false;
        var labels = RibbonDemo.LabelsOf(language);
        var definition = DefinitionOf(which);
        var ribbon = new RibbonView(definition, new RibbonDemo(labels), labels);
        ribbon.Memory.Fonts.AddRange(["Georgia", "Consolas"]);
        ribbon.VerticalAlignment = VerticalAlignment.Top;
        TextOptions.SetTextFormattingMode(ribbon, TextFormattingMode.Display); // as the app's window does
        var window = Program.Host(ribbon, width, 400);
        await Idle();
        var pictures = new List<BitmapSource>();
        foreach (var tab in definition.Tabs)
        {
            ribbon.SetContexts(tab.Context is { } c ? [c] : []);
            ribbon.SelectedTab = tab.Id;
            await Idle();
            pictures.Add(Picture(ribbon, dpi));
        }
        window.Close();
        SaveColumn(pictures, $"{which}-{theme}-{language}-{width:0}@{dpi * 100:0}.png", dpi);
    }

    private static async Task Idle() => await Application.Current.Dispatcher.InvokeAsync(static () => { }, DispatcherPriority.ContextIdle);

    private static RenderTargetBitmap Picture(FrameworkElement el, double dpi, Thickness around = default)
    {
        el.UpdateLayout();
        var bmp = new RenderTargetBitmap((int)Math.Ceiling((el.ActualWidth + around.Left + around.Right) * dpi), (int)Math.Ceiling((el.ActualHeight + around.Top + around.Bottom) * dpi), 96 * dpi, 96 * dpi, PixelFormats.Pbgra32);
        bmp.Render(el);
        return bmp;
    }

    private static void SaveColumn(List<BitmapSource> pictures, string file, double dpi)
    {
        const int gap = 14;
        var visual = new DrawingVisual();
        double y = 0, w = pictures.Max(static p => p.Width);
        using (var dc = visual.RenderOpen())
        {
            dc.DrawRectangle((Brush)Application.Current.FindResource("Brush.Bg"), null, new Rect(0, 0, w, pictures.Sum(static p => p.Height + gap)));
            foreach (var p in pictures)
            {
                dc.DrawImage(p, new Rect(0, y, p.Width, p.Height));
                y += p.Height + gap;
            }
        }
        var bmp = new RenderTargetBitmap((int)(w * dpi), (int)(y * dpi), 96 * dpi, 96 * dpi, PixelFormats.Pbgra32);
        bmp.Render(visual);
        Program.SavePng(bmp, file);
    }

    /// <summary>Every icon at 16, 20 and 24 px as the screen shows them at 100 %, 125 % and 150 %, and once enlarged.</summary>
    private static void Icons()
    {
        foreach (var theme in new[] { "aurora", "daylight" })
        {
            AppTheme.Use(theme);
            var names = IconSet.All.Keys.ToList();
            Sheet($"icons-{theme}-large.png", names, 14, 86, 1, static _ => [48]);
            Sheet($"icons-{theme}-100.png", names, 14, 86, 1, static _ => [16, 20, 24]);
        }
    }

    private static void Sheet(string file, List<string> names, int columns, double cell, double dpi, Func<string, double[]> sizes)
    {
        var skinHost = new FrameworkElement();
        Skin.Follow(skinHost);
        var skin = Skin.Of(skinHost);
        var rows = (names.Count + columns - 1) / columns;
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen())
        {
            dc.DrawRectangle(skin.Strip, null, new Rect(0, 0, columns * cell, rows * cell));
            var scale = new TextScale(dpi, TextFormattingMode.Ideal);
            for (var i = 0; i < names.Count; i++)
            {
                double x = i % columns * cell, y = i / columns * cell, at = x + 6;
                foreach (var s in sizes(names[i]))
                {
                    IconArt.Draw(dc, names[i], new Point(at, y + 8 + (sizes(names[i]).Length > 1 ? 24 - s : 0)), s, skin, dpi);
                    at += s + 6;
                }
                Txt.Line(dc, Txt.Make(names[i], 9, skin.Dim, scale, maxWidth: cell - 6), x + 5, y + cell - 14, scale);
            }
        }
        var bmp = new RenderTargetBitmap((int)(columns * cell * dpi), (int)(rows * cell * dpi), 96 * dpi, 96 * dpi, PixelFormats.Pbgra32);
        bmp.Render(visual);
        Program.SavePng(bmp, file);
    }
}
