using System.Globalization;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;

namespace BetterNotepad.Office.Tests.Ribbon;

/// <summary>How the ribbon fits into any width, what it builds and asks for, and that it lets go of everything.</summary>
[Collection(RibbonUi.Name)]
public sealed class RibbonLayoutTests
{
    private static readonly string[] Languages = ["pl", "en"];

    internal static RibbonLabels Labels(string language) => new()
    {
        Culture = CultureInfo.GetCultureInfo(language == "pl" ? "pl-PL" : "en-US"),
        Text = key => RibbonTexts.All.TryGetValue(key, out var t) ? language == "pl" ? t.Pl : t.En : null,
    };

    /// <summary>Everything can be used; counts what is asked for.</summary>
    internal sealed class Commands : IRibbonCommands
    {
        public List<string> Asked { get; } = [];
        public HashSet<string> On { get; } = [];
        public List<(string Id, object? Value)> Ran { get; } = [];

        public RibbonState State(string id)
        {
            Asked.Add(id);
            return new RibbonState(true, On.Contains(id), id.EndsWith(".size", StringComparison.Ordinal) ? 11.0 : null);
        }

        public void Execute(string id, object? value) => Ran.Add((id, value));
        public IReadOnlyList<RibbonChoice> Choices(string id) => [.. Enumerable.Range(1, 12).Select(static i => new RibbonChoice(i, "Choice " + i))];
        public void Preview(string id, object? value) { }
    }

    internal static RibbonView View(string ribbon, string language, double width, Commands? commands = null)
    {
        var v = new RibbonView(RibbonDefinitionTests.Get(ribbon), commands ?? new Commands(), Labels(language));
        Lay(v, width);
        return v;
    }

    internal static void Lay(RibbonView v, double width)
    {
        v.Measure(new Size(width, 400));
        v.Arrange(new Rect(0, 0, width, v.DesiredSize.Height));
        v.UpdateLayout();
    }

    [Fact]
    public void Least_important_groups_shrink_first_and_step_by_step()
    {
        double[][] widths = [[100, 60, 30], [100, 60, 30], [100, 60, 30]];
        int[] ranks = [2, 1, 1];
        Assert.Equal([0, 0, 0], AdaptivePlan.Fit(300, widths, ranks));
        Assert.Equal([0, 0, 1], AdaptivePlan.Fit(299, widths, ranks)); // equal ranks: from the right
        Assert.Equal([0, 1, 1], AdaptivePlan.Fit(220, widths, ranks));
        Assert.Equal([1, 1, 1], AdaptivePlan.Fit(180, widths, ranks)); // all one step before any goes two
        Assert.Equal([1, 1, 2], AdaptivePlan.Fit(150, widths, ranks));
        Assert.Equal([2, 2, 2], AdaptivePlan.Fit(10, widths, ranks));
    }

    [Theory]
    [InlineData("word", "pl")]
    [InlineData("word", "en")]
    [InlineData("sheet", "pl")]
    [InlineData("sheet", "en")]
    [InlineData("slides", "pl")]
    [InlineData("slides", "en")]
    public void Nothing_is_clipped_or_overlaps_between_700_and_3000(string ribbon, string language) => Sta.Run(() =>
    {
        var v = View(ribbon, language, 3000);
        var problems = new List<string>();
        foreach (var tab in v.Definition.Tabs)
        {
            v.SetContexts(tab.Context is { } c ? [c] : []);
            v.SelectedTab = tab.Id;
            for (double width = 3000; width >= 700; width -= width > 1400 ? 97 : 23)
            {
                Lay(v, width);
                var at = $"{tab.Id} at {width}";
                double x = 0;
                foreach (var g in v.Body!.Groups)
                {
                    if (g.Visibility != Visibility.Visible) problems.Add(at + ": group hidden " + g.Group.Id);
                    x += g.GroupWidth;
                    if (g.Layout is not { IsButton: false } layout) continue;
                    // items inside their group, not over each other
                    var boxes = g.Children.Where(static p => !p.At.IsEmpty).Select(static p => p.At).ToList();
                    foreach (var b in boxes)
                        if (b.Left < 0 || b.Right > g.GroupWidth + 0.01 || b.Top < 0 || b.Bottom > GroupLayout.ContentHeight + 0.01) problems.Add($"{at}: {g.Group.Id} sticks out {b}");
                    for (var i = 0; i < boxes.Count; i++)
                        for (var j = i + 1; j < boxes.Count; j++)
                            if (Rect.Intersect(boxes[i], boxes[j]) is { IsEmpty: false, Width: > 0.01, Height: > 0.01 }) problems.Add($"{at}: {g.Group.Id} overlap {boxes[i]} {boxes[j]}");
                    // labels have the room they need
                    foreach (var p in layout.Items)
                        if (p.Box.Width + 0.01 < GroupLayout.ItemWidth(p.Item, p.Mode, v.Labels, v.Scale, p.LabelWidth) && p.Mode != ItemMode.Gallery) problems.Add($"{at}: {p.Item.Id} is too narrow");
                    if (Txt.Width(v.Labels[g.Group.Id], Txt.Small, v.Scale) + (g.Group.Launcher is null ? 0 : 20) > g.GroupWidth) problems.Add($"{at}: title of {g.Group.Id} is cut");
                }
                if (x > width) problems.Add($"{at}: {x} wide");
                var tabs = v.Strip.Tabs.Where(static t => t.Visibility == Visibility.Visible).Select(static t => t.DesiredSize.Width).Sum();
                if (tabs > width - 100) problems.Add($"{at}: tabs {tabs} wide");
            }
        }
        Assert.Empty(problems.Distinct().Take(12).ToList());
    });

    [Fact]
    public void Rows_keep_their_labels_until_everything_shrinks_to_icons() => Sta.Run(() =>
    {
        foreach (var ribbon in new[] { "word", "sheet", "slides" })
            foreach (var g in RibbonDefinitionTests.Get(ribbon).Tabs.SelectMany(static t => t.Groups))
            {
                var steps = GroupLayout.Steps(g, Labels("pl"), new TextScale(1, TextFormattingMode.Ideal));
                // within one step a column is either all text or all icons
                foreach (var column in steps.SelectMany(static s => s.Items.Where(static p => p.Mode is ItemMode.Medium or ItemMode.Small && !p.Item.IconOnly && p.Box.Height < 27).GroupBy(p => (s, p.Box.X))))
                    if (g.Blocks.All(static b => b is not RowsBlock)) Assert.True(column.Select(static p => p.Mode).Distinct().Count() == 1, g.Id + ": " + string.Join(", ", column.Select(static p => p.Item.Id + " " + p.Mode)));
                Assert.True(steps.Distinct().Zip(steps.Distinct().Skip(1)).All(static p => p.First.Width > p.Second.Width + 6), g.Id);
            }
    });

    [Fact]
    public void Below_all_groups_as_buttons_the_rest_goes_behind_a_button() => Sta.Run(() =>
    {
        foreach (var language in Languages)
        {
            var v = View("sheet", language, 320);
            Assert.Contains(v.Body!.Groups, static g => g.Visibility != Visibility.Visible);
            Assert.True(v.Body.Groups.Where(static g => g.Visibility == Visibility.Visible).Sum(static g => g.GroupWidth) <= 320);
            Assert.Contains(v.Strip.Tabs, static t => t.Visibility != Visibility.Visible);
            Assert.Contains(v.Strip.Tabs, t => t.Tab.Id == v.SelectedTab && t.Visibility == Visibility.Visible);
        }
    });

    [Fact]
    public void Only_the_shown_tab_exists_and_only_its_commands_are_asked() => Sta.Run(() =>
    {
        var c = new Commands();
        var v = View("word", "en", 1900, c);
        var home = v.Definition.Tabs[0];
        Assert.All(v.Body!.Items, i => Assert.True(v.Definition.Items(home).Contains(i.Item) || home.Groups.Any(g => g.Launcher == i.Item.Id)));
        c.Asked.Clear();
        v.RefreshNow();
        Assert.Contains("word.bold", c.Asked);
        Assert.DoesNotContain("word.footnote", c.Asked);
        Assert.True(c.Asked.Count < 90, $"{c.Asked.Count} questions for one refresh");
        v.SelectedTab = "word.tab.references";
        Lay(v, 1900);
        c.Asked.Clear();
        v.RefreshNow();
        Assert.Contains("word.footnote", c.Asked);
        Assert.DoesNotContain("word.bold", c.Asked);
    });

    [Fact]
    public void Refresh_repaints_only_what_changed() => Sta.Run(() =>
    {
        var c = new Commands();
        var v = View("word", "en", 1900, c);
        Render(v);
        var bold = (ButtonView)v.Body!.Items.First(static i => i.Item.Id == "word.bold");
        var italic = (ButtonView)v.Body.Items.First(static i => i.Item.Id == "word.italic");
        Assert.True(bold.IsArrangeValid && italic.IsArrangeValid);
        v.RefreshNow();
        Assert.True(bold.IsArrangeValid);
        c.On.Add("word.bold");
        v.RefreshNow();
        // InvalidateVisual marks the element for arranging; that is how a repaint shows from outside
        Assert.False(bold.IsArrangeValid);
        Assert.True(italic.IsArrangeValid);
    });

    [Fact]
    public void Contextual_tabs_come_and_go_and_the_tab_before_returns() => Sta.Run(() =>
    {
        var v = View("word", "en", 1900);
        v.SelectedTab = "word.tab.insert";
        v.SetContexts(["table"]);
        Assert.Equal("word.tab.insert", v.SelectedTab);
        Assert.Contains(v.Strip.Tabs, static t => t.Tab.Context == "table");
        v.SetContexts(["table"], open: "table");
        Assert.Equal("word.tab.table", v.SelectedTab);
        v.SetContexts([]);
        Assert.Equal("word.tab.insert", v.SelectedTab);
        Assert.DoesNotContain(v.Strip.Tabs, static t => t.Tab.Context is not null);
    });

    [Fact]
    public void Collapsed_it_is_only_the_tab_row() => Sta.Run(() =>
    {
        var v = View("word", "en", 1200);
        var changed = 0;
        v.CollapsedChanged += () => changed++;
        var full = v.DesiredSize.Height;
        v.IsCollapsed = true;
        Lay(v, 1200);
        Assert.Null(v.Body);
        Assert.InRange(v.DesiredSize.Height, RibbonView.TabsHeight + 1, RibbonView.TabsHeight + 1.99); // whole pixels of the screen
        v.TabPressed(v.Definition.Tabs[1]);
        Lay(v, 1200);
        Assert.True(v.IsOverlayOpen);
        Assert.NotNull(v.Body);
        Assert.Equal(RibbonView.TabsHeight + 1, v.DesiredSize.Height); // the tools lie over the document, it does not move
        v.TabPressed(v.Definition.Tabs[1]);
        Assert.False(v.IsOverlayOpen);
        v.IsCollapsed = false;
        Lay(v, 1200);
        Assert.Equal(full, v.DesiredSize.Height);
        Assert.Equal(2, changed);
    });

    [Fact]
    public void A_dropped_tab_and_a_dropped_ribbon_are_collected() => Sta.Run(() =>
    {
        var commands = new Commands(); // lives on, as the document does
        var labels = Labels("pl");
        var (view, body, item) = Make(commands, labels);
        Collect();
        Assert.False(body.IsAlive, "the tools of the tab before are still there");
        Assert.False(item.IsAlive, "a button of the tab before is still there");
        Assert.False(view.IsAlive, "the ribbon is still there");

        [MethodImpl(MethodImplOptions.NoInlining)]
        static (WeakReference, WeakReference, WeakReference) Make(Commands commands, RibbonLabels labels)
        {
            var v = new RibbonView(WordRibbon.Definition, commands, labels);
            Lay(v, 1500);
            var body = new WeakReference(v.Body);
            var item = new WeakReference(v.Body!.Items.First());
            v.SelectedTab = "word.tab.view";
            Lay(v, 1500);
            return (new WeakReference(v), body, item);
        }
    });

    internal static void Collect()
    {
        // layout and focus leave work behind that holds the elements until it ran
        for (var i = 0; i < 3; i++)
        {
            System.Windows.Threading.Dispatcher.CurrentDispatcher.Invoke(static () => { }, System.Windows.Threading.DispatcherPriority.SystemIdle);
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
        GC.Collect();
    }

    private static void Render(Visual v) => new System.Windows.Media.Imaging.RenderTargetBitmap(1900, 130, 96, 96, PixelFormats.Pbgra32).Render(v);

    /// <summary>To look at: tabs of the spreadsheet's ribbon as they are drawn, in a dark and the light theme.</summary>
    [Theory]
    [InlineData("aurora", "pl")]
    [InlineData("graphite", "en")]
    [InlineData("daylight", "pl")]
    public void Pictures_of_the_spreadsheet_tabs(string theme, string language) => Sta.Run(() =>
    {
        var look = WordViews.TestTheme.Of(BetterNotepad.UI.Themes.Palettes.ById(theme));
        foreach (var tab in new[] { "sheet.tab.data", "sheet.tab.review" })
        {
            var v = View("sheet", language, 1500);
            v.TabPressed(v.Definition.Tabs.First(t => t.Id == tab));
            var ground = new System.Windows.Controls.Border { Resources = look, Child = v };
            ground.SetResourceReference(System.Windows.Controls.Border.BackgroundProperty, "Brush.Bg");
            Skin.Follow(ground);
            Grid.GridHarness.Save(Grid.GridHarness.Draw(ground, 1500, 140, 144), $"ribbon-{tab.Split('.')[^1]}-{theme}-{language}");
        }
    });
}
