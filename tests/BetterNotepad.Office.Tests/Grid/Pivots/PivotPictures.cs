using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf;

namespace BetterNotepad.Office.Tests.Grid.Pivots;

/// <summary>Pictures of every part in three themes, both languages, 100 % and 150 %, to look at.</summary>
public sealed class PivotPictures
{
    /// <summary>Theme, language and scale go together, so that three rounds show all of them.</summary>
    public static TheoryData<string, bool, double> Rounds => new() { { "Daylight", true, 96 }, { "Graphite", false, 144 }, { "Aurora", true, 144 } };

    private static PivotTable Rich(PivotTable t) => PivotHarness.Usual(t).Place(PivotSales.Seller, PivotAxis.Page).ShowItems(PivotSales.Product, t.ItemsOf(PivotSales.Product).Take(4).Select(static i => i.Item).ToHashSet());

    [Theory, MemberData(nameof(Rounds))]
    public void TheSheet(string theme, bool polish, double dpi) => GridHarness.OnUi(() =>
    {
        using var h = new PivotHarness(arrange: Rich, polish: polish, dark: theme != "Daylight", theme: theme);
        void Save(string name) => GridHarness.Save(GridHarness.Draw(h.Sheet, 1200, 640, dpi), $"pivot-{name}-{theme}");
        h.Sheet.Surface.WaitsForObjects = true;
        h.AtItem(PivotSales.Region, "Wschód");
        Save("sheet");
        h.Run("sheet.pivot.style", "PivotStyleMedium10");
        h.Run("sheet.pivot.form.set", "tabular");
        Save("tabular");
        h.Run("sheet.pivot.form.set", "outline");
        h.Run("sheet.pivot.style", "PivotStyleDark3");
        h.Sheet.DarkSheet = theme != "Daylight";
        Save("outline-dark");
        h.Sheet.DarkSheet = false;
        h.Sheet.Undo();
        h.AtValue();
        h.Sheet.AddSlicers([PivotSales.Region], timeline: false);
        h.AtValue();
        h.Sheet.AddSlicers([PivotSales.Date], timeline: true);
        Save("slicers");
        h.AtValue().Run("sheet.pivot.chart");
        Save("chart");
        // empty
        using var empty = new PivotHarness(arrange: static t => t, polish: polish, dark: theme != "Daylight", theme: theme);
        empty.Sheet.Selection!.Select(empty.Book.Pivot(empty.Key)!.Range.TopLeft);
        GridHarness.Save(GridHarness.Draw(empty.Sheet, 1200, 640, dpi), $"pivot-empty-{theme}");
    });

    [Theory, MemberData(nameof(Rounds))]
    public void TheRibbon(string theme, bool polish, double dpi) => GridHarness.OnUi(() =>
    {
        using var h = new PivotHarness(arrange: Rich, polish: polish, theme: theme);
        h.AtItem(PivotSales.Region, "Wschód");
        var labels = new RibbonLabels { Text = k => RibbonTexts.All.TryGetValue(k, out var t) ? polish ? t.Pl : t.En : null, Culture = System.Globalization.CultureInfo.GetCultureInfo(polish ? "pl-PL" : "en-US") };
        foreach (var (tab, context) in new[] { ("sheet.tab.insert", ""), ("sheet.tab.pivot", "pivot"), ("sheet.tab.pivotdesign", "pivot"), ("sheet.tab.slicer", "slicer"), ("sheet.tab.timeline", "timeline") })
        {
            if (context == "slicer") h.Sheet.AddSlicers([PivotSales.Region], timeline: false);
            if (context == "timeline")
            {
                h.AtValue();
                h.Sheet.AddSlicers([PivotSales.Date], timeline: true);
            }
            var ribbon = new RibbonView(SheetRibbon.Definition, h.Commands, labels);
            ribbon.SetContexts(context.Length > 0 ? [context] : []);
            ribbon.SelectedTab = tab;
            var host = new DockPanel { Children = { ribbon } };
            host.Resources.MergedDictionaries.Add(PivotSales.Theme(theme));
            foreach (var width in new[] { 1500, 1000 }) GridHarness.Save(GridHarness.Draw(host, width, 150, dpi), $"pivot-ribbon-{tab[10..]}-{width}-{theme}");
            host.Children.Clear();
        }
    });

    [Theory, MemberData(nameof(Rounds))]
    public void TheForms(string theme, bool polish, double dpi) => GridHarness.OnUi(() =>
    {
        using var h = new PivotHarness(arrange: Rich, polish: polish, theme: theme);
        var i = 0;
        void Save(string name)
        {
            GridHarness.Pump();
            var panel = PopupStack.Frame(h.Sheet.PanelOf(h.Sheet.LastForm!), 14);
            panel.HorizontalAlignment = HorizontalAlignment.Left;
            panel.VerticalAlignment = VerticalAlignment.Top;
            var host = new DockPanel { LastChildFill = false, Children = { panel } };
            Skin.Follow(host);
            host.Resources.MergedDictionaries.Add(PivotSales.Theme(theme));
            host.SetResourceReference(Panel.BackgroundProperty, "Brush.Bg");
            Skin.Follow(host);
            host.Measure(new Size(2000, 2000));
            var size = panel.DesiredSize;
            GridHarness.Save(GridHarness.Draw(host, Math.Ceiling(size.Width), Math.Ceiling(size.Height), dpi), $"pivot-form-{++i:00}-{name}-{theme}");
            host.Children.Clear();
        }
        h.AtItem(PivotSales.Region, "Wschód");
        h.Sheet.OpenPivotField(PivotSales.Region);
        Save("field");
        // a refusal of several lines
        h.Sheet.OpenPivotField(PivotSales.Region);
        var form = h.Sheet.PanelOf(h.Sheet.LastForm!);
        var frame = PopupStack.Frame(form, 14);
        var problem = new DockPanel { LastChildFill = false, Children = { frame } };
        problem.Resources.MergedDictionaries.Add(PivotSales.Theme(theme));
        problem.SetResourceReference(Panel.BackgroundProperty, "Brush.Bg");
        Skin.Follow(problem);
        problem.Measure(new Size(2000, 2000));
        var before = form.DesiredSize;
        form.Say(h.Sheet.Explain(new PivotException(PivotRefusal.CalculatedItemPlace, name: "Region")));
        problem.Measure(new Size(2000, 2000));
        problem.UpdateLayout();
        Assert.Equal(before.Width, form.DesiredSize.Width);
        Assert.True(form.DesiredSize.Height > before.Height + 40, "all of the refusal has room");
        GridHarness.Save(GridHarness.Draw(problem, Math.Ceiling(frame.DesiredSize.Width), Math.Ceiling(frame.DesiredSize.Height), dpi), $"pivot-form-00-refusal-{theme}");
        problem.Children.Clear();
        h.AtValue();
        for (var page = 0; page < 3; page++)
        {
            h.Sheet.OpenPivotValue(0, page, PivotShowAs.Difference);
            Save("value" + page);
        }
        for (var page = 0; page < 6; page++)
        {
            h.Sheet.OpenPivotOptions(page);
            Save("options" + page);
        }
        h.Sheet.OpenPivotSort(PivotSales.City);
        Save("sort");
        h.Sheet.OpenPivotCondition(PivotSales.City, PivotFilterKind.CaptionContains);
        Save("label");
        h.Sheet.OpenPivotCondition(PivotSales.City, PivotFilterKind.ValueBetween);
        Save("value");
        h.Sheet.OpenPivotCondition(PivotSales.City, PivotFilterKind.Count);
        Save("top");
        h.Sheet.OpenPivotCalculatedField();
        Save("calculated");
        h.Sheet.OpenPivotSource();
        Save("source");
        h.Sheet.OpenPivotMove();
        Save("move");
        h.Sheet.OpenPivotPages();
        Save("pages");
        h.Sheet.OpenSlicers(timeline: false);
        Save("slicers");
        h.Sheet.AddSlicers([PivotSales.Region], timeline: false);
        h.Sheet.OpenSlicerSettings();
        Save("slicersettings");
        h.Sheet.OpenSlicerConnections();
        Save("connections");
        h.Sheet.ShowSheet(h.Data);
        h.Sheet.Selection!.Select(new CellRef(3, 3));
        h.Sheet.OpenPivotCreate();
        Save("create");
        h.Sheet.OpenPivotSuggestions();
        Save("suggest");
        using var dates = new PivotHarness(arrange: static t => t.Place(PivotSales.Date, PivotAxis.Row).AddValue(PivotSales.Amount), polish: polish, theme: theme);
        dates.At(static c => c is { Kind: PivotCellKind.RowItem, IsTotal: false });
        dates.Sheet.GroupPivot();
        (h.Sheet.LastForm, i) = (dates.Sheet.LastForm, i);
        Save("dates");
    });
}
