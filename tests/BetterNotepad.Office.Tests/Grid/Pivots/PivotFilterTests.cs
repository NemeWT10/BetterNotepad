using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf;
using BetterNotepad.Sheet.Wpf.Pivoting;

namespace BetterNotepad.Office.Tests.Grid.Pivots;

/// <summary>The list behind the arrow of a field, without a workbook: what it shows, finds and gives back.</summary>
public sealed class PivotFilterTests
{
    private sealed class Asked
    {
        public PivotTable Table = PivotSales.Table().Place(PivotSales.Region, PivotAxis.Row).Place(PivotSales.City, PivotAxis.Row).Place(PivotSales.Seller, PivotAxis.Page).Place(PivotSales.Date, PivotAxis.Column).AddValue(PivotSales.Amount);
        public List<string> Log = [];

        public PivotFilterPopup Open(bool polish = true, params int[] fields) => new(SheetLabels.In(polish), Table, fields, new Border(), default)
        {
            Apply = (change, action) =>
            {
                Table = change(Table);
                Log.Add(action);
            },
            Ask = (field, kind) => Log.Add($"{field} {kind}"), MoreSorting = field => Log.Add("sort " + field),
        };
    }

    private static IReadOnlyList<string> Visible(PivotTable t, int field) => [.. t.ItemsOf(field).Where(static i => i.Shown).Select(static i => i.Text)];

    [Fact]
    public void CheckMarksSearchAndSorting() => GridHarness.OnUi(() =>
    {
        var a = new Asked();
        var p = a.Open(fields: [PivotSales.Region, PivotSales.City]);
        Assert.Equal(4, p.Shown.Count);
        p.Shown[1].IsChecked = false;
        p.Accept();
        Assert.Equal(3, Visible(a.Table, PivotSales.Region).Count);
        // what is found replaces the choice
        p = a.Open(fields: PivotSales.City);
        p.Find("kr");
        p.Accept();
        Assert.Equal(["Kraków"], Visible(a.Table, PivotSales.City));
        // everything checked again: no filter is left
        p = a.Open(fields: PivotSales.City);
        foreach (var e in p.Shown) e.IsChecked = true;
        p.Accept();
        Assert.False(a.Table.IsFiltered(PivotSales.City));
        // the keyboard in the search field
        p = a.Open(fields: PivotSales.City);
        Assert.True(p.WalkKey(Key.Down));
        Assert.True(p.WalkKey(Key.Space));
        p.Accept();
        Assert.Equal(7, Visible(a.Table, PivotSales.City).Count);
    });

    [Fact]
    public void APageFilterIsAPlainList() => GridHarness.OnUi(() =>
    {
        var a = new Asked();
        var p = a.Open(fields: PivotSales.Seller);
        p.Pick("Celina");
        p.Accept();
        Assert.Equal("Celina", a.Table.ItemText(PivotSales.Seller, a.Table.PageFields[0].Item));
        p = a.Open(fields: PivotSales.Seller);
        p.Pick(null);
        p.Accept();
        Assert.Equal(-1, a.Table.PageFields[0].Item);
    });

    [Fact]
    public void FiltersThatNeedNoNumberAreSetAtOnce() => GridHarness.OnUi(() =>
    {
        var a = new Asked();
        var p = a.Open(fields: PivotSales.Date);
        var kinds = PivotHarness.Items(p.KindMenu().Items.Cast<object>()).Select(PivotHarness.Header).ToList();
        Assert.Contains("Bieżący kwartał", kinds);
        Assert.Contains("Kwartał 3", kinds);
        Assert.Contains("listopad", kinds);
        p.Take(PivotFilterKind.LastMonth);
        Assert.Equal(PivotFilterKind.LastMonth, a.Table.Filters[0].Kind);
        a.Open(fields: PivotSales.City).Take(PivotFilterKind.CaptionContains);
        Assert.Equal($"{PivotSales.City} CaptionContains", a.Log[^1]);
        Assert.DoesNotContain("Dzisiaj", PivotHarness.Items(a.Open(fields: PivotSales.City).KindMenu().Items.Cast<object>()).Select(PivotHarness.Header));
    });

    [Theory]
    [InlineData("Daylight")]
    [InlineData("Graphite")]
    [InlineData("Aurora")]
    public void Pictures(string theme) => GridHarness.OnUi(() =>
    {
        var a = new Asked();
        foreach (var (name, fields) in new[] { ("axis", new[] { PivotSales.Region, PivotSales.City }), ("page", [PivotSales.Seller]), ("dates", [PivotSales.Date]) })
        {
            var p = a.Open(theme != "Graphite", fields);
            var page = p.Page;
            ((ContentControl)page.Parent).Content = null;
            var frame = BetterNotepad.Sheet.Wpf.Controls.Kit.Panel(page, 6);
            frame.Width = 296;
            var host = new DockPanel { Children = { frame } };
            host.Resources.MergedDictionaries.Add(PivotSales.Theme(theme));
            host.SetResourceReference(Panel.BackgroundProperty, "Brush.Bg");
            if (name == "axis") p.Shown[2].IsChecked = false;
            GridHarness.Save(GridHarness.Draw(host, 320, name == "page" ? 370 : 520, 144), $"pivot-filter-{theme}-{name}");
        }
    });
}
