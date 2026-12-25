using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>A theme whose accent is nearly white: what is selected still shows on white cells and pages.</summary>
public class LightAccentTests
{
    internal static ResourceDictionary Accents()
    {
        var d = new ResourceDictionary();
        d["Brush.Accent"] = Skin.Solid(Color.FromRgb(0xF4, 0xF4, 0xF5));
        d["Brush.AccentSoft"] = Skin.Solid(Color.FromArgb(0x26, 0xFF, 0xFF, 0xFF));
        d["Brush.Text"] = Skin.Solid(Color.FromRgb(0xF4, 0xF4, 0xF5)); // the views notice another theme by its text color
        d["Brush.AccentOnPaper"] = Skin.Solid(Color.FromRgb(0x3F, 0x3F, 0x46));
        return d;
    }

    [Fact]
    public void SelectedCellsShow() => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness(BetterNotepad.Sheet.Workbook.New(BetterNotepad.Sheet.SheetCulture.English), dark: true);
        h.View.Resources.MergedDictionaries.Add(Accents());
        h.Select("B2:C5");
        GridHarness.Arrange(h.View, 1000, 640);
        var surface = h.View.Surface;
        var picture = GridHarness.Draw(surface, 1000, 600);
        int left = (int)surface.Layout.HeadingWidth, top = (int)surface.Layout.HeadingHeight;
        static int P(int x) => (int)GridHarness.Px(x);
        static int Dark(uint p) => 255 * 3 - (int)((p >> 16 & 255) + (p >> 8 & 255) + (p & 255));
        Assert.True(Dark(GridHarness.Pixel(picture, left + P(64 + 30), top + P(20 + 30))) > 45, "the selected cells are tinted");
        Assert.Equal(0, Dark(GridHarness.Pixel(picture, left + P(64 * 4 + 30), top + P(20 * 8 + 10))));
        // somewhere across the left edge of the selection there is the dark frame
        Assert.Contains(Enumerable.Range(left + P(58), P(12)), x => Dark(GridHarness.Pixel(picture, x, top + P(20 + 30))) > 450);
    });

    [Fact]
    public void ThePageHasItsOwnAccentAndADarkPageTheThemes() => GridHarness.OnUi(() =>
    {
        var el = new FrameworkElement { Resources = Accents() };
        Skin.Follow(el);
        var skin = Skin.Of(el);
        Assert.Equal(Color.FromRgb(0x3F, 0x3F, 0x46), Skin.ColorOf(skin.On(Colors.White).Accent));
        Assert.Same(skin, skin.On(Color.FromRgb(0x18, 0x1B, 0x25)));
        Assert.Same(skin.On(Colors.White), skin.On(Colors.White));
    });
}
