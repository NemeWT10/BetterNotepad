using System.Globalization;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Icons;
using BetterNotepad.Office.Wpf.Ribbon;

namespace BetterNotepad.Office.Tests.Ribbon;

/// <summary>Key tips, numbers with units, colors, moving with the arrows, icons and little drawings.</summary>
[Collection(RibbonUi.Name)]
public sealed class RibbonPartsTests
{
    [Theory]
    [InlineData("word", true)]
    [InlineData("word", false)]
    [InlineData("sheet", true)]
    [InlineData("sheet", false)]
    [InlineData("slides", true)]
    [InlineData("slides", false)]
    public void Key_tips_are_unique_and_none_begins_another(string ribbon, bool polish)
    {
        var d = RibbonDefinitionTests.Get(ribbon);
        string L(string id) => RibbonTexts.All[RibbonTexts.Prefix + id] is var t && polish ? t.Pl : t.En;
        foreach (var labels in d.Tabs.Select(t => d.Items(t).Select(i => L(i.Id)).ToList()).Append([.. d.Tabs.Select(t => L(t.Id))]))
        {
            var tips = KeyTips.Assign(labels);
            Assert.All(tips, static t => Assert.True(t.Length is 1 or 2 && t.All(static c => char.IsAsciiLetterUpper(c) || char.IsAsciiDigit(c)), "tip " + t));
            Assert.Equal(tips.Length, tips.Distinct().Count());
            Assert.DoesNotContain(tips, a => tips.Any(b => b != a && b.StartsWith(a, StringComparison.Ordinal)));
        }
    }

    [Theory]
    [InlineData("1,5 cm", RibbonUnit.Centimeters, 42.52)]
    [InlineData("1.5", RibbonUnit.Centimeters, 42.52)]
    [InlineData("15 mm", RibbonUnit.Points, 42.52)]
    [InlineData("12 pkt", RibbonUnit.Centimeters, 12)]
    [InlineData("12", RibbonUnit.Points, 12)]
    [InlineData("1\"", RibbonUnit.Points, 72)]
    [InlineData("-2", RibbonUnit.Points, -2)]
    [InlineData("85%", RibbonUnit.Percent, 85)]
    [InlineData("1,5", RibbonUnit.Seconds, 1.5)]
    [InlineData("2 min", RibbonUnit.Seconds, 120)]
    [InlineData("1:30", RibbonUnit.Seconds, 90)]
    public void Numbers_are_read_as_people_write_them(string text, RibbonUnit unit, double points) => Assert.Equal(points, Measures.Parse(text, unit)!.Value, 0.01);

    [Theory]
    [InlineData("")]
    [InlineData("abc")]
    [InlineData("3 parsecs")]
    [InlineData("1-2")]
    public void Nonsense_is_no_number(string text) => Assert.Null(Measures.Parse(text, RibbonUnit.Points));

    [Fact]
    public void Shown_numbers_read_back_the_same()
    {
        var labels = new RibbonLabels { Culture = CultureInfo.GetCultureInfo("pl-PL"), Text = static k => RibbonTexts.All.TryGetValue(k, out var t) ? t.Pl : null };
        Assert.Equal("1,25 cm", Measures.Show(35.4331, RibbonUnit.Centimeters, labels));
        Assert.Equal("7,5 pkt", Measures.Show(7.5, RibbonUnit.Points, labels));
        foreach (var unit in new[] { RibbonUnit.Centimeters, RibbonUnit.Points, RibbonUnit.Percent, RibbonUnit.Seconds })
            Assert.Equal(42.52, Measures.Parse(Measures.Show(42.52, unit, labels), unit)!.Value, 0.15);
    }

    [Fact]
    public void Colors_survive_the_mixer()
    {
        for (var i = 0; i < 0xFFFFFF; i += 9973)
        {
            var c = new Rgba((uint)i | 0xFF000000);
            var (h, s, v) = ColorMixer.ToHsv(c);
            Assert.Equal(c, ColorMixer.FromHsv(h, s, v));
        }
    }

    [Fact]
    public void Theme_steps_get_lighter_then_darker_and_differ()
    {
        foreach (var slot in new[] { "lt1", "dk1", "lt2", "dk2", "accent1", "accent4" })
        {
            var c = Theme.Default.Color(slot)!.Value;
            var steps = ColorPanel.Tints(c).Select(t => ColorMath.ExcelTint(c, t)).ToList();
            Assert.Equal(5, steps.Distinct().Count());
            Assert.True(steps.Zip(steps.Skip(1)).All(static p => p.First.Luma > p.Second.Luma), slot);
        }
    }

    [Theory]
    [InlineData(0x12141C)]
    [InlineData(0xFFFFFF)]
    public void Style_names_can_be_read_on_the_ribbon(int ground)
    {
        var g = Color.FromRgb((byte)(ground >> 16), (byte)(ground >> 8), (byte)ground);
        for (var i = 0; i < 0xFFFFFF; i += 99991)
            Assert.True(TextLook.Contrast(TextLook.Readable(Color.FromRgb((byte)(i >> 16), (byte)(i >> 8), (byte)i), g), g) >= 4.4);
    }

    [Fact]
    public void Arrows_go_to_what_lies_straight_ahead()
    {
        Rect[] boxes = [new(0, 0, 50, 66), new(60, 0, 80, 22), new(60, 22, 80, 22), new(60, 44, 80, 22), new(150, 0, 30, 28), new(150, 34, 30, 28)];
        Assert.Equal(2, Spatial.Next(boxes, 0, FocusNavigationDirection.Right)); // from a tall button to the middle row
        Assert.Equal(1, Spatial.Next(boxes, 2, FocusNavigationDirection.Up));
        Assert.Equal(4, Spatial.Next(boxes, 1, FocusNavigationDirection.Right));
        Assert.Equal(5, Spatial.Next(boxes, 4, FocusNavigationDirection.Down));
        Assert.Equal(0, Spatial.Next(boxes, 3, FocusNavigationDirection.Left));
        Assert.Equal(-1, Spatial.Next(boxes, 0, FocusNavigationDirection.Left));
        Assert.Equal(-1, Spatial.Next(boxes, 1, FocusNavigationDirection.Up));
    }

    [Fact]
    public void Lines_of_icons_lie_on_pixels_at_every_size_and_scale()
    {
        foreach (var size in new[] { 16.0, 20, 24, 26 })
            foreach (var dpi in new[] { 1, 1.25, 1.5, 1.75, 2 })
            {
                double k = size * dpi / 24, w = IconArt.StrokeFor(size, dpi) * dpi;
                double[] lines = [3, 5.25, 9.75, 14.25, 18.75, 21];
                var axis = new IconArt.Axis([.. lines], k, w);
                var at = lines.Select(axis.Map).ToList();
                foreach (var c in at)
                {
                    // one edge of every line on a pixel, both when the width is whole
                    double low = c - w / 2, high = c + w / 2;
                    Assert.True(Math.Abs(low - Math.Round(low)) < 0.001 || Math.Abs(high - Math.Round(high)) < 0.001, $"{size}@{dpi}: {c}");
                }
                Assert.Equal(at[2] - at[1], at[3] - at[2], 0.001); // equal distances stay equal
                Assert.True(at.Zip(at.Skip(1)).All(static p => p.First < p.Second));
            }
    }

    [Fact]
    public void Every_icon_and_drawing_can_be_painted() => Sta.Run(() =>
    {
        var v = new DrawingVisual();
        using var dc = v.RenderOpen();
        foreach (var name in IconSet.All.Keys)
            foreach (var size in new[] { 16.0, 20, 24, 26 }) IconArt.Draw(dc, name, default, size, Skin.Fallback, 1.25);
        var scale = new TextScale(1, TextFormattingMode.Ideal);
        foreach (var d in new[] { WordRibbon.Definition, SheetRibbon.Definition, SlidesRibbon.Definition })
            foreach (var e in RibbonDefinitionTests.AllParts(d).SelectMany(RibbonDefinitionTests.Entries))
            {
                if (e.Art is not { } art) continue;
                Assert.True(Glances.Has(art), art);
                Glances.Draw(dc, art, new Rect(0, 0, 72, 62), Skin.Fallback, scale, e.Value);
            }
        foreach (var c in SheetLooks.TableStyles(Theme.Default, new RibbonLabels()).Concat(SheetLooks.CellStyles(Theme.Default, new RibbonLabels()))) c.Look!.Draw(dc, c.Label, new Rect(0, 0, 90, 30), Skin.Fallback, scale);
    });

    [Fact]
    public void Built_in_style_names_are_the_files_names()
    {
        var tables = SheetLooks.TableStyles(Theme.Default, new RibbonLabels()).Select(static c => (string)c.Value).ToList();
        Assert.Equal(60, tables.Distinct().Count());
        Assert.Contains("TableStyleLight21", tables);
        Assert.Contains("TableStyleMedium28", tables);
        Assert.Contains("TableStyleDark11", tables);
        var cells = SheetLooks.CellStyles(Theme.Default, new RibbonLabels());
        Assert.Contains(cells, static c => (string)c.Value == "20% - Accent1");
        Assert.All(cells, static c => Assert.DoesNotContain("cellstyle.", c.Label));
    }
}
