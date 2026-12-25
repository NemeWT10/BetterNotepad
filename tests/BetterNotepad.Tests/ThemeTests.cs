using System.Windows.Media;
using BetterNotepad.UI.Themes;

namespace BetterNotepad.Tests;

/// <summary>Colors of the themes that have to show over pages, cells and slides of any color.</summary>
public class ThemeTests
{
    public static TheoryData<string> Ids => [.. Palettes.All.Select(p => p.Id)];

    [Theory]
    [MemberData(nameof(Ids))]
    public void SelectionsAndFramesShowOnWhitePages(string id)
    {
        var c = Palettes.ById(id).AccentOnPaper;
        Assert.True(Contrast(c, Colors.White) >= 3, $"{id}: {Contrast(c, Colors.White):0.0}");
        // the fill of a selection is a thin film of it: still to be told from white
        Assert.True(Contrast(Over(c, 0x24 / 255.0), Colors.White) >= 1.1, $"{id}: fill {Contrast(Over(c, 0x24 / 255.0), Colors.White):0.00}");
    }

    /// <summary>A dark slide, a dark cell or box on a white page: the same color has to show there too.</summary>
    [Theory]
    [MemberData(nameof(Ids))]
    public void SelectionsAndFramesShowOnBlack(string id)
    {
        var c = Palettes.ById(id).AccentOnPaper;
        Assert.True(Contrast(c, Colors.Black) >= 3, $"{id}: {Contrast(c, Colors.Black):0.0}");
    }

    private static Color Over(Color c, double t) => Color.FromRgb((byte)(255 + (c.R - 255) * t), (byte)(255 + (c.G - 255) * t), (byte)(255 + (c.B - 255) * t));

    private static double Contrast(Color a, Color b)
    {
        double x = Light(a), y = Light(b);
        return (Math.Max(x, y) + 0.05) / (Math.Min(x, y) + 0.05);
    }

    private static double Light(Color c)
    {
        static double L(byte v) => v / 255.0 is var x && x <= 0.03928 ? x / 12.92 : Math.Pow((x + 0.055) / 1.055, 2.4);
        return 0.2126 * L(c.R) + 0.7152 * L(c.G) + 0.0722 * L(c.B);
    }
}
