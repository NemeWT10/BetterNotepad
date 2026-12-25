using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Charts;
using BetterNotepad.Office.Wpf.Fonts;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Tests.Drawings;

/// <summary>What charts take from the theme of the file, and what a file without a theme gets.</summary>
public class ThemeTests
{
    private static Theme With(int? thinnest) => Theme.Parse(XmlParser.Parse($"<a:theme xmlns:a=\"{Namespaces.A}\"><a:themeElements>"
        + (thinnest is { } w ? $"<a:fmtScheme name=\"x\"><a:lnStyleLst><a:ln w=\"{w}\"/><a:ln w=\"25400\"/><a:ln w=\"38100\"/></a:lnStyleLst></a:fmtScheme>" : "") + "</a:themeElements></a:theme>"));

    private static List<double> Widths(Theme theme)
    {
        object?[,] table = { { "", "A" }, { "x", 3 }, { "y", 5 }, { "z", 4 } };
        // without looks of its own: every line comes from the theme
        var xml = ChartBuilder.Build(new ChartSpec { Kind = ChartKind.Line, Series = ChartBuilder.FromTable("S", 0, 0, table, ChartKind.Line), HasTitle = false, Legend = null });
        var bare = System.Text.RegularExpressions.Regex.Replace(xml, "<c:spPr>.*?</c:spPr>", "", System.Text.RegularExpressions.RegexOptions.Singleline);
        var piece = new ChartPiece(ChartReader.Read(XmlParser.Parse(bare)), new Size(360, 216), theme);
        var group = new DrawingGroup();
        using (var dc = group.Open()) piece.Draw(dc);
        var found = new List<double>();
        Collect(group);
        return found;

        void Collect(DrawingGroup g)
        {
            foreach (var d in g.Children)
                if (d is DrawingGroup inner) Collect(inner);
                else if (d is GeometryDrawing { Pen: { } pen }) found.Add(Math.Round(pen.Thickness, 3));
        }
    }

    [Theory, InlineData(6350, 0.5), InlineData(9525, 0.75), InlineData(12700, 1.0), InlineData(null, 0.75)]
    public void Lines_of_a_chart_are_as_wide_as_the_theme_says(int? emu, double thin)
    {
        var widths = Widths(With(emu));
        Assert.Contains(thin, widths); // axes, grid
        Assert.Contains(3 * thin, widths); // the series
        Assert.All(widths, w => Assert.True(w == thin || w == 3 * thin, $"{w} pt"));
    }

    [Fact]
    public void A_file_without_a_theme_gets_the_one_of_today_and_one_with_a_theme_keeps_its_own()
    {
        Assert.Equal(("Aptos", "Aptos Display", "156082", "E97132"), (Theme.Default.MinorLatin, Theme.Default.MajorLatin, Theme.Default.Color("accent1")!.Value.Hex, Theme.Default.Color("accent2")!.Value.Hex));
        var own = Theme.Parse(XmlParser.Parse($"<a:theme xmlns:a=\"{Namespaces.A}\"><a:themeElements><a:clrScheme name=\"x\"><a:accent1><a:srgbClr val=\"4472C4\"/></a:accent1></a:clrScheme>"
            + "<a:fontScheme name=\"x\"><a:majorFont><a:latin typeface=\"Calibri Light\"/></a:majorFont><a:minorFont><a:latin typeface=\"Calibri\"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>"));
        Assert.Equal(("Calibri", "Calibri Light", "4472C4"), (own.MinorLatin, own.MajorLatin, own.Color("accent1")!.Value.Hex));
    }

    [Fact]
    public void Downloaded_fonts_are_listed_by_their_folders()
    {
        var folder = Path.Combine(AppContext.BaseDirectory, "made-up-fonts-" + Environment.ProcessId);
        try
        {
            foreach (var name in new[] { "Aptos", "Aptos Mono", "Unfinished" }) Directory.CreateDirectory(Path.Combine(folder, name));
            File.WriteAllText(Path.Combine(folder, "Aptos", "1.ttf"), "");
            File.WriteAllText(Path.Combine(folder, "Aptos Mono", "2.ttf"), "");
            Assert.Equal(["Aptos", "Aptos Mono"], FontLibrary.NamesIn(folder).Order());
            Assert.Empty(FontLibrary.NamesIn(Path.Combine(folder, "none")));
        }
        finally
        {
            Directory.Delete(folder, recursive: true);
        }
    }

    /// <summary>PowerPoint refuses a file whose theme lacks one of these lists, Word only draws shapes without them.</summary>
    [Fact]
    public void ANewWordDocumentHasAWholeTheme()
    {
        using var package = BetterNotepad.Word.Writing.NewDocument.Create();
        var scheme = package.ReadXml("word/theme/theme1.xml")!.Path("a:themeElements", "a:fmtScheme")!;
        Assert.Equal(["a:fillStyleLst", "a:lnStyleLst", "a:effectStyleLst", "a:bgFillStyleLst"], scheme.Children.Select(static c => c.Name));
        Assert.All(scheme.Children, static c => Assert.Equal(3, c.Children.Count));
    }
}
