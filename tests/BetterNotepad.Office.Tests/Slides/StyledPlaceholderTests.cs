using System.Text.RegularExpressions;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>
/// Placeholders with a shape style (p:style): how much its a:fontRef says about their text. Every source of a color or font in the deck has
/// one of its own, so that PowerPoint's picture and line widths tell which one it took.
/// </summary>
public sealed class StyledPlaceholderTests
{
    private const string Word = "Million";

    /// <summary>a:fontRef with a font of the theme and a color, either may be missing.</summary>
    private static string Style(string idx, string? color) => "<p:style><a:lnRef idx=\"0\"><a:schemeClr val=\"accent1\"/></a:lnRef><a:fillRef idx=\"0\"><a:schemeClr val=\"accent1\"/></a:fillRef><a:effectRef idx=\"0\"><a:schemeClr val=\"accent1\"/></a:effectRef>"
        + (color is null ? $"<a:fontRef idx=\"{idx}\"/>" : $"<a:fontRef idx=\"{idx}\"><a:schemeClr val=\"{color}\"/></a:fontRef>") + "</p:style>";

    private static string Look(string color, string font) => $"<a:solidFill><a:schemeClr val=\"{color}\"/></a:solidFill><a:latin typeface=\"{font}\"/>";

    private static string Text(string run = "") => $"<a:p><a:r><a:rPr lang=\"en-US\"{(run.Length == 0 ? "/>" : $">{run}</a:rPr>")}<a:t>{Word}</a:t></a:r></a:p>";

    /// <summary>What a slide does with its title, text and footer: a style, a list of its own, a look of the run; and which layout it has.</summary>
    internal sealed record Case(string Name, string Style = "", string List = "", string Run = "", string Layout = "plain");

    internal static readonly Case[] Cases =
    [
        new("nothing"), new("minor, white", Style("minor", "lt1")), new("major, accent6", Style("major", "accent6")), new("none, accent6", Style("none", "accent6")), new("minor", Style("minor", null)), new("major", Style("major", null)), new("none", Style("none", null)),
        new("minor, white, own list", Style("minor", "lt1"), $"<a:lvl1pPr><a:defRPr>{Look("accent4", "Georgia")}</a:defRPr></a:lvl1pPr>"), new("minor, white, own run", Style("minor", "lt1"), Run: Look("accent5", "Georgia")),
        new("list in the layout", Layout: "list"), new("minor, white over a list in the layout", Style("minor", "lt1"), Layout: "list"), new("major over a list in the layout", Style("major", null), Layout: "list"),
        new("style in the layout", Layout: "style"), new("minor, white over a style in the layout", Style("minor", "lt1"), Layout: "style"), new("minor over a style in the layout", Style("minor", null), Layout: "style"), new("own list over a style in the layout", List: $"<a:lvl1pPr><a:defRPr>{Look("accent4", "Georgia")}</a:defRPr></a:lvl1pPr>", Layout: "style"),
    ];

    /// <summary>One slide for each case; the last one has ordinary shapes. Titles are accent1 in the master, text accent2 and accent3 on the second level, footers accent3.</summary>
    /// <param name="styledMaster">The placeholders of the master have a style too (major, folHlink).</param>
    internal static byte[] Deck(bool styledMaster)
    {
        using var package = NewPresentation.Create();
        var e = new PresentationEditor(PresentationReader.Read(package), package);
        e.SetFonts(new FontScheme("Measured", "Courier New", "Arial"));
        var layouts = new Dictionary<string, string> { ["plain"] = e.Presentation.Masters[0].Layouts.First(static l => l.LayoutType == "obj").Part };
        layouts["list"] = e.DuplicateLayout(layouts["plain"]);
        layouts["style"] = e.DuplicateLayout(layouts["plain"]);
        var slides = Cases.Select(c => (Case: c, Part: e.AddSlide(e.Presentation.Slides.Length, layouts[c.Layout]))).ToList();
        var last = e.AddSlide(e.Presentation.Slides.Length, e.Presentation.Masters[0].Layouts.First(static l => l.LayoutType == "blank").Part);
        e.SelectSlides([e.Presentation.Slides[0].Part]);
        e.DeleteSlides();
        var master = e.Presentation.Masters[0].Part;
        using var file = OfficePackage.Open(PresentationWriter.Save(e.Presentation, package));

        file.SetText(master, Regex.Replace(file.ReadText(master), "<p:titleStyle>.*?</p:titleStyle>|<p:bodyStyle>.*?</p:bodyStyle>", static m => m.Value.StartsWith("<p:t", StringComparison.Ordinal) ? m.Value.Replace("val=\"tx1\"", "val=\"accent1\"", StringComparison.Ordinal)
            : Regex.Replace(m.Value, "<a:lvl(\\d)pPr.*?</a:lvl\\dpPr>", static l => l.Value.Replace("val=\"tx1\"", l.Groups[1].Value == "1" ? "val=\"accent2\"" : "val=\"accent3\"", StringComparison.Ordinal))));
        Change(master, static (type, x) => type == "ftr" ? Regex.Replace(x, "<a:solidFill>.*?</a:solidFill>", "<a:solidFill><a:schemeClr val=\"accent3\"/></a:solidFill>").Replace("sz=\"1200\"", "sz=\"2400\"", StringComparison.Ordinal) : x);
        if (styledMaster) Change(master, static (_, x) => Styled(x, Style("major", "folHlink")));
        file.SetText(master, file.ReadText(master).Replace("<a:schemeClr val=\"bg1\"/></p:bgRef>", "<a:srgbClr val=\"C0C0C0\"/></p:bgRef>", StringComparison.Ordinal));
        Change(layouts["list"], static (_, x) => Regex.Replace(x, "<a:lstStyle ?/>", $"<a:lstStyle><a:lvl1pPr><a:defRPr>{Look("accent4", "Georgia")}</a:defRPr></a:lvl1pPr></a:lstStyle>"));
        Change(layouts["style"], static (_, x) => Styled(x, Style("major", "hlink")));
        foreach (var (c, part) in slides)
        {
            var shapes = new[] { ("title", "<p:ph type=\"title\"/>", 0), ("body", "<p:ph idx=\"1\"/>", 2), ("ftr", "<p:ph type=\"ftr\" sz=\"quarter\" idx=\"11\"/>", 0) }.Select((p, i) =>
                Styled(PageXml.Placeholder(i + 2, p.Item1, p.Item2, "", "<a:bodyPr/>", c.List, Text(c.Run) + (p.Item3 == 0 ? "" : Text(c.Run).Replace("<a:p>", "<a:p><a:pPr lvl=\"1\"/>", StringComparison.Ordinal))), c.Style));
            Fill(part, string.Concat(shapes));
        }
        // ordinary shapes, and the three fonts to measure the others with
        var plain = new[] { "", Style("minor", "lt1"), Style("major", "accent6"), Style("none", "accent6"), Style("minor", null), Style("major", null), Style("none", null) }.Select((style, i) => Box(i + 2, i, style, Text())).ToList();
        plain.AddRange(new[] { "Courier New", "Arial", "Georgia" }.Select((f, i) => Box(i + 20, i + 8, "", Text($"<a:latin typeface=\"{f}\"/>"))));
        Fill(last, string.Concat(plain));
        return file.ToBytes();

        static string Box(int id, int at, string style, string text) => Styled(PageXml.Placeholder(id, $"Box {id}", "", PageXml.Transform(new ShapeBox(500000 + at / 6 * 5000000, 300000 + at % 6 * 1000000, 4500000, 800000)) + "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>", "<a:bodyPr/>", "", text), style);

        static string Styled(string shape, string style) => style.Length == 0 ? shape : Regex.Replace(shape, "<p:spPr ?/>|</p:spPr>", m => m.Value + style);

        void Fill(string part, string shapes) => file.SetText(part, Regex.Replace(file.ReadText(part), "(<p:grpSpPr>.*?</p:grpSpPr>).*(?=</p:spTree>)", m => m.Groups[1].Value + shapes, RegexOptions.Singleline));

        // every placeholder of a layout or master
        void Change(string part, Func<string, string, string> change) => file.SetText(part, Regex.Replace(file.ReadText(part), "<p:sp>.*?</p:sp>", m => change(Regex.Match(m.Value, "<p:ph[^>]*type=\"(\\w+)\"").Groups[1].Value, m.Value), RegexOptions.Singleline));
    }

    [Fact]
    public void TheDecksForPowerPoint()
    {
        Handout.Give("styled-placeholders", Deck(false));
        Handout.Give("styled-master", Deck(true));
    }

    /// <summary>What we take: "slide shape paragraph: font color".</summary>
    internal static List<(int Slide, int Shape, int Paragraph, string Font, string Color)> Seen(byte[] deck)
    {
        using var package = OfficePackage.Open(deck);
        var p = PresentationReader.Read(package);
        var list = new List<(int, int, int, string, string)>();
        for (var i = 0; i < p.Slides.Length; i++)
        {
            Assert.Null(p.Slides[i].Problem);
            var look = PageResolver.Of(p, p.Slides[i]);
            foreach (var s in p.Slides[i].Shapes.OfType<AutoShape>())
                for (var k = 0; k < s.Text!.Paragraphs.Length; k++)
                    if (look.StylesOf(s).Of(s.Text.Paragraphs[k], s.Text.Paragraphs[k].PropsAt(0)) is var run) list.Add((i + 1, s.Id, k + 1, run.Latin, ((SolidFill)run.Fill!).Color.Hex));
        }
        return list;
    }

    /// <summary>
    /// What PowerPoint 16 took on every slide, measured in its picture (color) and by the width of its lines (font: C = heading font of the
    /// theme, A = its text font, G = Georgia): title, text, text on the second level, footer; on the last slide the ordinary shapes.
    /// </summary>
    private static readonly string[] Plain =
    [
        "C accent1, A accent2, A accent3, A accent3",
        "A lt1, A lt1, A lt1, A accent3",
        "C accent6, C accent6, C accent6, C accent3",
        "C accent6, A accent6, A accent6, A accent3",
        "A accent1, A accent2, A accent3, A accent3",
        "C accent1, C accent2, C accent3, C accent3",
        "C accent1, A accent2, A accent3, A accent3",
        "G accent4, G accent4, A lt1, G accent4",
        "G accent5, G accent5, G accent5, G accent5",
        "G accent4, G accent4, A accent3, G accent4",
        "G accent4, G accent4, A lt1, G accent4",
        "G accent4, G accent4, C accent3, G accent4",
        "C hlink, C hlink, C hlink, C accent3",
        "A lt1, A lt1, A lt1, A accent3",
        "A hlink, A hlink, A hlink, A accent3",
        "G accent4, G accent4, C hlink, G accent4",
        "A dk1, A lt1, C accent6, A accent6, A dk1, C dk1, A dk1, C dk1, A dk1, G dk1",
    ], StyledMaster =
    [
        "C folHlink, C folHlink, C folHlink, C accent3",
        "A lt1, A lt1, A lt1, A accent3",
        "C accent6, C accent6, C accent6, C accent3",
        "C accent6, C accent6, C accent6, C accent3",
        "A folHlink, A folHlink, A folHlink, A accent3",
        "C folHlink, C folHlink, C folHlink, C accent3",
        "C folHlink, C folHlink, C folHlink, C accent3",
        "G accent4, G accent4, A lt1, G accent4",
        "G accent5, G accent5, G accent5, G accent5",
        "G accent4, G accent4, C folHlink, G accent4",
        "G accent4, G accent4, A lt1, G accent4",
        "G accent4, G accent4, C folHlink, G accent4",
        "C hlink, C hlink, C hlink, C accent3",
        "A lt1, A lt1, A lt1, A accent3",
        "A hlink, A hlink, A hlink, A accent3",
        "G accent4, G accent4, C hlink, G accent4",
        "A dk1, A lt1, C accent6, A accent6, A dk1, C dk1, A dk1, C dk1, A dk1, G dk1",
    ];

    /// <summary>
    /// The order that follows from it: run, own list, list of the layout's placeholder, list of the master's placeholder, a:fontRef of the
    /// style (font and color each from the first of slide, layout and master that names one), text styles of the master, defaults.
    /// </summary>
    [Theory, InlineData(false), InlineData(true)]
    public void AStyleCountsAsInPowerPoint(bool styledMaster)
    {
        var deck = Deck(styledMaster);
        using var package = OfficePackage.Open(deck);
        var theme = PresentationReader.Read(package).Masters[0].Theme.Theme;
        var slots = new[] { "dk1", "lt1", "hlink", "folHlink", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6" }.ToDictionary(c => theme.Color(c)!.Value.Hex);
        var ours = Seen(deck).GroupBy(static x => x.Slide).Select(g => string.Join(", ", g.Select(x => (x.Font switch { "Courier New" => "C ", "Arial" => "A ", "Georgia" => "G ", _ => x.Font }) + slots[x.Color]))).ToList();
        var names = Cases.Select(static c => c.Name).Append("ordinary shapes").ToList();
        Assert.Equal((styledMaster ? StyledMaster : Plain).Zip(names, static (seen, name) => $"{name}: {seen}"), ours.Zip(names, static (seen, name) => $"{name}: {seen}"));
    }
}
