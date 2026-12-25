using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Legacy;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Protection;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Reading;

namespace BetterNotepad.Office.Tests.Legacy;

public class PresentationTests
{
    private static OfficePackage Convert(byte[] ppt, string? password = null) => OfficePackage.Open(LegacyConverter.ConvertHere(ForeignFormat.PowerPoint, ppt, password));

    private static ForeignProblem Problem(byte[] file, string? password = null) => Assert.Throws<ForeignException>(() => LegacyConverter.ConvertHere(ForeignFormat.PowerPoint, file, password)).Problem;

    [Fact]
    public void Slides_keep_order_size_texts_and_what_is_hidden()
    {
        using var package = Convert(MicroPpt.Build());
        var presentation = PresentationReader.Read(package);
        Assert.Equal(3, presentation.Slides.Length);
        Assert.Equal((9144000L, 6858000L), ((long)presentation.SlideSize.Item1, (long)presentation.SlideSize.Item2));
        Assert.Contains("firstSlideNum=\"3\"", package.ReadText("ppt/presentation.xml"));
        var first = package.ReadText("ppt/slides/slide1.xml");
        Assert.Contains("<a:t>Zażółć gęślą jaźń</a:t>", first);
        Assert.Contains("<p:ph type=\"title\"/>", first);
        Assert.Contains("<a:pPr lvl=\"1\" algn=\"ctr\"/>", first);
        // the second paragraph is bold and larger than the master says
        Assert.Contains("sz=\"4000\" b=\"1\"/><a:t>Second</a:t>", first);
        Assert.Contains(" show=\"0\"", package.ReadText("ppt/slides/slide3.xml"));
        Assert.DoesNotContain(" show=\"0\"", first);
        Assert.Contains("orient=\"vert\"", package.ReadText("ppt/slides/slide3.xml"));
    }

    [Fact]
    public void The_newest_version_of_a_slide_counts()
    {
        using var package = Convert(MicroPpt.Build());
        var slide = package.ReadText("ppt/slides/slide2.xml");
        Assert.DoesNotContain("old version", slide);
        Assert.Contains("prst=\"roundRect\"", slide);
        Assert.Contains("fmla=\"val 25000\"", slide);
        Assert.Contains("rot=\"1800000\"", slide);
        Assert.Contains("<a:schemeClr val=\"accent2\"/>", slide);
    }

    [Fact]
    public void Pictures_links_and_tables_are_what_they_were()
    {
        using var package = Convert(MicroPpt.Build());
        var slide = package.ReadXml("ppt/slides/slide2.xml")!;
        var picture = slide.Descendant("p:pic")!;
        Assert.Equal("25000", picture.Descendant("a:srcRect")!["l"]);
        var link = package.RelById("ppt/slides/slide2.xml", picture.Descendant("a:blip")!["r:embed"])!;
        Assert.Equal(0x89, package.ReadBytes(link.Target)[0]);

        var click = slide.Descendant("a:hlinkClick")!;
        Assert.Equal("https://example.com/a%20b", package.RelById("ppt/slides/slide2.xml", click["r:id"])!.Target);

        var table = slide.Descendant("a:tbl")!;
        Assert.Equal(2, table.Descendants().Count(e => e.Name == "a:gridCol"));
        Assert.Equal(["Cell 0", "Cell 1", "Cell 2", "Cell 3"], table.Descendants().Where(e => e.Name == "a:t").Select(e => e.Text));
        Assert.Equal(2, table.Descendants().Count(e => e.Name == "a:lnB"));
        Assert.Equal("25400", table.Descendant("a:lnT")!["w"]);
    }

    [Fact]
    public void Bent_letters_paths_and_simple_effects_become_new_ones()
    {
        using var package = Convert(MicroPpt.Build());
        var slide = package.ReadText("ppt/slides/slide3.xml");
        Assert.Contains("<a:prstTxWarp prst=\"textArchUp\">", slide);
        Assert.Contains("sz=\"4800\"", slide);
        Assert.Contains("<a:t>Bent</a:t>", slide);
        // a point worked out by a formula: half of the width
        Assert.Contains("<a:moveTo><a:pt x=\"0\" y=\"0\"/></a:moveTo><a:lnTo><a:pt x=\"50\" y=\"50\"/></a:lnTo>", slide);
        // the old trapezoid stands on its short side, but its text is not upside down
        Assert.Contains("prst=\"trapezoid\"", slide);
        Assert.Contains("flipV=\"1\"", slide);
        Assert.Contains("rot=\"10800000\"", slide);
        // two paragraphs flying in by themselves, one after the other
        Assert.Equal(2, package.ReadXml("ppt/slides/slide3.xml")!.Descendants().Count(e => e["presetClass"] == "entr"));
        Assert.Contains("nodeType=\"afterEffect\"", slide);
        Assert.Contains("build=\"p\"", slide);
    }

    [Fact]
    public void The_master_gives_colors_fonts_styles_and_footers()
    {
        using var package = Convert(MicroPpt.Build());
        var theme = package.ReadText("ppt/theme/theme1.xml");
        Assert.Contains("<a:accent1><a:srgbClr val=\"123456\"/>", theme);
        Assert.Contains("typeface=\"Verdana\"", theme);
        var master = package.ReadText("ppt/slideMasters/slideMaster1.xml");
        Assert.Contains("sz=\"4400\"", master);
        Assert.Contains("<a:buChar char=\"•\"/>", master);
        // the footers of the master show on slides: a date that was typed, a text, the number
        var slide = package.ReadText("ppt/slides/slide1.xml");
        Assert.Contains("1 May", slide);
        Assert.Contains("The footer", slide);
        Assert.Contains("type=\"slidenum\"", slide);
    }

    [Fact]
    public void A_master_for_titles_becomes_a_layout()
    {
        using var package = Convert(MicroPpt.Build(titles: true));
        var layout = package.PartByKind("ppt/slides/slide1.xml", "slideLayout")!;
        var text = package.ReadText(layout);
        Assert.Contains(" type=\"title\"", text);
        // it shows its own decoration instead of those of the main master
        Assert.Contains("showMasterSp=\"0\"", text);
        Assert.Contains("prst=\"ellipse\"", text);
        Assert.Contains("<p:ph type=\"ctrTitle\"/>", text);
        Assert.NotEqual(layout, package.PartByKind("ppt/slides/slide2.xml", "slideLayout"));
        Assert.Single(PresentationReader.Read(package).Masters);
        Assert.Contains("<p:ph type=\"ctrTitle\"/>", package.ReadText("ppt/slides/slide1.xml"));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(40)]
    [InlineData(128)]
    public void Protected_presentations_open_with_their_password(int bits)
    {
        var file = MicroPpt.Build(bits == 0 ? OldProtection.Old("zażółć") : OldProtection.New("zażółć", bits));
        using (var package = Convert(file, "zażółć"))
        {
            Assert.Contains("Zażółć gęślą jaźń", package.ReadText("ppt/slides/slide1.xml"));
            Assert.Equal(0x89, package.ReadBytes("ppt/media/image1.png")[0]);
        }
        Assert.Equal(ForeignProblem.Encrypted, Problem(file));
        Assert.Equal(ForeignProblem.WrongPassword, Problem(file, "zazolc"));
    }

    [Fact]
    public void Files_that_cannot_be_converted_say_why()
    {
        static byte[] With(string name, byte[] data)
        {
            var w = new CompoundWriter();
            w.Add(name, data);
            return w.ToArray();
        }
        Assert.Equal(ForeignProblem.Unsupported, Problem("plain text"u8.ToArray()));
        Assert.Equal(ForeignProblem.Unsupported, Problem(With("Workbook", new byte[100])));
        Assert.Equal(ForeignProblem.Unsupported, Problem(With("PP40", new byte[100])));
        Assert.Equal(ForeignProblem.Damaged, Problem(With("PowerPoint Document", new byte[100])));
        Assert.Equal(ForeignProblem.Damaged, Problem(MicroPpt.Build()[..1500]));
    }

    [Fact]
    public void Macros_never_reach_the_new_presentation()
    {
        using var package = Convert(MicroPpt.Build(more: w => w.Add("_VBA_PROJECT_CUR/VBA/dir", "EVILMACRO"u8.ToArray())));
        foreach (var part in package.PartNames) Assert.DoesNotContain("EVIL", System.Text.Encoding.Latin1.GetString(package.ReadBytes(part)));
    }

    [Fact]
    public void Damaged_presentations_end_in_an_answer()
    {
        var good = MicroPpt.Build();
        var random = new Random(17);
        for (var run = 0; run < 1500; run++)
        {
            var bytes = run % 9 == 0 ? good[..random.Next(good.Length)] : (byte[])good.Clone();
            for (var i = 0; i < 1 + run % 7 && bytes.Length > 512; i++) bytes[random.Next(512, bytes.Length)] = (byte)random.Next(256);
            try
            {
                using var package = Convert(bytes);
                // what comes out can be read again, whatever went in
                foreach (var part in package.PartNames.Where(static p => p.EndsWith(".xml", StringComparison.Ordinal))) XmlParser.Parse(package.ReadText(part));
                Assert.NotEmpty(PresentationReader.Read(package).Masters);
            }
            catch (ForeignException)
            {
            }
        }
    }
}
