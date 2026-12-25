using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.OpenDocument;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Timing;
using Xunit;

namespace BetterNotepad.Office.Tests.OpenDocument;

/// <summary>Presentations as LibreOffice writes them, read into slides.</summary>
public class DeckReadingTests
{
    internal const string Paper = "<style:page-layout style:name=\"PM1\"><style:page-layout-properties fo:margin-top=\"0cm\" fo:page-width=\"28cm\" fo:page-height=\"15.75cm\" style:print-orientation=\"landscape\"/></style:page-layout>";

    /// <summary>The styles of a design with a title and an outline of nine levels.</summary>
    internal static string Styles(string name = "Default")
    {
        var sb = new StringBuilder("<style:default-style style:family=\"graphic\"><style:graphic-properties svg:stroke-color=\"#3465a4\" draw:fill-color=\"#729fcf\" fo:wrap-option=\"no-wrap\"/><style:paragraph-properties style:writing-mode=\"lr-tb\"/><style:text-properties style:font-name=\"Liberation Serif\" fo:font-size=\"24pt\" fo:language=\"pl\" fo:country=\"PL\"/></style:default-style>"
            + "<style:style style:name=\"standard\" style:family=\"graphic\"><style:graphic-properties draw:stroke=\"solid\" svg:stroke-width=\"0cm\" svg:stroke-color=\"#3465a4\" draw:fill=\"solid\" draw:fill-color=\"#729fcf\" draw:textarea-horizontal-align=\"justify\" draw:auto-grow-height=\"true\" fo:padding-top=\"0.125cm\" fo:padding-bottom=\"0.125cm\" fo:padding-left=\"0.25cm\" fo:padding-right=\"0.25cm\"/><style:paragraph-properties fo:margin-left=\"0cm\" fo:margin-right=\"0cm\" fo:margin-top=\"0cm\" fo:margin-bottom=\"0cm\" fo:line-height=\"100%\" fo:text-indent=\"0cm\"/><style:text-properties fo:color=\"#000000\" fo:font-family=\"'Liberation Sans'\" fo:font-size=\"18pt\" fo:font-weight=\"normal\"/></style:style>"
            + $"<style:style style:name=\"{name}-title\" style:family=\"presentation\"><style:graphic-properties draw:stroke=\"none\" draw:fill=\"none\" draw:textarea-vertical-align=\"middle\"/><style:paragraph-properties fo:text-align=\"center\"/><style:text-properties fo:color=\"#112233\" fo:font-family=\"'Liberation Sans'\" fo:font-size=\"44pt\"/></style:style>"
            + $"<style:style style:name=\"{name}-subtitle\" style:family=\"presentation\"><style:graphic-properties draw:stroke=\"none\" draw:fill=\"none\"/><style:paragraph-properties fo:text-align=\"center\"/><style:text-properties fo:font-size=\"32pt\"/></style:style>"
            + $"<style:style style:name=\"{name}-notes\" style:family=\"presentation\"><style:text-properties fo:font-size=\"20pt\"/></style:style>");
        var levels = string.Concat(Enumerable.Range(1, 9).Select(l => FormattableString.Invariant($"<text:list-level-style-bullet text:level=\"{l}\" text:bullet-char=\"●\"><style:list-level-properties text:space-before=\"{0.3 + (l - 1) * 1.2}cm\" text:min-label-width=\"0.9cm\"/><style:text-properties fo:font-family=\"OpenSymbol\" style:use-window-font-color=\"true\" fo:font-size=\"45%\"/></text:list-level-style-bullet>")));
        for (var l = 1; l <= 9; l++)
            sb.Append(FormattableString.Invariant($"<style:style style:name=\"{name}-outline{l}\" style:family=\"presentation\"{(l == 1 ? "" : $" style:parent-style-name=\"{name}-outline{l - 1}\"")}>"))
                .Append(l == 1 ? $"<style:graphic-properties draw:stroke=\"none\" draw:fill=\"none\" draw:auto-grow-height=\"false\" draw:fit-to-size=\"shrink-to-fit\"><text:list-style style:name=\"{name}-outline1\">{levels}</text:list-style></style:graphic-properties>" : "")
                .Append(FormattableString.Invariant($"<style:paragraph-properties fo:margin-top=\"{Math.Max(0.1, 0.5 - (l - 1) * 0.1)}cm\"/><style:text-properties fo:font-family=\"'Liberation Sans'\" fo:font-size=\"{Math.Max(20, 36 - l * 4)}pt\"/></style:style>"));
        return sb.ToString();
    }

    internal static string Master(string name = "Default", string more = "") => $"<style:master-page style:name=\"{name}\" style:page-layout-name=\"PM1\" draw:style-name=\"Mdp1\">{more}"
        + $"<draw:frame presentation:style-name=\"{name}-title\" draw:layer=\"backgroundobjects\" svg:width=\"25.2cm\" svg:height=\"2.63cm\" svg:x=\"1.4cm\" svg:y=\"0.628cm\" presentation:class=\"title\" presentation:placeholder=\"true\"><draw:text-box/></draw:frame>"
        + $"<draw:frame presentation:style-name=\"{name}-outline1\" draw:layer=\"backgroundobjects\" svg:width=\"25.2cm\" svg:height=\"9.134cm\" svg:x=\"1.4cm\" svg:y=\"3.685cm\" presentation:class=\"outline\" presentation:placeholder=\"true\"><draw:text-box/></draw:frame>"
        + "<draw:frame presentation:style-name=\"Mpr1\" svg:width=\"6cm\" svg:height=\"1cm\" svg:x=\"1.4cm\" svg:y=\"14cm\" presentation:class=\"footer\"><draw:text-box><text:p><presentation:footer/></text:p></draw:text-box></draw:frame>"
        + "<draw:frame presentation:style-name=\"Mpr1\" svg:width=\"6cm\" svg:height=\"1cm\" svg:x=\"20cm\" svg:y=\"14cm\" presentation:class=\"page-number\"><draw:text-box><text:p><text:page-number>&lt;numer&gt;</text:page-number></text:p></draw:text-box></draw:frame></style:master-page>";

    internal const string Automatic = Paper + "<style:style style:name=\"Mdp1\" style:family=\"drawing-page\"><style:drawing-page-properties draw:background-size=\"border\" draw:fill=\"solid\" draw:fill-color=\"#eeeeff\"/></style:style>"
        + "<style:style style:name=\"dp1\" style:family=\"drawing-page\"><style:drawing-page-properties presentation:background-visible=\"true\" presentation:background-objects-visible=\"true\" presentation:display-footer=\"true\" presentation:display-page-number=\"true\"/></style:style>"
        + "<style:style style:name=\"dp2\" style:family=\"drawing-page\"><style:drawing-page-properties draw:fill=\"solid\" draw:fill-color=\"#ff0000\" presentation:visibility=\"hidden\" presentation:transition-speed=\"medium\" smil:type=\"barWipe\" smil:subtype=\"topToBottom\" presentation:transition-type=\"automatic\" presentation:duration=\"PT5S\"/></style:style>"
        + "<style:style style:name=\"pr1\" style:family=\"presentation\" style:parent-style-name=\"Default-title\"/><style:style style:name=\"pr2\" style:family=\"presentation\" style:parent-style-name=\"Default-outline1\"/>"
        + "<style:style style:name=\"Mpr1\" style:family=\"presentation\"><style:graphic-properties draw:stroke=\"none\" draw:fill=\"none\"/><style:text-properties fo:font-size=\"14pt\"/></style:style>";

    internal static byte[] File(string body, string styles, string automatic, string masters, string mime = "presentation") => Encoding.UTF8.GetBytes(
        $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document{OdfXml.AllNamespaces} office:version=\"1.3\" office:mimetype=\"application/vnd.oasis.opendocument.{mime}\"><office:meta><meta:generator>LibreOffice/24.8</meta:generator><dc:title>Tytuł pliku</dc:title></office:meta>"
        + $"<office:styles>{styles}</office:styles><office:automatic-styles>{automatic}</office:automatic-styles><office:master-styles>{masters}</office:master-styles><office:body><office:presentation>{body}</office:presentation></office:body></office:document>");

    internal static (OfficePackage Package, Presentation Deck, ForeignResult Result) Read(string body, string? styles = null, string more = "", string? masters = null)
    {
        var r = new OpenDocumentConverter().Read(ForeignFormat.Fodp, File(body, styles ?? Styles(), Automatic + more, masters ?? Master()), new ForeignOptions { Polish = true });
        var package = OfficePackage.Open(r.Bytes);
        var deck = PresentationReader.Read(package);
        PresentationReader.ReadAll(deck);
        Assert.All(deck.Slides, s => Assert.Null(s.Problem));
        foreach (var part in package.PartNames.Where(n => n.EndsWith(".xml", StringComparison.Ordinal))) System.Xml.Linq.XDocument.Parse(package.ReadText(part));
        return (package, deck, r);
    }

    private const string Title = "<draw:frame presentation:style-name=\"pr1\" xml:id=\"t1\" svg:width=\"25.2cm\" svg:height=\"2.63cm\" svg:x=\"1.4cm\" svg:y=\"0.628cm\" presentation:class=\"title\"><draw:text-box><text:p>Zażółć gęślą jaźń</text:p></draw:text-box></draw:frame>";
    private const string Outline = "<draw:frame presentation:style-name=\"pr2\" xml:id=\"o1\" svg:width=\"25.2cm\" svg:height=\"9.134cm\" svg:x=\"1.4cm\" svg:y=\"3.685cm\" presentation:class=\"outline\"><draw:text-box><text:list><text:list-item><text:p xml:id=\"p1\">Pierwszy</text:p><text:list><text:list-item><text:p xml:id=\"p2\">Drugi poziom</text:p></text:list-item></text:list></text:list-item></text:list></draw:text-box></draw:frame>";

    private static string Page(string inside, string style = "dp1", string attributes = "") => $"<draw:page draw:name=\"page1\" draw:style-name=\"{style}\" draw:master-page-name=\"Default\"{attributes}>{inside}</draw:page>";

    [Fact]
    public void Text_follows_the_master()
    {
        var (_, deck, result) = Read(Page(Title + Outline));
        Assert.Empty(result.Losses);
        Assert.Equal((28 * 360000L, 5670000L), deck.SlideSize);
        var slide = Assert.Single(deck.Slides);
        var master = Assert.Single(deck.Masters);
        // the title says nothing itself: size, color and place come from above
        var title = Assert.IsType<AutoShape>(slide.Shapes[0]);
        Assert.Equal("title", title.Placeholder!.Type);
        Assert.Null(title.OwnBox);
        Assert.DoesNotContain("sz=", title.Xml);
        var page = PageResolver.Of(deck, slide);
        var look = page.StylesOf(title).Of(title.Text!.Paragraphs[0], title.Text.Paragraphs[0].Spans[0].Props);
        Assert.Equal((44, "112233", "Liberation Sans", TextAlign.Center), (look.Size, look.Color.Hex, look.Latin, page.StylesOf(title).Of(title.Text.Paragraphs[0]).Align));
        var body = Assert.IsType<AutoShape>(slide.Shapes[1]);
        Assert.Equal([0, 1], body.Text!.Paragraphs.Select(p => p.Level));
        var levels = body.Text.Paragraphs.Select(p => page.StylesOf(body).Of(p)).ToList();
        Assert.Equal([1.2 * 72 / 2.54, 2.4 * 72 / 2.54], levels.Select(l => l.MarginLeft), (a, b) => Math.Abs(a - b) < 0.1);
        Assert.All(levels, l => Assert.Equal(new CharBullet("●"), l.Bullet));
        Assert.Equal([32.0, 28], body.Text.Paragraphs.Select(p => page.StylesOf(body).Of(p, p.Spans[0].Props).Size));
        // one layout for this set of places, and the usual ones for new slides
        Assert.Equal("obj", deck.LayoutOf(slide)!.LayoutType);
        Assert.Equal(5, master.Layouts.Length);
        Assert.Equal("EEEEFF", ((SolidFill)PageResolver.Of(deck, slide).BackgroundOf(slide).Fill).Color.Hex);
    }

    [Fact]
    public void Slides_of_the_same_kind_share_a_layout_and_a_master()
    {
        var (_, deck, _) = Read(string.Concat(Enumerable.Repeat(Page(Title + Outline), 5)) + Page(Title));
        Assert.Single(deck.Masters);
        Assert.Equal(2, deck.Slides.Select(s => s.LayoutPart).Distinct().Count());
    }

    [Fact]
    public void Footers_and_numbers_show_when_the_page_says_so()
    {
        var (_, deck, _) = Read("<presentation:footer-decl presentation:name=\"ftr1\">Stopka</presentation:footer-decl>" + Page(Title, attributes: " presentation:use-footer-name=\"ftr1\"") + Page(Title, "dp2"));
        Assert.Equal(["title", "ftr", "sldNum"], deck.Slides[0].Shapes.Select(s => s.Placeholder!.Type));
        Assert.Equal("Stopka", ((AutoShape)deck.Slides[0].Shapes[1]).Text!.PlainText);
        Assert.Single(deck.Slides[1].Shapes);
    }

    [Fact]
    public void Hidden_slides_transitions_and_own_backgrounds()
    {
        var (_, deck, _) = Read(Page(Title) + Page(Title, "dp2"));
        var s = deck.Slides[1];
        Assert.True(s.Hidden);
        Assert.Equal((TransitionKind.Wipe, "d", 750.0, 5000.0), (s.Transition!.Kind, s.Transition.Direction, s.Transition.Duration, s.Transition.After));
        Assert.Equal("FF0000", ((SolidFill)PageResolver.Of(deck, s).BackgroundOf(s).Fill).Color.Hex);
        Assert.Null(deck.Slides[0].Background);
    }

    [Fact]
    public void Animations_name_shapes_and_paragraphs()
    {
        string Par(string kind, string preset, string target, string extra) => $"<anim:par smil:begin=\"0s\" smil:fill=\"hold\" presentation:node-type=\"{kind}\" presentation:preset-class=\"entrance\" presentation:preset-id=\"{preset}\"><anim:set smil:begin=\"0s\" smil:dur=\"0.001s\" smil:fill=\"hold\" smil:targetElement=\"{target}\" smil:attributeName=\"visibility\" smil:to=\"visible\"/>{extra}</anim:par>";
        var (_, deck, result) = Read(Page(Title + Outline + "<anim:par presentation:node-type=\"timing-root\"><anim:seq presentation:node-type=\"main-sequence\">"
            + $"<anim:par smil:begin=\"next\"><anim:par smil:begin=\"0s\">{Par("on-click", "ooo-entrance-fade-in", "t1", "<anim:transitionFilter smil:dur=\"0.7s\" smil:targetElement=\"t1\" smil:type=\"fade\" smil:subtype=\"crossfade\"/>")}</anim:par></anim:par>"
            + $"<anim:par smil:begin=\"next\"><anim:par smil:begin=\"0s\">{Par("on-click", "ooo-entrance-fly-in", "p2", "<anim:animate smil:dur=\"0.5s\" smil:fill=\"hold\" smil:targetElement=\"p2\" smil:attributeName=\"y\" smil:values=\"1+height/2;y\" smil:keyTimes=\"0;1\"/>")}</anim:par></anim:par></anim:seq></anim:par>"));
        Assert.Empty(result.Losses);
        var t = deck.Slides[0].Timing;
        Assert.True(t.IsReadable);
        Assert.Equal([10, 2], t.Effects.Select(e => e.Preset));
        Assert.Equal([EffectStart.OnClick, EffectStart.OnClick], t.Effects.Select(e => e.Start));
        Assert.Equal(700, t.Effects[0].Duration);
        Assert.Equal((deck.Slides[0].Shapes[0].Id, -1), (t.Effects[0].Target.Shape, t.Effects[0].Target.FirstParagraph));
        Assert.Equal((deck.Slides[0].Shapes[1].Id, 1), (t.Effects[1].Target.Shape, t.Effects[1].Target.FirstParagraph));
        Assert.Equal("1+#ppt_h/2", ((AnimateBehavior)t.Effects[1].Behaviors[1]).Keys[0].Value);
    }

    [Fact]
    public void Notes_comments_links_and_shows()
    {
        var (package, deck, _) = Read(Page(Title + "<draw:frame draw:name=\"Link\" svg:width=\"5cm\" svg:height=\"1cm\"><draw:text-box><text:p><text:a xlink:href=\"#druga\">dalej</text:a> <text:a xlink:href=\"https://example.com/ż?a=1&amp;b=2\">www</text:a></text:p></draw:text-box></draw:frame>"
            + "<office:annotation svg:x=\"1cm\" svg:y=\"2cm\"><dc:creator>Autor Testowy</dc:creator><dc:date>2026-01-02T03:04:05</dc:date><text:p>Uwaga</text:p></office:annotation>"
            + "<presentation:notes><draw:page-thumbnail presentation:class=\"page\" svg:width=\"10cm\" svg:height=\"6cm\"/><draw:frame presentation:style-name=\"Default-notes\" presentation:class=\"notes\" svg:width=\"16cm\" svg:height=\"12cm\"><draw:text-box><text:p>Notatka</text:p></draw:text-box></draw:frame></presentation:notes>")
            + Page(Title).Replace("page1", "druga") + "<presentation:settings presentation:endless=\"true\" presentation:show=\"Krótki\"><presentation:show presentation:name=\"Krótki\" presentation:pages=\"druga\"/></presentation:settings>");
        Assert.Equal("Notatka", deck.Slides[0].Notes!.Text);
        var c = Assert.Single(deck.Slides[0].Comments);
        Assert.Equal(("Uwaga", "Autor Testowy"), (c.Text, deck.Authors.Single(a => a.Id == c.AuthorId).Name));
        Assert.True(deck.Show.Loop);
        Assert.Contains("custShow name=\"Krótki\"", package.ReadText("ppt/presentation.xml"));
        var rels = package.RelsOf(deck.Slides[0].Part);
        Assert.Contains(rels, r => r.Kind == "slide" && r.Target == deck.Slides[1].Part);
        Assert.Contains(rels, r => r.External && r.Target == "https://example.com/%C5%BC?a=1&b=2");
        Assert.Equal("Tytuł pliku", package.ReadXml("docProps/core.xml")!.Child("dc:title")!.Text);
    }

    [Fact]
    public void Tables_keep_spans_widths_and_looks()
    {
        const string more = "<style:style style:name=\"co1\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"4cm\"/></style:style><style:style style:name=\"ro1\" style:family=\"table-row\"><style:table-row-properties style:row-height=\"1cm\"/></style:style>"
            + "<style:style style:name=\"ce1\" style:family=\"table-cell\"><style:graphic-properties draw:fill=\"solid\" draw:fill-color=\"#abcdef\" draw:textarea-vertical-align=\"middle\"/><style:paragraph-properties fo:border=\"1pt solid #00ff00\"/></style:style>";
        var (_, deck, _) = Read(Page("<draw:frame svg:width=\"12cm\" svg:height=\"2cm\" svg:x=\"1cm\" svg:y=\"1cm\"><table:table><table:table-column table:style-name=\"co1\" table:number-columns-repeated=\"3\"/>"
            + "<table:table-row table:style-name=\"ro1\"><table:table-cell table:style-name=\"ce1\" table:number-columns-spanned=\"2\" table:number-rows-spanned=\"2\"><text:p>A</text:p></table:table-cell><table:covered-table-cell/><table:table-cell><text:p>B</text:p></table:table-cell></table:table-row>"
            + "<table:table-row table:style-name=\"ro1\"><table:covered-table-cell table:number-columns-repeated=\"2\"/><table:table-cell><text:p>C</text:p></table:table-cell></table:table-row></table:table></draw:frame>"), more: more);
        var table = Assert.IsType<TableShape>(deck.Slides[0].Shapes[0]).Table;
        Assert.Equal([1440000L, 1440000, 1440000], table.Columns.Select(c => c.Width));
        Assert.Equal((2, 2, "A"), (table[0, 0].ColumnSpan, table[0, 0].RowSpan, table[0, 0].Text.PlainText));
        Assert.True(table[0, 1].CoveredAcross && table[1, 0].CoveredDown && table[1, 1].IsCovered);
        Assert.Equal("C", table[1, 2].Text.PlainText);
        Assert.Contains("ABCDEF", table[0, 0].Xml);
        Assert.Contains("anchor=\"ctr\"", table[0, 0].Xml);
    }

    [Fact]
    public void Pages_of_powerpoint_become_one_master_with_layouts()
    {
        string Office(string name, string more = "") => Master("X", more).Replace("style:name=\"X\"", $"style:name=\"{name}\"");
        const string bar = "<draw:rect draw:layer=\"Master1-bg\" svg:width=\"28cm\" svg:height=\"1cm\"/>";
        var (_, deck, _) = Read(Page(Title).Replace("\"Default\"", "\"Master1-Layout2-titleOnly-Tylko-tytuł\""), masters: Office("Master1-Motyw", bar.Replace(" draw:layer=\"Master1-bg\"", "")) + Office("Master1-Layout1-obj-Tytuł", bar) + Office("Master1-Layout2-titleOnly-Tylko-tytuł", bar));
        var master = Assert.Single(deck.Masters);
        Assert.Equal(["Tytuł", "Tylko tytuł"], master.Layouts.Select(l => l.Name));
        Assert.Equal("titleOnly", deck.LayoutOf(deck.Slides[0])!.LayoutType);
        // the bar stands on the master once
        Assert.Contains(master.Shapes, s => s.Placeholder is null);
        Assert.All(master.Layouts, l => Assert.DoesNotContain(l.Shapes, s => s.Placeholder is null));
    }
}
