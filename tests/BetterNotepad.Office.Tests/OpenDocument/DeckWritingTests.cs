using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Timing;
using BetterNotepad.Slides.Writing;
using Xunit;

namespace BetterNotepad.Office.Tests.OpenDocument;

/// <summary>Slides written as OpenDocument and read again.</summary>
public class DeckWritingTests
{
    private static (OdfPackage File, ForeignResult Result) Write(byte[] pptx, ForeignFormat format = ForeignFormat.Odp, string? password = null)
    {
        var r = new OpenDocumentConverter().Write(format, pptx, new ForeignOptions { Password = password });
        return (OdfPackage.Open(r.Bytes, password), r);
    }

    private static Presentation Back(byte[] odp, ForeignFormat format = ForeignFormat.Odp, string? password = null)
    {
        var deck = PresentationReader.Read(OfficePackage.Open(new OpenDocumentConverter().Read(format, odp, new ForeignOptions { Password = password }).Bytes));
        PresentationReader.ReadAll(deck);
        Assert.All(deck.Slides, s => Assert.Null(s.Problem));
        return deck;
    }

    /// <summary>A new presentation with these shapes on its slide.</summary>
    private static byte[] Deck(string shapes, string rest = "")
    {
        using var p = NewPresentation.Create("pl-PL", "Autor Testowy");
        p.SetText("ppt/slides/slide1.xml", PageXml.Page("p:sld", "", "", "", shapes, PageXml.MasterColors + rest));
        return p.ToBytes();
    }

    private static string Text(int id, string paragraphs, string body = "<a:bodyPr wrap=\"square\"/>", string look = "") =>
        $"<p:sp><p:nvSpPr><p:cNvPr id=\"{id}\" name=\"Pole {id}\"/><p:cNvSpPr txBox=\"1\"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"1000000\" y=\"1000000\"/><a:ext cx=\"4000000\" cy=\"2000000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>{look}</p:spPr><p:txBody>{body}<a:lstStyle/>{paragraphs}</p:txBody></p:sp>";

    public static TheoryData<ForeignFormat> Formats() => [ForeignFormat.Odp, ForeignFormat.Otp, ForeignFormat.Fodp];

    [Theory]
    [MemberData(nameof(Formats))]
    public void A_new_presentation_comes_back_with_its_layouts(ForeignFormat format)
    {
        using var p = NewPresentation.Create("pl-PL", "Autor Testowy");
        var (file, result) = Write(p.ToBytes(), format);
        Assert.Empty(result.Losses);
        Assert.Equal((OdfKind.Presentation, format == ForeignFormat.Otp, format == ForeignFormat.Fodp), (file.Kind, file.IsTemplate, file.IsFlat));
        var deck = Back(result.Bytes, format);
        var master = Assert.Single(deck.Masters);
        Assert.Equal(11, master.Layouts.Length);
        Assert.Equal(["Slajd tytułowy", "Tytuł i zawartość"], master.Layouts.Take(2).Select(l => l.Name));
        Assert.Equal((12192000L, 6858000L), deck.SlideSize);
        Assert.Equal(["ctrTitle", "subTitle"], deck.Slides[0].Shapes.Select(s => s.Placeholder!.Type));
        // the colors of the theme are still there
        Assert.Equal("156082", deck.ThemeOf(master).Color("accent1")!.Value.Hex);
    }

    [Fact]
    public void Letters_and_paragraphs_look_the_same()
    {
        const string paragraphs = "<a:p><a:pPr marL=\"457200\" indent=\"-228600\" algn=\"just\"><a:lnSpc><a:spcPct val=\"150000\"/></a:lnSpc><a:spcBef><a:spcPts val=\"600\"/></a:spcBef><a:buFont typeface=\"Arial\"/><a:buChar char=\"–\"/></a:pPr><a:r><a:rPr lang=\"pl-PL\" sz=\"2400\" b=\"1\" i=\"1\" u=\"sng\" strike=\"sngStrike\" spc=\"100\"><a:solidFill><a:srgbClr val=\"C00000\"/></a:solidFill><a:latin typeface=\"Georgia\"/></a:rPr><a:t>Zażółć  gęślą\tjaźń</a:t></a:r><a:br/><a:r><a:rPr baseline=\"30000\"/><a:t>2</a:t></a:r></a:p>"
            + "<a:p><a:pPr lvl=\"1\" marL=\"914400\" indent=\"-342900\"><a:buAutoNum type=\"alphaLcParenR\" startAt=\"3\"/></a:pPr><a:r><a:rPr><a:solidFill><a:schemeClr val=\"accent2\"/></a:solidFill></a:rPr><a:t>c</a:t></a:r></a:p><a:p/>";
        var pptx = Deck(Text(2, paragraphs));
        var was = PresentationReader.Read(OfficePackage.Open(pptx));
        var now = Back(Write(pptx).Result.Bytes);
        var (a, b) = (Looks(was), Looks(now));
        Assert.Equal(a.Text, b.Text);
        Assert.Equal(a.Letters, b.Letters);
        Assert.Equal(a.Paragraphs, b.Paragraphs);
        // the color still follows the theme
        Assert.Contains("<a:schemeClr val=\"accent2\"/>", now.Slides[0].Shapes[0].Xml);

        static (string Text, List<string> Letters, List<string> Paragraphs) Looks(Presentation deck)
        {
            var s = (AutoShape)deck.Slides[0].Shapes[0];
            var styles = PageResolver.Of(deck, deck.Slides[0]).StylesOf(s);
            return (s.Text!.PlainText, [.. s.Text.Paragraphs.SelectMany(p => p.Spans.Select(x => styles.Of(p, x.Props))).Select(l => $"{l.Latin} {l.Size} {l.Bold} {l.Italic} {l.Underline} {l.Strike} {l.Spacing} {l.Baseline} {l.Color.Hex}")],
                [.. s.Text.Paragraphs.Take(2).Select(p => styles.Of(p)).Select(l => $"{l.Level} {l.Align} {l.MarginLeft:0.#} {l.Indent:0.#} {l.LineSpacing} {l.Before.Value:0.#} {l.Bullet}")]);
        }
    }

    [Fact]
    public void Text_that_follows_its_placeholder_says_nothing_itself()
    {
        var pptx = Deck(PageXml.Placeholder(2, "Tytuł 1", PageXml.Ph("ctrTitle", 0), "", "<a:bodyPr/>", "", "<a:p><a:r><a:rPr lang=\"pl-PL\"/><a:t>Tytuł</a:t></a:r></a:p>"));
        var (file, result) = Write(pptx);
        var frame = file.Document.Body!.Child("draw:page")!.Child("draw:frame")!;
        Assert.Equal("title", frame["presentation:class"]);
        var style = new OdfStyles(file.Document).Find("presentation", frame["presentation:style-name"])!;
        Assert.EndsWith("-title", style.Parent);
        Assert.Empty(style.Element.Children);
        Assert.DoesNotContain("sz=", Back(result.Bytes).Slides[0].Shapes[0].Xml);
    }

    [Fact]
    public void A_design_of_LibreOffice_stays_one_page()
    {
        var page = "<presentation:footer-decl presentation:name=\"ftr1\">Stopka</presentation:footer-decl><draw:page draw:name=\"Początek\" draw:style-name=\"dp1\" draw:master-page-name=\"Default\" presentation:use-footer-name=\"ftr1\"><draw:frame presentation:style-name=\"pr1\" svg:width=\"25.2cm\" svg:height=\"2.63cm\" svg:x=\"1.4cm\" svg:y=\"0.628cm\" presentation:class=\"title\"><draw:text-box><text:p>A</text:p></draw:text-box></draw:frame></draw:page>";
        var pptx = new OpenDocumentConverter().Read(ForeignFormat.Fodp, DeckReadingTests.File(page, DeckReadingTests.Styles(), DeckReadingTests.Automatic, DeckReadingTests.Master()), new ForeignOptions()).Bytes;
        var (file, result) = Write(pptx);
        Assert.Empty(result.Losses);
        var styles = new OdfStyles(file.Document);
        var master = Assert.Single(styles.MasterPages);
        Assert.Equal("Default", master.DisplayName);
        Assert.NotNull(styles.Find("presentation", "Default-outline9"));
        var slide = file.Document.Body!.Child("draw:page")!;
        Assert.Equal("Początek", slide["draw:name"]);
        // the footer is switched on, not drawn
        Assert.Single(slide.ChildrenNamed("draw:frame"));
        Assert.Equal("Stopka", file.Document.Body.Child("presentation:footer-decl")!.Text);
        var again = Back(result.Bytes);
        Assert.Equal(["title", "ftr", "sldNum"], again.Slides[0].Shapes.Select(s => s.Placeholder!.Type));
        Assert.Equal(5, Assert.Single(again.Masters).Layouts.Length);
    }

    [Fact]
    public void Animations_and_transitions_come_back()
    {
        var pptx = Deck(Text(2, "<a:p><a:r><a:t>a</a:t></a:r></a:p><a:p><a:r><a:t>b</a:t></a:r></a:p>") + Text(3, "<a:p><a:r><a:t>c</a:t></a:r></a:p>"));
        using var package = OfficePackage.Open(pptx);
        var editor = new PresentationEditor(PresentationReader.Read(package), package);
        foreach (var (shape, kind, preset, subtype) in new[] { (2, EffectClass.Entrance, 10, 0), (3, EffectClass.Entrance, 2, 8), (3, EffectClass.Exit, 22, 1), (2, EffectClass.Emphasis, 8, 0), (3, EffectClass.Entrance, 21, 4) })
        {
            editor.SelectShapes([shape]);
            Assert.NotEmpty(editor.AddEffect(EffectGallery.Find(kind, preset)!, subtype == 0 ? null : subtype));
        }
        editor.SetTransition(new Transition { Kind = TransitionKind.Push, Direction = "u", Duration = 1300, After = 4000 });
        var was = editor.Presentation.Slides[0];
        var now = Back(Write(PresentationWriter.Save(editor.Presentation, package)).Result.Bytes).Slides[0];
        Assert.True(now.Timing.IsReadable);
        Assert.Equal(was.Timing.Effects.Select(e => (e.Class, e.Preset, e.Subtype, e.Start, Math.Round(e.Duration))), now.Timing.Effects.Select(e => (e.Class, e.Preset, e.Subtype, e.Start, Math.Round(e.Duration))));
        Assert.Equal(was.Timing.Effects.SelectMany(e => e.Behaviors).Select(b => b.GetType().Name), now.Timing.Effects.SelectMany(e => e.Behaviors).Select(b => b.GetType().Name));
        Assert.Equal((TransitionKind.Push, "u", 1300.0, 4000.0), (now.Transition!.Kind, now.Transition.Direction, now.Transition.Duration, now.Transition.After));
    }

    [Fact]
    public void A_password_protects_the_file()
    {
        var (_, result) = Write(Deck(Text(2, "<a:p><a:r><a:t>Tajne</a:t></a:r></a:p>")), password: "zażółć");
        Assert.Equal(ForeignProblem.Encrypted, Assert.Throws<ForeignException>(() => OdfPackage.Open(result.Bytes)).Problem);
        Assert.Equal("Tajne", ((AutoShape)Back(result.Bytes, password: "zażółć").Slides[0].Shapes[0]).Text!.PlainText);
    }

    [Fact]
    public void What_is_lost_is_named()
    {
        var (_, result) = Write(Deck(Text(2, "<a:p><a:r><a:rPr><a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FF0000\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"0000FF\"/></a:gs></a:gsLst></a:gradFill></a:rPr><a:t>x</a:t></a:r></a:p>")
            , "<p:transition><p14:vortex xmlns:p14=\"http://schemas.microsoft.com/office/powerpoint/2010/main\"/></p:transition>"));
        Assert.Equal([LossKind.TextEffects, LossKind.Transitions], result.Losses.Select(l => l.Kind));
    }

    [Fact]
    public void Corpus_goes_there_and_back()
    {
        foreach (var path in Slides.SlideSamples.CorpusFiles())
        {
            // sixty megabytes of pictures say nothing new
            if (new FileInfo(path).Length > 8_000_000) continue;
            var pptx = System.IO.File.ReadAllBytes(path);
            var was = PresentationReader.Read(OfficePackage.Open(pptx));
            var now = Back(Write(pptx).Result.Bytes);
            Assert.Equal(was.Slides.Length, now.Slides.Length);
            for (var i = 0; i < was.Slides.Length; i++)
            {
                Assert.Equal((was.Slides[i].Hidden, was.Slides[i].TitleText), (now.Slides[i].Hidden, now.Slides[i].TitleText));
                Assert.Equal(was.Slides[i].AllShapes().OfType<TableShape>().Count(), now.Slides[i].AllShapes().OfType<TableShape>().Count());
                Assert.Equal(was.Slides[i].Notes?.Text ?? "", now.Slides[i].Notes?.Text ?? "");
                Assert.Equal(was.Slides[i].Timing.Effects.Length, now.Slides[i].Timing.Effects.Length);
            }
        }
    }
}
