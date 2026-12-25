using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>Slides and layouts with colors and fonts of their own (a:themeOverride).</summary>
public sealed class ThemeOverrideTests
{
    private const string Type = "application/vnd.openxmlformats-officedocument.themeOverride+xml", Dark = "<p:clrMapOvr><a:overrideClrMapping bg1=\"dk1\" tx1=\"lt1\" bg2=\"dk2\" tx2=\"lt2\" accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/></p:clrMapOvr>";

    /// <summary>Slides 2 to 5 with the same things on them: as the theme, dark with colors and fonts of its own, on a layout with its own colors, as the theme.</summary>
    internal static byte[] Deck()
    {
        using var package = NewPresentation.Create();
        var e = new PresentationEditor(PresentationReader.Read(package), package);
        var layouts = e.Presentation.Masters[0].Layouts;
        foreach (var type in new[] { "titleOnly", "titleOnly", "twoObj", "titleOnly" })
        {
            var part = e.AddSlide(e.Presentation.Slides.Length, layouts.First(l => l.LayoutType == type).Part);
            e.Select(new TextPosition(new TextRef(part, 2), 0, 0));
            e.TypeText("Title in the theme's font");
            e.AddShape("rect", new ShapeBox(1000000, 2000000, 2000000, 1000000));
            e.TypeText("accent");
            e.AddTable(new TableData([[new CellData("a"), new CellData("b")], [new CellData("c"), new CellData("d")]]), new ShapeBox(1000000, 3500000, 4000000, 800000));
            e.AddChart(new ChartSpec(), new ShapeBox(6000000, 2000000, 5000000, 4000000));
        }
        var parts = e.Presentation.Slides.Select(static s => s.Part).ToList();
        var layout = layouts.First(static l => l.LayoutType == "twoObj").Part;
        // the parts by hand: nothing in the editor makes overrides
        using var saved = OfficePackage.Open(PresentationWriter.Save(e.Presentation, package));
        Own(parts[2], "ppt/theme/themeOverride1.xml", ThemeGallery.All[3], fonts: true);
        Own(layout, "ppt/theme/themeOverride2.xml", ThemeGallery.All[4], fonts: false);
        saved.SetText(parts[2], saved.ReadText(parts[2]).Replace("<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>", Dark, StringComparison.Ordinal));
        return saved.ToBytes();

        void Own(string page, string part, ThemeDesign design, bool fonts)
        {
            var text = design.ToXml();
            var elements = XmlParser.Parse(text).Child("a:themeElements")!;
            string Slice(string name) => elements.Child(name) is { } x ? text[x.Start..x.End] : "";
            saved.SetText(part, $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<a:themeOverride xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">{Slice("a:clrScheme")}{(fonts ? Slice("a:fontScheme") + Slice("a:fmtScheme") : "")}</a:themeOverride>", Type);
            saved.AddRel(page, "themeOverride", part);
        }
    }

    private static (string Fill, string Text, string? Font, string Cell, string Ground) Seen(Presentation p, int slide)
    {
        var s = p.Slides[slide];
        var look = PageResolver.Of(p, s);
        var box = s.Shapes.First(static x => x is AutoShape { Placeholder: null });
        var title = (AutoShape)s.FindPlaceholder("title")!;
        var run = look.StylesOf(title).Of(title.Text!.Paragraphs[0], title.Text.Paragraphs[0].PropsAt(0));
        var table = s.AllShapes().OfType<TableShape>().Single().Table;
        return (Hex(look.LookOf(box).Fill), Hex(run.Fill), run.Latin, Hex(look.LookOf(table)[0, 0].Fill), Hex(look.BackgroundOf(s).Fill));

        static string Hex(Fill? f) => ((SolidFill)f!).Color.Hex;
    }

    [Fact]
    public void ColorsAndFontsOfTheirOwnCount()
    {
        Handout.Give("theme-override", Deck());
        using var package = OfficePackage.Open(Deck());
        var p = PresentationReader.Read(package);
        Assert.Equal(("156082", "000000", "Aptos Display", "156082", "FFFFFF"), Seen(p, 1));
        Assert.Equal(("D1495B", "FFFFFF", "Trebuchet MS", "D1495B", "33202A"), Seen(p, 2));
        Assert.Equal(("13669C", "0B2239", "Aptos Display", "13669C", "FFFFFF"), Seen(p, 3));
        Assert.Equal(Seen(p, 1), Seen(p, 4));
        // an edit beside it keeps it
        var editor = new PresentationEditor(p, package);
        editor.SelectPage(p.Slides[2].Part);
        editor.AddTextBox(new ShapeBox(0, 0, 1000000, 500000));
        using var saved = OfficePackage.Open(SlideDump.RoundTrip(editor));
        Assert.Equal(package.ReadBytes("ppt/theme/themeOverride1.xml"), saved.ReadBytes("ppt/theme/themeOverride1.xml"));
        Assert.Equal(Seen(p, 2), Seen(PresentationReader.Read(saved), 2));
    }

    [Fact]
    public void TheyComeAlongWithCopies()
    {
        using var package = OfficePackage.Open(Deck());
        var editor = new PresentationEditor(PresentationReader.Read(package), package);
        var own = Seen(editor.Presentation, 2);
        editor.SelectSlides([editor.Presentation.Slides[2].Part]);
        editor.DuplicateSlides();
        Assert.Equal(own, Seen(editor.Presentation, 3));
        Assert.NotEqual(editor.Presentation.Slides[2].ThemeOverride!.Part, editor.Presentation.Slides[3].ThemeOverride!.Part);
        Handout.Give("theme-override-copy", SlideDump.RoundTrip(editor));
        // into another presentation: with their look, also that of the layout, or with ours
        editor.SelectSlides([editor.Presentation.Slides[2].Part, editor.Presentation.Slides[4].Part]);
        var copy = editor.Copy()!;
        using var other = NewPresentation.Create();
        var into = new PresentationEditor(PresentationReader.Read(other), other);
        into.Paste(copy, new PasteOptions { Look = PasteLook.Source });
        Assert.Equal((own, Seen(editor.Presentation, 4)), (Seen(into.Presentation, 1), Seen(into.Presentation, 2)));
        SlideDump.RoundTrip(into);
        into.SelectSlides([into.Presentation.Slides[0].Part]);
        into.Paste(copy);
        Assert.Null(into.Presentation.Slides[1].ThemeOverride);
        Assert.Equal(("156082", "000000", "Aptos Display", "156082", "FFFFFF"), Seen(into.Presentation, 1));
        Handout.Give("theme-override-pasted", SlideDump.RoundTrip(into));
    }

    [Fact]
    public void TheirFontsAreFoundAndReplaced()
    {
        using var package = OfficePackage.Open(Deck());
        var editor = new PresentationEditor(PresentationReader.Read(package), package);
        var part = editor.Presentation.Slides[2].Part;
        Assert.Contains(new FontPlace(part, 0, "theme"), PresentationEditor.Fonts(editor.Presentation, package).Single(static f => f.Name == "Trebuchet MS").Places);
        editor.ReplaceFont("Trebuchet MS", "Georgia");
        Assert.Equal("Georgia", Seen(editor.Presentation, 2).Font);
        Assert.DoesNotContain(PresentationEditor.Fonts(editor.Presentation, package), static f => f.Name == "Trebuchet MS");
        SlideDump.RoundTrip(editor);
        editor.Undo();
        Assert.Equal("Trebuchet MS", Seen(editor.Presentation, 2).Font);
    }

    /// <summary>New colors for the deck are seen on the slide in front, even when it had some of its own; those of others stay.</summary>
    [Fact]
    public void AThemeForTheDeckIsSeenWhereItIsChosen()
    {
        using var package = OfficePackage.Open(Deck());
        var editor = new PresentationEditor(PresentationReader.Read(package), package);
        var design = ThemeGallery.All[1];
        editor.SelectSlides([editor.Presentation.Slides[2].Part]);
        editor.SetColors(design.Variants[0]);
        Assert.Equal(("2F6690", "Trebuchet MS"), (Seen(editor.Presentation, 2).Fill, Seen(editor.Presentation, 2).Font));
        Assert.Equal("13669C", Seen(editor.Presentation, 3).Fill);
        SlideDump.RoundTrip(editor);
        editor.SetFonts(new FontScheme("Mine", "Georgia", "Arial"));
        Assert.Equal("Georgia", Seen(editor.Presentation, 2).Font);
        while (editor.Undo()) ;
        Assert.Equal("D1495B", Seen(editor.Presentation, 2).Fill);
        SlideDump.RoundTrip(editor);
    }

    /// <summary>A whole theme takes the colors of slides, wherever one stands, and leaves the rest and layouts: compared with what PowerPoint did to the same deck.</summary>
    [Fact]
    public void AWholeThemeTakesOwnColorsAsInPowerPoint()
    {
        using var package = OfficePackage.Open(Deck());
        var editor = new PresentationEditor(PresentationReader.Read(package), package);
        editor.SetTheme(ThemeGallery.All[1].ToXml());
        var p = editor.Presentation;
        Assert.Equal(("2F6690", "Trebuchet MS"), (Seen(p, 2).Fill, Seen(p, 2).Font));
        Assert.Equal("13669C", Seen(p, 3).Fill);
        Assert.Equal([null, null, "a:fontScheme a:fmtScheme", null, null, "a:clrScheme"], Own(p));
        SlideDump.RoundTrip(editor);
        if (PowerPointSetupTests.Reference("theme-override", "theme-applied") is { } file)
        {
            using var theirs = OfficePackage.Open(File.ReadAllBytes(file));
            Assert.Equal(Own(PresentationReader.Read(theirs)), Own(p));
        }
        editor.Undo();
        Assert.Equal("D1495B", Seen(editor.Presentation, 2).Fill);

        // what slides, then layouts have of their own
        static string?[] Own(Presentation p) => [.. p.Slides.Select(static s => Names(s.ThemeOverride)), .. p.Masters.SelectMany(static m => m.Layouts).Select(static l => Names(l.ThemeOverride)).Where(static n => n is not null)];

        static string? Names(ThemePart? own) => own is null ? null : string.Join(' ', own.Element.Children.Select(static c => c.Name).Where(static n => n is "a:clrScheme" or "a:fontScheme" or "a:fmtScheme"));
    }
}
