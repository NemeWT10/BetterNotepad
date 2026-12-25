using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Tests.Ribbon;

/// <summary>What only the ribbon of a presentation has: its galleries, the shapes, the DrawingML behind the looks, the tab before Home.</summary>
[Collection(RibbonUi.Name)]
public sealed class SlidesRibbonTests
{
    private const string Wrap = "<x xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\">";

    private static readonly string[] Fixed = ["slides.shape.style", "slides.object.fill.gradient", "slides.object.fill.pattern", "slides.wordart.style", "slides.wordart.insert", "slides.picture.style", "slides.picture.recolor", "slides.table.style", "slides.colors.set", "slides.themefonts.set",
        "slides.background.set", "slides.object.glow", "slides.wordart.glow", "slides.transition", "slides.anim", "slides.anim.add", "slides.anim.sequence"];

    /// <summary>What the view has to supply, because it depends on the file, the text or the computer.</summary>
    private static readonly string[] FromView = ["slides.new.layout", "slides.layout.set", "slides.theme", "slides.variant", "slides.date.insert", "slides.language.all", "slides.language.set", "slides.show.screen"];

    private static XElem Xml(string s) => XmlParser.Parse(Wrap + s + "</x>");

    [Fact]
    public void Every_gallery_has_a_source()
    {
        var asked = RibbonDefinitionTests.AllParts(SlidesRibbon.Definition).OfType<ChoicesPart>().Select(static p => p.Command).Distinct().Order().ToList();
        Assert.Equal(Fixed.Concat(FromView).Concat(["slides.transition.effect", "slides.anim.effect"]).Order().ToList(), asked);
        var g = new SlidesGalleries(new RibbonLabels());
        Assert.All(Fixed, id => Assert.NotEmpty(g.Of(id)!));
        Assert.All(FromView, id => Assert.Null(g.Of(id)));
    }

    [Theory]
    [InlineData("pl")]
    [InlineData("en")]
    public void Choices_have_names_and_different_values(string language)
    {
        var g = new SlidesGalleries(RibbonLayoutTests.Labels(language));
        var lists = Fixed.Select(id => (id, g.Of(id)!)).Concat(g.Of("slides.transition")!.Select(c => ("options of " + c.Value, g.Of("slides.transition.effect", (string)c.Value)!)))
            .Concat(g.Of("slides.anim")!.Select(c => ("options of " + c.Value, g.Of("slides.anim.effect", (string)c.Value)!)));
        foreach (var (id, list) in lists)
        {
            Assert.True(list.Count == list.Select(static c => c.Value).Distinct().Count(), id);
            foreach (var c in list)
            {
                // a missing text would show its key
                Assert.False(RibbonTexts.All.ContainsKey(RibbonTexts.Prefix + c.Label) || c.Label.Contains("option.", StringComparison.Ordinal) || c.Label.Contains("style.", StringComparison.Ordinal) || c.Label.Contains("anim.", StringComparison.Ordinal) || c.Label.Contains("transition.", StringComparison.Ordinal), id + ": " + c.Label);
                Assert.False(c.Heading?.Contains('.') == true, id + ": " + c.Heading);
                if (c.Icon is { } icon) Assert.True(Office.Wpf.Icons.IconArt.Has(icon), icon);
            }
        }
    }

    [Fact]
    public void Choices_are_made_once_and_follow_the_theme_and_the_effect() => Sta.Run(() =>
    {
        var g = new SlidesGalleries(new RibbonLabels());
        var transition = "push";
        var c = new RibbonCommands().Add<string>("slides.transition", v => transition = v, () => RibbonState.Of(transition));
        g.Connect(c);
        IRibbonCommands i = c;
        Assert.Same(i.Choices("slides.shape.style"), i.Choices("slides.shape.style")); // a gallery in the ribbon asks at every refresh
        Assert.Equal(["bottom", "left", "right", "top"], i.Choices("slides.transition.effect").Select(static x => x.Value));
        i.Execute("slides.transition", "cut");
        Assert.Equal(["direct", "black"], i.Choices("slides.transition.effect").Select(static x => x.Value));
        Assert.Empty(i.Choices("slides.anim.effect")); // nothing selected
        var before = i.Choices("slides.background.set");
        g.Theme = Theme.Parse(XmlParser.Parse("<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:themeElements><a:clrScheme name=\"x\"><a:dk1><a:srgbClr val=\"000000\"/></a:dk1><a:lt1><a:srgbClr val=\"FFF000\"/></a:lt1></a:clrScheme></a:themeElements></a:theme>"));
        Assert.NotSame(before, i.Choices("slides.background.set"));
        Assert.Equal(new SolidFill(new Rgba(0xFFFFF000)), ((FillLook)i.Choices("slides.background.set")[0].Look!).Fill);
    });

    [Fact]
    public void Every_look_can_be_painted_on_light_and_dark() => Sta.Run(() =>
    {
        var scale = new TextScale(1.25, TextFormattingMode.Ideal);
        var g = new SlidesGalleries(new RibbonLabels());
        using var dc = new DrawingVisual().RenderOpen();
        ChoiceLook[] own = [new LayoutLook(16.0 / 9, [.. Enum.GetValues<LayoutBoxKind>().Select(static (k, i) => new LayoutBox(k, new Rect(0.05, 0.1 * i, 0.4, 0.3)))]), new SlideThemeLook(new SolidFill(Rgba.White), Rgba.Black, "Calibri", [Rgba.Black, Rgba.White])];
        foreach (var look in Fixed.SelectMany(id => g.Of(id)!).Select(static c => c.Look).OfType<ChoiceLook>().Concat(own))
            foreach (var box in new[] { new Rect(0, 0, 62, 44), new Rect(0, 0, 20, 10) }) look.Draw(dc, "x", box, Skin.Fallback, scale);
    });

    [Fact]
    public void Every_shape_of_the_library_is_offered_once_and_has_a_geometry()
    {
        var offered = SlidesShapes.Insert("x").Parts.OfType<CellsPart>().SelectMany(static p => p.Entries).Select(static e => (string)e.Value!).ToList();
        Assert.Equal(offered.Count, offered.Distinct().Count());
        Assert.All(offered, static n => Assert.NotNull(PresetShapes.Get(SlidesShapes.Of(n).Preset)));
        // the names of the file format this program can draw (lines have names of their own here, and "lineInv" is a line drawn the other way)
        var source = File.ReadAllText(Path.Combine(Root(), "src", "BetterNotepad.Office", "Drawing", "PresetShapes.cs"));
        var table = source[source.IndexOf("string? Definition(string name)", StringComparison.Ordinal)..];
        var known = System.Text.RegularExpressions.Regex.Matches(table, "^        ((?:\"[A-Za-z0-9]+\"(?: or )?)+) =>", System.Text.RegularExpressions.RegexOptions.Multiline).SelectMany(static m => m.Groups[1].Value.Split(" or ")).Select(static n => n.Trim('"')).Where(static n => !PresetShapes.IsLine(n)).ToList();
        Assert.True(known.Count > 150, $"{known.Count} shapes found");
        Assert.Empty(known.Except(offered).ToList());
        Assert.All(SlidesShapes.Change("x").Parts.OfType<CellsPart>().SelectMany(static p => p.Entries), static e => Assert.False(SlidesShapes.Of((string)e.Value!) is { Connector: true } or { IsTextBox: true }));

        static string Root()
        {
            var dir = AppContext.BaseDirectory;
            while (!File.Exists(Path.Combine(dir, "BetterNotepad.sln"))) dir = Path.GetDirectoryName(dir)!;
            return dir;
        }
    }

    [Fact]
    public void Looks_stand_for_DrawingML_the_reader_understands()
    {
        var labels = new RibbonLabels();
        var theme = Theme.Default;
        foreach (var c in SlidesLooks.ShapeStyles(theme, labels))
        {
            var style = Xml(SlidesLooks.ShapeStyle((string)c.Value)).Children[0];
            Assert.Equal(["a:lnRef", "a:fillRef", "a:effectRef", "a:fontRef"], style.Children.Select(static x => x.Name));
            Assert.NotNull(theme.ColorIn(style.Child("a:fontRef")));
        }
        foreach (var c in SlidesLooks.WordArt(theme, labels).Take(18)) Assert.Equal(["a:ln", ((string)c.Value).StartsWith("gradient", StringComparison.Ordinal) ? "a:gradFill" : "a:solidFill", "a:effectLst"], Xml(SlidesLooks.WordArtProperties((string)c.Value)).Children.Select(static x => x.Name));
        foreach (var color in new[] { "<a:srgbClr val=\"336699\"/>", "<a:schemeClr val=\"accent2\"><a:lumMod val=\"75000\"/></a:schemeClr>" })
            foreach (var c in SlidesLooks.Gradients(theme, labels))
                Assert.Equal(2, Assert.IsType<GradientFill>(ShapeLook.ReadFill(Xml(SlidesLooks.Gradient((string)c.Value, color)).Children[0], theme)).Stops.Select(static s => s.Color).Distinct().Count());
        foreach (var s in new[] { "bottomRight", "bottom", "bottomLeft", "right", "center", "left", "topRight", "top", "topLeft" }) Assert.NotNull(ShapeLook.ReadShadow(Xml("<a:effectLst>" + SlidesLooks.Shadow(s) + "</a:effectLst>").Children[0], theme, null));
        foreach (var c in SlidesLooks.Glows(theme, labels)) Assert.True(Xml(SlidesLooks.Glow((string)c.Value)).Children[0].Double("rad") >= 5 * 12700);
        foreach (var c in SlidesLooks.Recolors(theme, labels)) _ = Xml(SlidesLooks.Recolor((string)c.Value));
        Assert.Equal(127000, Xml(SlidesLooks.SoftEdge(10)).Children[0].Double("rad"));
        Assert.Equal("a:reflection", Xml(SlidesLooks.Reflection("half")).Children[0].Name);
        Assert.All(SlidesLooks.ColorSets, static s => Assert.All(new[] { s.Dark2, s.Light2, s.Accent1, s.Accent2, s.Accent3, s.Accent4, s.Accent5, s.Accent6, s.Link, s.VisitedLink }, static c => Assert.NotNull(Rgba.Parse(c))));
        Assert.All(SlidesLooks.TableStyles(theme, labels), static c => Assert.True(Guid.TryParseExact((string)c.Value, "B", out _)));
        // the gallery and the model know the same styles
        Assert.Equal(BetterNotepad.Slides.Resolve.TableStyles.All.Select(static s => s.Id).Order(), SlidesLooks.TableStyles(theme, labels).Select(static c => (string)c.Value).Order());
    }

    /// <summary>What PowerPoint wrote for its own effects: name, option, class, presetID, presetSubtype, seconds.</summary>
    [Theory]
    [InlineData("in.appear", null, "entr", 1, 0, 0)]
    [InlineData("in.fly", null, "entr", 2, 4, 0.5)]
    [InlineData("in.fly", "top", "entr", 2, 1, 0.5)]
    [InlineData("in.fly", "right", "entr", 2, 2, 0.5)]
    [InlineData("in.fly", "left", "entr", 2, 8, 0.5)]
    [InlineData("in.fly", "topLeft", "entr", 2, 9, 0.5)]
    [InlineData("in.fly", "topRight", "entr", 2, 3, 0.5)]
    [InlineData("in.fly", "bottomRight", "entr", 2, 6, 0.5)]
    [InlineData("in.fly", "bottomLeft", "entr", 2, 12, 0.5)]
    [InlineData("out.fly", null, "exit", 2, 4, 0.5)]
    [InlineData("in.fade", null, "entr", 10, 0, 0.5)]
    [InlineData("in.split", null, "entr", 16, 21, 0.5)]
    [InlineData("in.split", "horizontal.in", "entr", 16, 26, 0.5)]
    [InlineData("in.split", "horizontal.out", "entr", 16, 42, 0.5)]
    [InlineData("in.split", "vertical.out", "entr", 16, 37, 0.5)]
    [InlineData("in.wipe", null, "entr", 22, 4, 0.5)]
    [InlineData("in.shape", null, "entr", 6, 16, 2)]
    [InlineData("in.shape", "box.out", "entr", 4, 32, 2)]
    [InlineData("in.shape", "diamond.in", "entr", 8, 16, 2)]
    [InlineData("in.shape", "plus.in", "entr", 13, 16, 2)]
    [InlineData("in.wheel", null, "entr", 21, 1, 2)]
    [InlineData("in.randomBars", null, "entr", 14, 10, 0.5)]
    [InlineData("in.randomBars", "vertical", "entr", 14, 5, 0.5)]
    [InlineData("in.turn", null, "entr", 31, 0, 1)]
    [InlineData("in.float", null, "entr", 42, 0, 1)]
    [InlineData("in.float", "down", "entr", 47, 0, 1)]
    [InlineData("out.float", "down", "exit", 42, 0, 1)]
    [InlineData("out.float", "up", "exit", 47, 0, 1)]
    [InlineData("in.zoom", null, "entr", 53, 16, 0.5)]
    [InlineData("in.zoom", "slide", "entr", 53, 528, 0.5)]
    [InlineData("out.zoom", null, "exit", 53, 32, 0.5)]
    [InlineData("out.zoom", "slide", "exit", 53, 544, 0.5)]
    [InlineData("in.swivel", null, "entr", 45, 0, 2)]
    [InlineData("in.bounce", null, "entr", 26, 0, 2)]
    [InlineData("emph.fillColor", null, "emph", 1, 2, 2)]
    [InlineData("emph.fontColor", null, "emph", 3, 2, 2)]
    [InlineData("emph.size", null, "emph", 6, 0, 2)]
    [InlineData("emph.lineColor", null, "emph", 7, 2, 2)]
    [InlineData("emph.spin", null, "emph", 8, 0, 2)]
    [InlineData("emph.transparency", null, "emph", 9, 0, 0)]
    [InlineData("emph.darken", null, "emph", 24, 0, 0.5)]
    [InlineData("emph.desaturate", null, "emph", 25, 0, 0.5)]
    [InlineData("emph.pulse", null, "emph", 26, 0, 0.5)]
    [InlineData("emph.lighten", null, "emph", 30, 0, 0.5)]
    [InlineData("emph.teeter", null, "emph", 32, 0, 1)]
    public void Animations_have_the_numbers_PowerPoint_writes(string name, string? option, string kind, int id, int subtype, double seconds)
    {
        Assert.Equal((kind, id, subtype), SlidesEffects.Preset(name, option));
        Assert.Equal(seconds, SlidesEffects.DefaultSeconds(name));
    }

    [Theory]
    [InlineData("cut", "black", "<p:cut thruBlk=\"1\"/>")]
    [InlineData("fade", "smooth", "<p:fade/>")]
    [InlineData("push", "bottom", "<p:push dir=\"u\"/>")]
    [InlineData("push", "right", "<p:push/>")]
    [InlineData("push", "left", "<p:push dir=\"r\"/>")]
    [InlineData("push", "top", "<p:push dir=\"d\"/>")]
    [InlineData("wipe", null, "<p:wipe/>")]
    [InlineData("wipe", "bottomRight", "<p:strips/>")]
    [InlineData("wipe", "topRight", "<p:strips dir=\"ld\"/>")]
    [InlineData("cover", "bottomRight", "<p:cover dir=\"lu\"/>")]
    [InlineData("uncover", "topLeft", "<p:pull dir=\"rd\"/>")]
    [InlineData("split", "vertical.in", "<p:split orient=\"vert\" dir=\"in\"/>")]
    [InlineData("split", "horizontal.out", "<p:split/>")]
    [InlineData("reveal", "black.left", "<p14:reveal thruBlk=\"1\" dir=\"r\"/>")]
    [InlineData("reveal", "right", "<p14:reveal/>")]
    [InlineData("randomBars", "horizontal", "<p:randomBar/>")]
    [InlineData("blinds", null, "<p:blinds dir=\"vert\"/>")]
    [InlineData("comb", "vertical", "<p:comb dir=\"vert\"/>")]
    [InlineData("checkerboard", "left", "<p:checker/>")]
    [InlineData("shape", "diamond", "<p:diamond/>")]
    [InlineData("clock", "counterclockwise", "<p14:wheelReverse spokes=\"1\"/>")]
    [InlineData("clock", null, "<p:wheel spokes=\"1\"/>")]
    [InlineData("zoom", "in", "<p:zoom dir=\"in\"/>")]
    [InlineData("flash", null, "<p14:flash/>")]
    [InlineData("none", null, "")]
    public void Transitions_are_the_elements_PowerPoint_writes(string name, string? option, string element) => Assert.Equal(element, SlidesEffects.TransitionElement(name, option));

    /// <summary>Every name of the galleries has its numbers, and the usual option is the first of its list.</summary>
    [Fact]
    public void Every_offered_effect_can_be_written()
    {
        var labels = new RibbonLabels();
        foreach (var name in SlidesEffects.Animations(labels, none: false).Select(static c => (string)c.Value))
        {
            Assert.NotNull(SlidesEffects.Preset(name));
            if (name.StartsWith("emph", StringComparison.Ordinal)) continue;
            var options = SlidesEffects.AnimationOptions(name, Theme.Default, labels).Select(static c => (string)c.Value).ToList();
            if (options.Count == 0) continue;
            Assert.True(SlidesEffects.Preset(name) == SlidesEffects.Preset(name, options[0]) || name == "out.shape", name);
            Assert.Equal(options.Count, options.Select(o => SlidesEffects.Preset(name, o)).Distinct().Count());
        }
        foreach (var name in SlidesEffects.Transitions(labels).Select(static c => (string)c.Value).Where(static n => n != "none"))
        {
            var options = SlidesEffects.TransitionOptions(name, labels).Select(static c => (string)c.Value).ToList();
            Assert.NotEmpty(SlidesEffects.TransitionElement(name));
            if (options.Count == 0) continue;
            Assert.Equal(SlidesEffects.TransitionElement(name), SlidesEffects.TransitionElement(name, options[0]));
            Assert.Equal(options.Count, options.Select(o => SlidesEffects.TransitionElement(name, o)).Distinct().Count());
        }
    }

    /// <summary>PowerPoint's own styles 2, 8, 9, 16, 23, 30 and 37: line, fill, effect, font.</summary>
    [Theory]
    [InlineData("1.accent1", 2, "accent1", null, 1, "lt1", 0, "dk1")]
    [InlineData("2.dk1", 2, "dk1", "15000", 1, "dk1", 0, "lt1")]
    [InlineData("2.accent1", 2, "accent1", "15000", 1, "accent1", 0, "lt1")]
    [InlineData("3.accent1", 3, "lt1", null, 1, "accent1", 1, "lt1")]
    [InlineData("4.accent1", 1, "accent1", null, 2, "accent1", 1, "dk1")]
    [InlineData("5.accent1", 1, "accent1", null, 3, "accent1", 2, "lt1")]
    [InlineData("6.accent1", 0, "accent1", null, 3, "accent1", 3, "lt1")]
    public void Shape_styles_are_those_of_PowerPoint(string value, int line, string lineColor, string? shade, int fill, string fillColor, int effect, string font)
    {
        var style = Xml(SlidesLooks.ShapeStyle(value)).Children[0];
        XElem Color(string part) => style.Child(part)!.Children[0];
        Assert.Equal((line, lineColor, shade), (style.Child("a:lnRef")!.Int("idx"), Color("a:lnRef")["val"], Color("a:lnRef").Child("a:shade")?["val"]));
        Assert.Equal((fill, fillColor), (style.Child("a:fillRef")!.Int("idx"), Color("a:fillRef")["val"]));
        Assert.Equal((effect, value[2..]), (style.Child("a:effectRef")!.Int("idx"), Color("a:effectRef")["val"]));
        Assert.Equal(("minor", font), (style.Child("a:fontRef")!["idx"], Color("a:fontRef")["val"]));
    }

    [Fact]
    public void The_first_sets_are_those_of_a_new_presentation()
    {
        Assert.Equal(new ColorSet("office", "0E2841", "E8E8E8", "156082", "E97132", "196B24", "0F9ED5", "A02B93", "4EA72E", "467886", "96607D"), SlidesLooks.ColorSets[0]);
        Assert.Equal(new FontSet("Aptos Display", "Aptos"), SlidesLooks.FontSets[0]);
    }

    [Fact]
    public void The_classic_WordArt_looks_are_complete()
    {
        var all = SlidesLooks.WordArt(Theme.Default, new RibbonLabels()).Select(static c => (string)c.Value).Where(static v => v.StartsWith("classic", StringComparison.Ordinal)).ToList();
        Assert.Equal(20, all.Count);
        Assert.All(all, static v => Assert.Equal(["a:ln", "fill", "a:effectLst"], Xml(SlidesLooks.WordArtProperties(v)).Children.Select(static x => x.Name.EndsWith("Fill", StringComparison.Ordinal) ? "fill" : x.Name)));
        Assert.Equal("<a:ln w=\"10160\"><a:solidFill><a:schemeClr val=\"accent1\"/></a:solidFill><a:prstDash val=\"solid\"/></a:ln><a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill><a:effectLst><a:outerShdw blurRad=\"38100\" dist=\"32000\" dir=\"5400000\" algn=\"tl\"><a:srgbClr val=\"000000\"><a:alpha val=\"30000\"/></a:srgbClr></a:outerShdw></a:effectLst>", SlidesLooks.WordArtProperties("classic.3"));
        Assert.Equal((false, 100), SlidesLooks.WordArtLetters("classic.5"));
        Assert.Equal((true, 0), SlidesLooks.WordArtLetters("classic.19"));
        Assert.Equal((false, 0), SlidesLooks.WordArtLetters("solid.accent1"));
    }

    /// <summary>Names as the Polish PowerPoint has them.</summary>
    [Fact]
    public void Polish_names_are_those_of_PowerPoint()
    {
        foreach (var (key, name) in new[]
                 {
                     ("slides.tab.shape", "Format kształtu"), ("slides.numbering", "Numeracja"), ("slides.align.center", "Wyśrodkowany"), ("slides.format.clear", "Wyczyść formatowanie"), ("slides.section.collapse", "Zwiń wszystkie"),
                     ("alignto.slide", "Wyrównaj względem slajdu"), ("objalign.middle", "Wyrównaj do środka w pionie"), ("slides.background.hide", "Ukryj grafikę tła"), ("slides.picture.corrections", "Korekcje"), ("slides.picture.crop.fill", "Wypełnij"), ("slides.wordart.clear", "Wyczyść tekst WordArt"),
                     ("slides.anim.earlier", "Przesuń do tyłu"), ("slides.anim.later", "Przesuń do przodu"), ("slides.show.timings", "Użyj chronometrażu"), ("slides.grid.dialog", "Ustawienia siatki…"), ("border.insideh", "Wewnętrzna krawędź pozioma"),
                 }) Assert.Equal(name, RibbonTexts.All[RibbonTexts.Prefix + key].Pl);
    }

    /// <summary>A narrow window keeps the button people press most.</summary>
    [Theory]
    [InlineData("pl", 900)]
    [InlineData("en", 900)]
    public void New_slide_is_there_in_a_narrow_window(string language, double width) => Sta.Run(() =>
        Assert.Contains(RibbonLayoutTests.View("slides", language, width).Body!.Items, static i => i.Item.Id == "slides.new"));

    [Fact]
    public void The_slide_master_tab_stands_before_the_others() => Sta.Run(() =>
    {
        var v = RibbonLayoutTests.View("slides", "pl", 1500);
        Assert.Equal("slides.tab.home", v.SelectedTab);
        v.SetContexts(["master", "shape"], open: "master");
        RibbonLayoutTests.Lay(v, 1500);
        Assert.Equal("slides.tab.master", v.SelectedTab);
        Assert.Equal("slides.tab.master", v.Strip.Tabs[0].Tab.Id);
        Assert.Equal("slides.tab.shape", v.Strip.Tabs[^1].Tab.Id);
        double Left(TabHeader t) => VisualTreeHelper.GetOffset(t).X;
        Assert.Equal(8, Left(v.Strip.Tabs[1]) - Left(v.Strip.Tabs[0]) - v.Strip.Tabs[0].DesiredSize.Width, 0.01);
        Assert.Equal(0, Left(v.Strip.Tabs[2]) - Left(v.Strip.Tabs[1]) - v.Strip.Tabs[1].DesiredSize.Width, 0.01);
        v.SetContexts([]);
        Assert.Equal("slides.tab.home", v.SelectedTab);
    });

    [Fact]
    public void The_shapes_scroll_instead_of_filling_the_screen() => Sta.Run(() =>
    {
        var v = RibbonLayoutTests.View("slides", "en", 1500);
        var item = v.Definition.Items(v.Definition.Tabs[0]).First(static i => i.Id == "slides.shape");
        var content = PopupContent.Make(item.Popup!, v.Host, 0);
        content.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
        Assert.Equal(item.Popup!.MaxHeight, content.DesiredSize.Height);
        Assert.InRange(content.DesiredSize.Width, 360, 400);
    });

    /// <summary>The first tab holds no gallery that has to be drawn; what a presentation waits for is one layout pass.</summary>
    [Fact]
    public void The_first_tab_asks_for_no_choices() =>
        Assert.DoesNotContain(SlidesRibbon.Definition.Items(SlidesRibbon.Definition.Tabs[0]), static i => i.Kind == RibbonKind.Gallery);
}
