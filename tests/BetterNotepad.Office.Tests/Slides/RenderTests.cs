using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Tests.Drawing;
using BetterNotepad.Office.Wpf.Fonts;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf;
using BetterNotepad.Slides.Wpf.Rendering;
using BetterNotepad.Slides.Wpf.Typesetting;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>Slides drawn: places, order, what shows and what does not, and what stays the same object between two versions of a slide.</summary>
public sealed class RenderTests
{
    private static readonly SceneOptions Edit = new(SceneUse.Edit) { DecodeInPlace = true, Prompts = true }, Show = new(SceneUse.Show) { DecodeInPlace = true };

    private static SlideRenderer Renderer(OfficePackage package) => new(package, new TextLayouter());

    private static ISlideScene Scene((OfficePackage Package, Presentation Presentation) deck, SceneOptions? options = null) => Renderer(deck.Package).Create(deck.Presentation, deck.Presentation.Slides[0], options ?? Show);

    /// <summary>The slide as pixels, one for a point.</summary>
    private static Func<double, double, Color> Pixels(ISlideScene scene)
    {
        int w = (int)scene.Width, h = (int)scene.Height;
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen()) scene.Draw(dc);
        var bitmap = new RenderTargetBitmap(w, h, 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(visual);
        var d = new byte[w * h * 4];
        bitmap.CopyPixels(d, w * 4, 0);
        return (x, y) =>
        {
            var o = ((int)y * w + (int)x) * 4;
            return Color.FromArgb(d[o + 3], d[o + 2], d[o + 1], d[o]);
        };
    }

    private static readonly Color Red = Color.FromRgb(255, 0, 0), Blue = Color.FromRgb(0, 0, 255), White = Colors.White;

    private static void Near(double expected, double actual, double within = 0.01) => Assert.InRange(actual, expected - within, expected + within);

    private static void Near(Rect expected, Rect actual, double within = 0.01)
    {
        Near(expected.X, actual.X, within);
        Near(expected.Y, actual.Y, within);
        Near(expected.Width, actual.Width, within);
        Near(expected.Height, actual.Height, within);
    }

    /// <summary>A PNG of one color.</summary>
    internal static byte[] Png(int width, int height, Color color)
    {
        var d = new byte[width * height * 4];
        for (var i = 0; i < d.Length; i += 4) (d[i], d[i + 1], d[i + 2], d[i + 3]) = (color.B, color.G, color.R, color.A);
        var encoder = new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(BitmapSource.Create(width, height, 96, 96, PixelFormats.Bgra32, null, d, width * 4)));
        var ms = new MemoryStream();
        encoder.Save(ms);
        return ms.ToArray();
    }

    [Theory, MemberData(nameof(SlideSamples.Corpus), MemberType = typeof(SlideSamples))]
    public void EveryPageOfTheCorpusDraws(string path)
    {
        if (path.Length == 0) return;
        var (package, p) = SlideSamples.Open(path);
        using (package)
        {
            var renderer = Renderer(package);
            foreach (var page in p.Slides.Take(20).Cast<SlidePage>().Concat(p.Masters).Concat(p.Masters.SelectMany(static m => m.Layouts)).Concat(p.Slides.Take(3).Select(static s => s.Notes).OfType<NotesPage>()))
            {
                var scene = renderer.Create(p, page, Edit);
                var g = new DrawingGroup();
                using (var dc = g.Open()) scene.Draw(dc);
                Assert.False(g.Bounds.IsEmpty);
                foreach (var s in scene.Shapes)
                {
                    Assert.Same(s, scene.Find(s.Shape.Id));
                    Assert.False(s.Bounds.IsEmpty);
                    Assert.True(double.IsFinite(s.Bounds.Width + s.Bounds.Height + s.Bounds.X + s.Bounds.Y));
                    Assert.True(s.Outline.IsFrozen);
                }
            }
        }
    }

    [Fact]
    public void BackgroundMasterAndLayoutLieUnderTheSlide()
    {
        string[] slides = [Deck.Shape(10, 200, 200, 100, 100, Deck.Blue)];
        var master = Deck.Shape(20, 150, 150, 100, 100);
        var layout = Deck.Shape(21, 400, 150, 100, 100);
        var scene = Scene(Deck.Make(slides, master, layout));
        var at = Pixels(scene);
        Assert.Equal(White, at(5, 5));
        Assert.Equal(Red, at(160, 160));
        Assert.Equal(Blue, at(220, 220));
        Assert.Equal(Red, at(450, 200));
        Assert.Null(scene.Find(20));
        // without the master's shapes the background stays
        at = Pixels(Scene(Deck.Make(slides, master, layout, "showMasterSp=\"0\"", $"<p:bg><p:bgPr>{Deck.Red}<a:effectLst/></p:bgPr></p:bg>")));
        Assert.Equal(Red, at(5, 5));
        Assert.Equal(Blue, at(220, 220));
        at = Pixels(Scene(Deck.Make(slides, master, layout, background: $"<p:bg><p:bgPr>{Deck.Red}<a:effectLst/></p:bgPr></p:bg>"), Show with { NoBackground = true }));
        Assert.Equal(0, at(5, 5).A);
    }

    [Fact]
    public void HiddenShapesAreNotThere()
    {
        var scene = Scene(Deck.Of(Deck.Shape(10, 0, 0, 100, 100).Replace("name=", "hidden=\"1\" name=")));
        Assert.Empty(scene.Shapes);
        Assert.Equal(White, Pixels(scene)(50, 50));
    }

    [Fact]
    public void EmptyPlaceholdersSpeakOnlyOnTheCanvas()
    {
        var deck = Deck.Of(Deck.Placeholder(2, "title", 0, 0, 0, 0, ""));
        Assert.Empty(Scene(deck).Shapes);
        var title = Assert.Single(Scene(deck, Edit).Shapes);
        // the place comes from the layout
        Near(new Rect(60, 30, 840, 90), Rect.Transform(new Rect(0, 0, title.Width, title.Height), title.ToPage));
        Assert.NotNull(title.Text);
        Assert.True(title.IsSolid);
        // typed in it shows everywhere
        Assert.Single(Scene(Deck.Of(Deck.Placeholder(2, "title", 0, 0, 0, 0, "Words"))).Shapes);
    }

    [Theory]
    [InlineData("", 1, 0)]
    [InlineData("rot=\"5400000\"", 0, 1)]
    [InlineData("flipH=\"1\"", 1, 0)]
    [InlineData("flipV=\"1\"", -1, 0)] // stands on its head
    [InlineData("flipH=\"1\" flipV=\"1\"", -1, 0)]
    [InlineData("rot=\"5400000\" flipH=\"1\"", 0, 1)]
    public void WritingIsNeverMirrored(string turn, double x, double y)
    {
        var s = Scene(Deck.Of(Deck.Shape(10, 100, 100, 200, 80, turn: turn, text: "Words"))).Shapes[0];
        var m = s.TextToShape * s.ToPage;
        Assert.True(m.Determinant > 0.99);
        var right = m.Transform(new Vector(1, 0));
        Near(x, right.X);
        Near(y, right.Y);
        // the text's middle is the shape's
        var middle = m.Transform(new Point(s.Text!.Width / 2, s.Text.Height / 2));
        Near(200, middle.X);
        Near(140, middle.Y);
    }

    [Fact]
    public void UprightTextStaysUpright()
    {
        var s = Scene(Deck.Of(Deck.Shape(10, 100, 100, 200, 80, turn: "rot=\"5400000\"", text: "Words", body: "upright=\"1\""))).Shapes[0];
        // the words run from left to right in the middle of what is seen: a box as wide as the shape is high
        var words = Rect.Transform(s.Text!.Lines[0].Box, s.TextToShape * s.ToPage);
        Assert.True(words.Width > words.Height);
        Assert.InRange(words.X, 160, 175);
        Assert.InRange(words.Y, 40, 50);
    }

    [Fact]
    public void MembersOfGroupsStandWhereTheGroupPutsThem()
    {
        // the group is twice as large as its own measures say, mirrored and turned by 90 degrees
        var frame = "<a:xfrm rot=\"5400000\" flipH=\"1\"><a:off x=\"1270000\" y=\"1270000\"/><a:ext cx=\"5080000\" cy=\"2540000\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"2540000\" cy=\"1270000\"/></a:xfrm>";
        var scene = Scene(Deck.Of(Deck.Group(5, frame, Deck.Shape(6, 0, 0, 50, 20) + Deck.Shape(7, 150, 80, 50, 20, Deck.Blue))));
        var group = Assert.Single(scene.Shapes);
        Assert.Equal(2, group.Children.Count);
        Assert.Same(group.Children[0], scene.Find(6));
        // the box 100, 100, 400 x 200 turned around (300, 200)
        Near(new Rect(200, 0, 200, 400), Rect.Transform(new Rect(0, 0, group.Width, group.Height), group.ToPage));
        Near(100, group.Children[0].Width);
        Near(40, group.Children[0].Height);
        // upper left → mirrored to the upper right → turned to the lower right
        Near(new Rect(360, 300, 40, 100), Rect.Transform(new Rect(0, 0, 100, 40), group.Children[0].ToPage));
        var at = Pixels(scene);
        Assert.Equal(Red, at(380, 350));
        Assert.Equal(Blue, at(220, 50));
    }

    [Fact]
    public void AGroupsFillSpreadsOverItsMembers()
    {
        // three colors: with two the way between them would not be straight
        const string gradient = "<a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"000000\"/></a:gs><a:gs pos=\"50000\"><a:srgbClr val=\"800000\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"FF0000\"/></a:gs></a:gsLst><a:lin ang=\"0\"/></a:gradFill>";
        var frame = Deck.Transform(100, 100, 400, 100).Replace("</a:xfrm>", "<a:chOff x=\"1270000\" y=\"1270000\"/><a:chExt cx=\"5080000\" cy=\"1270000\"/></a:xfrm>");
        var at = Pixels(Scene(Deck.Of(Deck.Group(5, frame, Deck.Shape(6, 100, 100, 100, 100, "<a:grpFill/>") + Deck.Shape(7, 400, 100, 100, 100, "<a:grpFill/>"), gradient))));
        Assert.InRange(at(110, 150).R, 0, 20);
        Assert.InRange(at(190, 150).R, 45, 70);
        Assert.InRange(at(490, 150).R, 235, 255);
    }

    [Theory]
    // red of a gradient from DAE3F3 to 4472C4 as PowerPoint draws it
    [InlineData(0.109, 214)]
    [InlineData(0.207, 208)]
    [InlineData(0.306, 198)]
    [InlineData(0.405, 183)]
    [InlineData(0.503, 164)]
    [InlineData(0.602, 142)]
    [InlineData(0.701, 118)]
    [InlineData(0.799, 96)]
    [InlineData(0.898, 80)]
    public void TwoColorsMixLikeInPowerPoint(double at, int red)
    {
        const string gradient = "<a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"DAE3F3\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"4472C4\"/></a:gs></a:gsLst><a:lin ang=\"0\"/></a:gradFill>";
        var pixels = Pixels(Scene(Deck.Of(Deck.Shape(10, 100, 100, 500, 100, gradient))));
        Assert.InRange(pixels(100 + 500 * at, 150).R, red - 3, red + 3);
        // with a color that can be seen through, the way is straight
        pixels = Pixels(Scene(Deck.Of(Deck.Shape(10, 100, 100, 500, 100, "<a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"000000\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"000000\"><a:alpha val=\"0\"/></a:srgbClr></a:gs></a:gsLst><a:lin ang=\"0\"/></a:gradFill>"))));
        Assert.InRange(pixels(100 + 500 * at, 150).R, 255 * at - 3, 255 * at + 3);
    }

    [Fact]
    public void AShapeCanShowTheBackground()
    {
        var at = Pixels(Scene(Deck.Make([Deck.Shape(9, 0, 0, 480, 540, Deck.Blue) + Deck.Shape(10, 100, 100, 100, 100, "", turn: "rot=\"2700000\"", attributes: "useBgFill=\"1\"")], background: $"<p:bg><p:bgPr>{Deck.Red}<a:effectLst/></p:bgPr></p:bg>")));
        Assert.Equal(Blue, at(50, 50));
        Assert.Equal(Red, at(150, 150));
    }

    [Fact]
    public void WhatDidNotChangeStaysTheSameObject()
    {
        var (package, p) = Deck.Make([Deck.Shape(10, 0, 0, 50, 50, text: "One") + Deck.Shape(11, 100, 0, 50, 50, text: "Two") + Deck.Group(12, Deck.Transform(200, 0, 100, 100), Deck.Shape(13, 200, 0, 10, 10) + Deck.Shape(14, 250, 0, 10, 10))], Deck.Shape(20, 0, 400, 50, 50));
        var renderer = Renderer(package);
        var before = renderer.Create(p, p.Slides[0], Show);
        Assert.Same(before, renderer.Create(p, p.Slides[0], Show with { Now = Show.Now.AddHours(2) }));

        var page = p.Slides[0].WithShape(11, static s => s.Change(static (e, x) => e.SetAttribute(BetterNotepad.Slides.Model.Shape.NamesOf(x)!, "name", "Other")));
        page = page.WithShape(14, static s => s.Change(static (e, x) => e.SetAttribute(BetterNotepad.Slides.Model.Shape.NamesOf(x)!, "name", "Other")));
        var next = p.With(page);
        var after = renderer.Create(next, page, Show);
        Assert.Same(before.Find(10), after.Find(10));
        Assert.NotSame(before.Find(11), after.Find(11));
        Assert.NotSame(before.Find(12), after.Find(12));
        Assert.Same(before.Find(13), after.Find(13));
        Assert.NotSame(before.Find(14), after.Find(14));
        // another purpose has scenes of its own, and after a release everything is made anew
        Assert.NotSame(after.Find(10), renderer.Create(next, page, new SceneOptions(SceneUse.Thumbnail)).Find(10));
        renderer.Release();
        Assert.NotSame(after.Find(10), renderer.Create(next, page, Show).Find(10));
    }

    [Fact]
    public void NumbersFollowTheSlide()
    {
        const string number = "<a:fld id=\"{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}\" type=\"slidenum\"><a:t>9</a:t></a:fld>";
        var (package, p) = Deck.Make([Deck.Shape(10, 0, 0, 50, 50), Deck.Shape(10, 0, 0, 50, 50, text: number)], Deck.Shape(20, 0, 400, 50, 50, "<a:noFill/>", text: number));
        var renderer = Renderer(package);
        var first = (SlideScene)renderer.Create(p, p.Slides[0], Show);
        Assert.Contains(first.AllPieces, static s => s.Number == 1);
        var second = (SlideScene)renderer.Create(p, p.Slides[1], Show);
        Assert.Equal(2, second.AllPieces.Count(static s => s.Number == 2));
        // the slide moved to the front
        var moved = p with { Slides = [p.Slides[1], p.Slides[0]] };
        Assert.Equal(2, ((SlideScene)renderer.Create(moved, moved.Slides[0], Show)).AllPieces.Count(static s => s.Number == 1));
    }

    [Fact]
    public void RowsGrowWithTheirText()
    {
        var rows = Deck.Row(20, Deck.Cell("a\nb\nc"), Deck.Cell("x")) + Deck.Row(100, Deck.Cell("wide", "gridSpan=\"2\""), Deck.Cell("", "hMerge=\"1\""));
        var s = Scene(Deck.Of(Deck.Table(10, 100, 50, [200, 100], rows))).Shapes[0];
        var t = s.Table!;
        Assert.InRange(t.RowHeights[0], 60, 80);
        Near(100, t.RowHeights[1]);
        Near(t.RowHeights[0] + 100, s.Height);
        Near(new Rect(100, 50, 300, s.Height), Rect.Transform(new Rect(0, 0, s.Width, s.Height), s.ToPage));
        Near(new Rect(0, t.RowHeights[0], 300, 100), t.CellBox(1, 1));
        Assert.Equal((1, 0), t.HitTest(new Point(250, t.RowHeights[0] + 5)));
        Assert.Equal((0, 1), t.HitTest(new Point(250, 5)));
        Assert.Null(t.HitTest(new Point(-5, 5)));
        Assert.Same(t.CellText(1, 0), t.CellText(1, 1));
    }

    [Fact]
    public void ARightToLeftTableStartsOnTheRight()
    {
        var t = Scene(Deck.Of(Deck.Table(10, 0, 0, [200, 100], Deck.Row(20, Deck.Cell("1"), Deck.Cell("2")), "rtl=\"1\""))).Shapes[0].Table!;
        Near(100, t.CellBox(0, 0).X);
        Near(0, t.CellBox(0, 1).X);
    }

    [Fact]
    public void PicturesAreCroppedAndArriveLater()
    {
        // left half red, right half blue
        var pixels = new byte[40 * 20 * 4];
        for (var i = 0; i < pixels.Length; i += 4) (pixels[i], pixels[i + 2], pixels[i + 3]) = i / 4 % 40 < 20 ? ((byte)0, (byte)255, (byte)255) : ((byte)255, (byte)0, (byte)255);
        var encoder = new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(BitmapSource.Create(40, 20, 96, 96, PixelFormats.Bgra32, null, pixels, 160)));
        var ms = new MemoryStream();
        encoder.Save(ms);
        string? relation = null;
        var (package, p) = Deck.Make([Deck.Picture(10, 100, 100, 100, 100, "rId77", source: "<a:srcRect l=\"50000\"/>")], more: k =>
        {
            k.SetPart("ppt/media/image1.png", ms.ToArray(), "image/png");
            relation = k.AddRel("ppt/slides/slide1.xml", "image", "ppt/media/image1.png", id: "rId77");
        });
        Assert.Equal("rId77", relation);
        var at = Pixels(Renderer(package).Create(p, p.Slides[0], Show));
        Assert.Equal(Blue, at(105, 150));
        Assert.Equal(Blue, at(195, 150));
        Assert.Equal(White, at(95, 150));

        var scene = Renderer(package).Create(p, p.Slides[0], new SceneOptions(SceneUse.Edit));
        using var ready = new ManualResetEventSlim();
        scene.Ready += ready.Set;
        Assert.True(scene.IsLoading);
        Assert.Equal(White, Pixels(scene)(150, 150));
        Assert.True(ready.Wait(60000));
        GC.KeepAlive(scene);
    }

    [Fact]
    public void AMissingPictureAndUnknownThingsAreBoxes()
    {
        const string odd = "<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"11\" name=\"Odd\"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x=\"3810000\" y=\"1270000\"/><a:ext cx=\"1270000\" cy=\"1270000\"/></p:xfrm><a:graphic><a:graphicData uri=\"urn:odd\"><odd/></a:graphicData></a:graphic></p:graphicFrame>";
        var scene = Scene(Deck.Of(Deck.Picture(10, 100, 100, 100, 100, "rId99") + odd));
        Assert.Equal(2, scene.Shapes.Count);
        var at = Pixels(scene);
        Assert.NotEqual(White, at(110, 110));
        Assert.NotEqual(White, at(310, 110));
        Near(new Rect(300, 100, 100, 100), scene.Shapes[1].Bounds);
    }

    [Fact]
    public void AHardShadowIsACopyOfTheShape()
    {
        const string shadow = Deck.Red + "<a:effectLst><a:outerShdw dist=\"254000\" dir=\"0\" algn=\"ctr\" rotWithShape=\"0\"><a:srgbClr val=\"0000FF\"/></a:outerShdw></a:effectLst>";
        var scene = Scene(Deck.Of(Deck.Shape(10, 100, 100, 50, 50, shadow, turn: "rot=\"5400000\"")));
        var at = Pixels(scene);
        Assert.Equal(Red, at(125, 125));
        // to the right on the page although the shape is turned
        Assert.Equal(Blue, at(165, 125));
        Assert.Equal(White, at(125, 155));
        Assert.True(scene.Shapes[0].Bounds.Right >= 169);
    }

    [Fact]
    public void SoftEffectsAreStrongestAtTheShape()
    {
        const string glow = Deck.Red + "<a:effectLst><a:glow rad=\"254000\"><a:srgbClr val=\"0000FF\"/></a:glow></a:effectLst>", soft = Deck.Red + "<a:effectLst><a:softEdge rad=\"254000\"/></a:effectLst>";
        var at = Pixels(Scene(Deck.Of(Deck.Shape(10, 100, 100, 100, 100, glow) + Deck.Shape(11, 400, 100, 100, 100, soft))));
        Assert.InRange(at(97, 150).R, 0, 60);
        Assert.InRange(at(90, 150).R, 80, 180);
        Assert.InRange(at(78, 150).R, 240, 255);
        Assert.Equal(Red, at(450, 150));
        Assert.InRange(at(402, 150).G, 200, 255);
    }

    [Fact]
    public void LinesAreHitOnlyOnTheirStroke()
    {
        const string line = "<a:noFill/><a:ln w=\"25400\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill></a:ln>";
        var shapes = Scene(Deck.Of(Deck.Shape(10, 100, 100, 100, 100, line) + Deck.Shape(11, 100, 100, 100, 100, line, text: "Words"))).Shapes;
        Assert.False(shapes[0].Outline.FillContains(new Point(50, 50)));
        Assert.True(shapes[0].Outline.FillContains(new Point(0.5, 50)));
        Assert.False(shapes[0].IsSolid);
        Assert.True(shapes[1].Outline.FillContains(new Point(50, 50)));
        Assert.True(shapes[1].IsSolid);
    }

    [Fact]
    public void TextStaysTextInAPdf()
    {
        const string effects = Deck.Red + "<a:effectLst><a:outerShdw blurRad=\"127000\" dist=\"63500\" dir=\"2700000\"><a:srgbClr val=\"000000\"/></a:outerShdw></a:effectLst>";
        var (package, p) = Deck.Of(Deck.Shape(10, 100, 100, 300, 100, effects, text: "Findable words"));
        var scene = Renderer(package).Create(p, p.Slides[0], new SceneOptions(SceneUse.Print));
        var folder = Directory.CreateDirectory(Path.Combine(AppContext.BaseDirectory, "slides-out")).FullName;
        var path = Path.Combine(folder, "scene.pdf");
        PdfWriter.Write([new PrintPage(scene.Width, scene.Height, scene.Draw)], path);
        Assert.Contains("Findable words", Printing.PdfCheck.Text(path, 0));
    }

    [Fact]
    public void CoverIsExactAndBlurKeepsItsSum()
    {
        var map = AlphaMap.Of(new Rect(0, 0, 40, 40), 1);
        map.Add(new RectangleGeometry(new Rect(10.5, 10, 10, 10.5)), Matrix.Identity);
        Near(0.5, map.Values[15 * 40 + 10]);
        Near(1, map.Values[15 * 40 + 11]);
        Near(0.5, map.Values[15 * 40 + 20]);
        Near(105, map.Values.Sum(), 0.6);
        var soft = map.Blurred(2);
        Near(105, soft.Values.Sum(), 1.5);
        Assert.InRange(soft.Values[15 * 40 + 10], 0.35f, 0.6f);
        var d = map.Distances();
        Near(5, d[15 * 40 + 5], 0.6);
        Near(-5, d[15 * 40 + 15], 0.6);
    }

    // ───────────── PowerPoint's ways ─────────────

    [Fact]
    public void RoundColorsReachTheirEndOnTheCircleAroundTheBox()
    {
        // the light stands in the upper left: to the left it is soon dark, to the right late
        const string round = "<a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FFFFFF\"/></a:gs><a:gs pos=\"50000\"><a:srgbClr val=\"808080\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"000000\"/></a:gs></a:gsLst><a:path path=\"circle\"><a:fillToRect l=\"20000\" t=\"10000\" r=\"80000\" b=\"90000\"/></a:path></a:gradFill>";
        var at = Pixels(Scene(Deck.Of(Deck.Shape(10, 0, 0, 960, 540, round))));
        Assert.InRange(at(192, 54).R, 245, 255);
        Assert.InRange(at(10, 60).R, 255 * 0.12, 255 * 0.24); // 0.82 of the way
        Assert.InRange(at(600, 30).R, 255 * 0.42, 255 * 0.52);
        Assert.InRange(at(955, 535).R, 0, 12);
    }

    [Fact]
    public void PatternsLieOnThePageLikeWallpaper()
    {
        const string pattern = "<a:pattFill prst=\"smGrid\"><a:fgClr><a:srgbClr val=\"000000\"/></a:fgClr><a:bgClr><a:srgbClr val=\"FFFFFF\"/></a:bgClr></a:pattFill>";
        // two shapes side by side, one of them turned: the grid goes through
        var one = Pixels(Scene(Deck.Of(Deck.Shape(10, 100, 100, 100, 100, pattern))));
        var two = Pixels(Scene(Deck.Of(Deck.Shape(10, 100, 100, 50, 100, pattern) + Deck.Shape(11, 125, 125, 100, 50, pattern, turn: "rot=\"5400000\""))));
        for (var x = 105; x < 195; x += 7)
            for (var y = 105; y < 195; y += 7) Assert.InRange(two(x, y).R - one(x, y).R, -3, 3);
    }

    [Fact]
    public void AShadowTurnsAndMirrorsWithItsShapeOnlyWhenItSaysSo()
    {
        static string Look(string turns) => Deck.Red + $"<a:effectLst><a:outerShdw dist=\"254000\" dir=\"0\" algn=\"ctr\" rotWithShape=\"{turns}\"><a:srgbClr val=\"0000FF\"/></a:outerShdw></a:effectLst>";
        var with = Pixels(Scene(Deck.Of(Deck.Shape(10, 100, 100, 50, 50, Look("1"), turn: "flipH=\"1\"") + Deck.Shape(11, 300, 100, 50, 50, Look("1"), turn: "rot=\"5400000\""))));
        Assert.Equal(Blue, with(90, 125));
        Assert.Equal(Blue, with(325, 160));
        var page = Pixels(Scene(Deck.Of(Deck.Shape(10, 100, 100, 50, 50, Look("0"), turn: "flipH=\"1\"") + Deck.Shape(11, 300, 100, 50, 50, Look("0"), turn: "rot=\"5400000\""))));
        Assert.Equal(Blue, page(160, 125));
        Assert.Equal(Blue, page(360, 125));
    }

    [Fact]
    public void WordsAloneThrowAShadowButDoNotGlow()
    {
        var scene = Scene(Deck.Of(Deck.Shape(10, 100, 100, 200, 50, "<a:noFill/><a:effectLst><a:glow rad=\"254000\"><a:srgbClr val=\"0000FF\"/></a:glow></a:effectLst>", text: "Words")
            + Deck.Shape(11, 100, 200, 200, 50, "<a:noFill/><a:effectLst><a:outerShdw dist=\"381000\" dir=\"5400000\" algn=\"ctr\" rotWithShape=\"0\"><a:srgbClr val=\"0000FF\"/></a:outerShdw></a:effectLst>", text: "Words")));
        var at = Pixels(scene);
        int Blues(int top, int bottom) => Enumerable.Range(100, 200).Sum(x => Enumerable.Range(top, bottom - top).Count(y => at(x, y) is { B: > 200, R: < 120 }));
        Assert.Equal(0, Blues(80, 170));
        Assert.True(Blues(230, 260) > 20);
    }

    [Fact]
    public void AnEmptyPlaceholderThatIsPaintedShows()
    {
        var painted = Deck.Placeholder(2, "body", 100, 100, 100, 100, "", 1).Replace("</a:xfrm></p:spPr>", $"</a:xfrm>{Deck.Red}</p:spPr>");
        var scene = Scene(Deck.Of(painted));
        Assert.Equal(Red, Pixels(scene)(150, 150));
        Assert.Null(Assert.Single(scene.Shapes).Text);
    }

    [Fact]
    public void AFrameLiesAroundThePicture()
    {
        var (package, p) = Deck.Make([Deck.Picture(10, 100, 100, 100, 100, "rId77", look: "<a:ln w=\"127000\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill><a:miter/></a:ln>")], more: k =>
        {
            k.SetPart("ppt/media/image1.png", Png(4, 4, Blue), "image/png");
            k.AddRel("ppt/slides/slide1.xml", "image", "ppt/media/image1.png", id: "rId77");
        });
        var scene = Renderer(package).Create(p, p.Slides[0], Show);
        var at = Pixels(scene);
        Assert.Equal(Blue, at(101, 150));
        Assert.Equal(Red, at(98, 150));
        Assert.Equal(Red, at(91, 150));
        Assert.Equal(White, at(88, 150));
        Near(new Rect(90, 90, 120, 120), scene.Shapes[0].Bounds, 0.1);
    }

    [Fact]
    public void OpenDoubleLinesHaveTwoBands()
    {
        const string line = "<a:ln w=\"381000\" cmpd=\"thickThin\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></a:ln>";
        var at = Pixels(Scene(Deck.Of(Deck.Shape(10, 100, 200, 300, 0, line, "line"))));
        // 30 points: 18 thick, 6 free, 6 thin
        Assert.Equal(Red, at(250, 190));
        Assert.Equal(Red, at(250, 201));
        Assert.Equal(White, at(250, 206));
        Assert.Equal(Red, at(250, 212));
        Assert.Equal(White, at(250, 217));
    }

    [Fact]
    public void RoundEndsBelongToADash()
    {
        static string Line(string cap) => $"<a:ln w=\"254000\" cap=\"{cap}\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill><a:prstDash val=\"dash\"/></a:ln>";
        var at = Pixels(Scene(Deck.Of(Deck.Shape(10, 100, 100, 300, 0, Line("rnd"), "line") + Deck.Shape(11, 100, 200, 300, 0, Line("flat"), "line"))));
        // four widths of 20 points, then three free
        Assert.Equal(Red, at(165, 100));
        Assert.Equal(White, at(175, 100));
        Assert.Equal(Red, at(175, 200));
        Assert.Equal(White, at(185, 200));
    }

    [Fact]
    public void ACameraMovesTheFaceAndShowsTheSides()
    {
        static string Look(string camera, string more = "") => Deck.Red + $"<a:scene3d><a:camera prst=\"{camera}\"/><a:lightRig rig=\"threePt\" dir=\"t\"/></a:scene3d><a:sp3d {more}/>";
        var s = Scene(Deck.Of(Deck.Shape(10, 300, 200, 150, 100, Look("isometricLeftDown")))).Shapes[0];
        // measured on PowerPoint's picture of the same box
        var middle = new Point(375, 250);
        Near(new Rect(middle.X - 53.2, middle.Y - 71.3, 106.4, 142.6), s.Bounds, 1.5);
        var thick = Scene(Deck.Of(Deck.Shape(10, 300, 200, 150, 100, Look("obliqueTopRight", "extrusionH=\"381000\""), text: "Words")));
        Near(new Rect(300, 193.8, 156.2, 106.2), thick.Shapes[0].Bounds, 0.5);
        var at = Pixels(thick);
        Assert.InRange(at(454, 230).R, 10, 90); // the right side lies in the dark
        Assert.InRange(at(350, 196).R, 120, 220);
        Assert.True(at(310, 210).R > 250);
    }

    [Fact]
    public void ABevelIsLightAboveAndDarkBelow()
    {
        const string gray = "<a:solidFill><a:srgbClr val=\"808080\"/></a:solidFill><a:scene3d><a:camera prst=\"orthographicFront\"/><a:lightRig rig=\"threePt\" dir=\"t\"/></a:scene3d><a:sp3d><a:bevelT w=\"254000\" h=\"254000\" prst=\"angle\"/></a:sp3d>";
        var at = Pixels(Scene(Deck.Of(Deck.Shape(10, 100, 100, 200, 200, gray))));
        int flat = at(200, 200).R, above = at(200, 110).R, below = at(200, 290).R, right = at(290, 200).R;
        Assert.True(above >= flat);
        Assert.True(below < flat * 0.7);
        Assert.True(right < flat * 0.7);
    }

    [Fact]
    public void BentTextFillsItsRoom()
    {
        static string Warped(string form) => Deck.Shape(10, 100, 100, 300, 120, "<a:noFill/>", text: "<a:pPr algn=\"ctr\"/><a:r><a:t>Warped</a:t></a:r>", body: "wrap=\"none\" lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\"").Replace("lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\"/>", $"lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\"><a:prstTxWarp prst=\"{form}\"><a:avLst/></a:prstTxWarp></a:bodyPr>");
        static Rect Ink(ISlideScene scene)
        {
            var g = new DrawingGroup();
            using (var dc = g.Open())
            {
                dc.PushTransform(new MatrixTransform(scene.Shapes[0].ToPage));
                scene.Shapes[0].Draw(dc);
                dc.Pop();
            }
            return g.Bounds;
        }

        Near(new Rect(100, 100, 300, 120), Ink(Scene(Deck.Of(Warped("textPlain")))), 1);
        // the lower edge of the triangle stays, the upper one falls to both sides
        var at = Pixels(Scene(Deck.Of(Warped("textTriangle"))));
        Assert.All(Enumerable.Range(100, 20), x => Assert.Equal(White, at(x, 140)));
        // centered on an arch the letters keep their size and reach over the box
        var arch = Ink(Scene(Deck.Of(Warped("textArchUp"))));
        Assert.True(arch.Top < 100);
        Assert.True(arch.Height < 60);
    }

    [Fact]
    public void WhereCellsMeetTheFirstOneDecides()
    {
        static string Line(string side, string color) => $"<a:{side} w=\"50800\"><a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill></a:{side}>";
        const string none = "<a:lnB w=\"50800\"><a:noFill/></a:lnB>";
        var rows = Deck.Row(50, Deck.Cell("", properties: Line("lnR", "FF0000") + Line("lnT", "0000FF")), Deck.Cell("", properties: Line("lnL", "0000FF")), Deck.Cell("", properties: none))
            + Deck.Row(50, Deck.Cell("", properties: Line("lnL", "0000FF")), Deck.Cell("", properties: Line("lnT", "0000FF")), Deck.Cell("", properties: Line("lnT", "0000FF")));
        var at = Pixels(Scene(Deck.Of(Deck.Table(10, 100, 100, [100, 100, 100], rows))));
        Assert.Equal(Red, at(200, 125));
        // a line only the second cell has is not shown...
        Assert.Equal(White, at(250, 150));
        Assert.Equal(White, at(350, 150));
        // ...but at the outside of the table there is no other cell
        Assert.Equal(Blue, at(150, 100));
        Assert.Equal(Blue, at(100, 175));
    }

    // ───────────── things from elsewhere ─────────────

    private static string Embedded(string inside) => $"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"10\" name=\"Object\"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x=\"1270000\" y=\"1270000\"/><a:ext cx=\"3810000\" cy=\"1905000\"/></p:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/presentationml/2006/ole\">{inside}</a:graphicData></a:graphic></p:graphicFrame>";

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void AnEmbeddedObjectShowsItsMetafile(bool enhanced)
    {
        var (package, p) = Deck.Make([Embedded($"<p:oleObj name=\"Sheet\" r:id=\"rId78\" imgW=\"3810000\" imgH=\"1905000\" progId=\"Excel.Sheet.12\"><p:embed/>{Deck.Picture(0, 100, 100, 300, 150, "rId77")}</p:oleObj>")], more: k =>
        {
            k.SetPart("ppt/media/image1." + (enhanced ? "emf" : "wmf"), FactoryTests.Metafile(enhanced), enhanced ? "image/x-emf" : "image/x-wmf");
            k.AddRel("ppt/slides/slide1.xml", "image", "ppt/media/image1." + (enhanced ? "emf" : "wmf"), id: "rId77");
        });
        var scene = Renderer(package).Create(p, p.Slides[0], Show);
        Near(new Rect(100, 100, 300, 150), Assert.Single(scene.Shapes).Bounds, 1);
        var at = Pixels(scene);
        // a green box in the middle third, nothing around it
        Assert.InRange(at(250, 175).G, 110, 145);
        Assert.InRange(at(250, 175).R, 0, 20);
        Assert.Equal(White, at(120, 120));
    }

    [Fact]
    public void AnEmbeddedObjectWithoutAPictureIsABoxWithItsKind()
    {
        var scene = Scene(Deck.Of(Embedded("<p:oleObj spid=\"_x0000_s1026\" name=\"Sheet\" r:id=\"rId78\" imgW=\"3810000\" imgH=\"1905000\" progId=\"Excel.Sheet.8\"><p:embed/></p:oleObj>")));
        Near(new Rect(100, 100, 300, 150), Assert.Single(scene.Shapes).Bounds, 1);
        Assert.NotEqual(White, Pixels(scene)(110, 110));
    }

    [Fact]
    public void AnObjectOfPowerPoint2007ShowsThePictureBesideTheSlide()
    {
        const string old = "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\"><v:shape id=\"_x0000_s1025\"><v:imagedata o:relid=\"rId9\"/></v:shape><v:shape id=\"_x0000_s1026\"><v:imagedata o:relid=\"rId1\" o:title=\"\"/></v:shape></xml>";
        var (package, p) = Deck.Make([Embedded("<p:oleObj spid=\"_x0000_s1026\" name=\"Equation\" r:id=\"rId78\" imgW=\"3810000\" imgH=\"1905000\" progId=\"Equation.3\"><p:embed/></p:oleObj>")], more: k =>
        {
            k.SetPart("ppt/drawings/vmlDrawing1.vml", System.Text.Encoding.UTF8.GetBytes(old), "application/vnd.openxmlformats-officedocument.vmlDrawing");
            k.SetPart("ppt/media/image1.png", Png(4, 4, Blue), "image/png");
            k.AddRel("ppt/slides/slide1.xml", "vmlDrawing", "ppt/drawings/vmlDrawing1.vml");
            k.AddRel("ppt/drawings/vmlDrawing1.vml", "image", "ppt/media/image1.png", id: "rId1");
        });
        var at = Pixels(Renderer(package).Create(p, p.Slides[0], Show));
        Assert.Equal(Blue, at(105, 105));
        Assert.Equal(Blue, at(395, 245));
        Assert.Equal(White, at(405, 175));
    }

    [Fact]
    public void AVectorPictureShowsItsStandIn()
    {
        const string svg = "<a:extLst><a:ext uri=\"{96DAC541-7B7A-43D3-8B79-37D633B846F1}\"><asvg:svgBlip xmlns:asvg=\"http://schemas.microsoft.com/office/drawing/2016/SVG/main\" r:embed=\"rId78\"/></a:ext></a:extLst>";
        var (package, p) = Deck.Make([Deck.Picture(10, 100, 100, 100, 100, "rId77", inBlip: svg)], more: k =>
        {
            k.SetPart("ppt/media/image1.png", Png(4, 4, Blue), "image/png");
            k.SetPart("ppt/media/image2.svg", "<svg xmlns=\"http://www.w3.org/2000/svg\"/>"u8.ToArray(), "image/svg+xml");
            k.AddRel("ppt/slides/slide1.xml", "image", "ppt/media/image1.png", id: "rId77");
            k.AddRel("ppt/slides/slide1.xml", "image", "ppt/media/image2.svg", id: "rId78");
        });
        Assert.Equal(Blue, Pixels(Renderer(package).Create(p, p.Slides[0], Show))(150, 150));
    }

    // ───────────── equations ─────────────

    /// <param name="before">Text before the equation: with it the equation stands in the line, without it alone in the middle.</param>
    [Theory]
    [InlineData("")]
    [InlineData("<a:r><a:t>Area </a:t></a:r>")]
    public void AnEmptyLimitShowsItsBoxOnlyWhileTheSlideIsEdited(string before)
    {
        static string Integral(string upper) => "<a14:m xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\"><m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:nary><m:naryPr><m:chr m:val=\"\u222c\"/><m:limLoc m:val=\"undOvr\"/></m:naryPr>"
            + $"<m:sub><m:r><m:t>D</m:t></m:r></m:sub>{upper}<m:e><m:r><m:t>f</m:t></m:r></m:e></m:nary></m:oMath></a14:m>";
        var (package, p) = Deck.Of(Deck.Shape(10, 100, 100, 300, 150, "<a:noFill/>", text: before + Integral("<m:sup/>")), Deck.Shape(10, 100, 100, 300, 150, "<a:noFill/>", text: before + Integral("<m:sup><m:r><m:t>1</m:t></m:r></m:sup>")));
        // one renderer for all, as in the program: what is kept of a text must not carry the box over
        var renderer = Renderer(package);
        int Ink(SceneOptions options, int slide = 0)
        {
            var at = Pixels(renderer.Create(p, p.Slides[slide], options with { DecodeInPlace = true }));
            return Enumerable.Range(100, 300).Sum(x => Enumerable.Range(100, 150).Count(y => at(x, y).R < 235));
        }

        var bare = Ink(new SceneOptions(SceneUse.Show));
        var edited = Ink(new SceneOptions(SceneUse.Edit) { Prompts = true });
        Assert.True(bare > 30);
        Assert.True(edited > bare + 5, $"{edited} with the box, {bare} without");
        foreach (var use in new[] { SceneUse.Show, SceneUse.Print, SceneUse.Thumbnail, SceneUse.Edit }) Assert.Equal(bare, Ink(new SceneOptions(use)));
        Assert.Equal(edited, Ink(new SceneOptions(SceneUse.Edit) { Prompts = true, SlideNumber = 7 }));
        // a limit that is there stays in all of them
        Assert.Equal(Ink(new SceneOptions(SceneUse.Edit) { Prompts = true }, 1), Ink(new SceneOptions(SceneUse.Show), 1));
    }

    [Fact]
    public void TheBoxOfAnEmptyLimitTakesTheSameRoomUnseen()
    {
        const string equation = "<a:p><a14:m xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\"><m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:nary><m:sub/><m:sup/><m:e/></m:nary></m:oMath></a14:m></a:p>";
        var layouter = new TextLayouter();
        var request = TextSamples.Request(TextSamples.Body(equation), 300);
        // the caret of the editor is laid out without the flag
        Assert.Equal(layouter.Layout(request with { ShowsEmptyMath = true }).Lines[0].Box, layouter.Layout(request).Lines[0].Box);
    }

    // ───────────── bent text and pies as measured on PowerPoint ─────────────

    private static string Bent(string form, string words, string fill, string body = "") => Deck.Shape(10, 100, 100, 260, 150, "<a:noFill/>", text: $"<a:pPr algn=\"ctr\"/><a:r><a:rPr lang=\"en-US\" sz=\"4000\" b=\"1\">{fill}</a:rPr><a:t>{words}</a:t></a:r>", body: body + " anchor=\"t\"")
        .Replace("anchor=\"t\"/>", $"anchor=\"t\"><a:prstTxWarp prst=\"{form}\"><a:avLst/></a:prstTxWarp></a:bodyPr>");

    private static string Rainbow(int angle) => $"<a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FF0000\"/></a:gs><a:gs pos=\"50000\"><a:srgbClr val=\"00FF00\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"0000FF\"/></a:gs></a:gsLst><a:lin ang=\"{angle}\" scaled=\"0\"/></a:gradFill>";

    private static Rect InkOf(ISlideScene scene)
    {
        var g = new DrawingGroup();
        using (var dc = g.Open())
        {
            dc.PushTransform(new MatrixTransform(scene.Shapes[0].ToPage));
            scene.Shapes[0].Draw(dc);
            dc.Pop();
        }
        return g.Bounds;
    }

    [Theory]
    [InlineData("textArchUp")]
    [InlineData("textArchDown")]
    [InlineData("textPlain")]
    public void AGradientRunsOverTheLettersWhereTheyAreBent(string form)
    {
        var scene = Scene(Deck.Of(Bent(form, "Colors", Rainbow(5400000), "wrap=\"none\"")));
        var (at, ink) = (Pixels(scene), InkOf(scene));
        Color Mean(double y)
        {
            var row = Enumerable.Range(0, 960).Select(x => at(x, y)).Where(static c => Math.Max(c.R, Math.Max(c.G, c.B)) - Math.Min(c.R, Math.Min(c.G, c.B)) > 150).ToList();
            Assert.NotEmpty(row);
            return Color.FromRgb((byte)row.Average(static c => c.R), (byte)row.Average(static c => c.G), (byte)row.Average(static c => c.B));
        }

        Assert.True(Mean(ink.Top + 3) is { R: > 200, B: < 30 });
        Assert.True(Mean(ink.Top + ink.Height / 2) is { G: > 200, R: < 60, B: < 60 });
        Assert.True(Mean(ink.Bottom - 3) is { B: > 190, R: < 30 });
    }

    [Fact]
    public void TextOnAPathNeverWrapsAndNoFormKnowsMargins()
    {
        const string red = "<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>", words = "Much too long for a line";
        // a path takes one line, wrapped or not, and margins do not move it
        var free = InkOf(Scene(Deck.Of(Bent("textArchUp", words, red, "wrap=\"none\" lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\""))));
        Near(free, InkOf(Scene(Deck.Of(Bent("textArchUp", words, red, "wrap=\"square\" lIns=\"254000\" tIns=\"254000\"")))), 0.5);
        // between two edges it wraps, and fills the whole shape
        var scene = Scene(Deck.Of(Bent("textPlain", words, red, "wrap=\"square\" lIns=\"254000\" tIns=\"254000\"")));
        Near(new Rect(100, 100, 260, 150), InkOf(scene), 1);
        var at = Pixels(scene);
        // free rows between the lines
        Assert.Contains(Enumerable.Range(105, 140), y => Enumerable.Range(100, 260).All(x => at(x, y).G > 200));
    }

    [Theory]
    [InlineData(8, "bestFit", 0, 199.5)]
    [InlineData(18, "bestFit", 0, 199.5)]
    [InlineData(18, "outEnd", 0, 199.5)]
    [InlineData(11, "bestFit", 1, 172)]
    [InlineData(18, "bestFit", 1, 172)]
    [InlineData(18, "inEnd", 0, 231)]
    public void APieOnASlideIsAsLargeWhateverItsLabels(int size, string place, int title, double across)
    {
        static string Points(params string[] all) => $"<c:ptCount val=\"{all.Length}\"/>" + string.Concat(all.Select(static (v, i) => $"<c:pt idx=\"{i}\"><c:v>{v}</c:v></c:pt>"));
        var chart = "<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><c:chart>"
            + (title == 1 ? "<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr sz=\"1800\" b=\"1\"/></a:pPr><a:r><a:rPr lang=\"en-US\" sz=\"1800\" b=\"1\"/><a:t>Costs</a:t></a:r></a:p></c:rich></c:tx><c:layout/><c:overlay val=\"0\"/></c:title><c:autoTitleDeleted val=\"0\"/>" : "<c:autoTitleDeleted val=\"1\"/>")
            + "<c:plotArea><c:layout/><c:pieChart><c:varyColors val=\"0\"/><c:ser><c:idx val=\"0\"/><c:order val=\"0\"/><c:spPr><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></c:spPr>"
            + $"<c:dLbls><c:dLblPos val=\"{place}\"/><c:showLegendKey val=\"0\"/><c:showVal val=\"0\"/><c:showCatName val=\"1\"/><c:showSerName val=\"0\"/><c:showPercent val=\"1\"/><c:showBubbleSize val=\"0\"/></c:dLbls>"
            + $"<c:cat><c:strRef><c:f>A</c:f><c:strCache>{Points("Water", "Power", "Gas", "Rest")}</c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>B</c:f><c:numCache>{Points("51", "22", "16", "11")}</c:numCache></c:numRef></c:val></c:ser><c:firstSliceAng val=\"0\"/></c:pieChart></c:plotArea><c:plotVisOnly val=\"1\"/></c:chart>"
            + $"<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz=\"{size * 100}\"/></a:pPr></a:p></c:txPr></c:chartSpace>";
        var (package, p) = Deck.Make(["<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"10\" name=\"Chart\"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x=\"1270000\" y=\"1270000\"/><a:ext cx=\"3238500\" cy=\"3238500\"/></p:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" r:id=\"rId77\"/></a:graphicData></a:graphic></p:graphicFrame>"], more: k =>
        {
            k.SetPart("ppt/charts/chart1.xml", System.Text.Encoding.UTF8.GetBytes(chart), "application/vnd.openxmlformats-officedocument.drawingml.chart+xml");
            k.AddRel("ppt/slides/slide1.xml", "chart", "ppt/charts/chart1.xml", id: "rId77");
        });
        var at = Pixels(Renderer(package).Create(p, p.Slides[0], Show));
        var rows = Enumerable.Range(100, 255).Where(y => Enumerable.Range(100, 255).Count(x => at(x, y) is { R: > 200, G: < 60 }) > 4).ToList();
        Assert.InRange(rows[^1] - rows[0] + 1, across - 3, across + 3);
    }

    [Theory]
    [InlineData("Nosuch Sans")]
    [InlineData("Nosuch Serif")]
    public void LettersOfAFontNobodyHasAreSetInCalibri(string family)
    {
        if (!FontLibrary.Has("Calibri")) return;
        static ITextLine Line(string font) => Assert.Single(new TextLayouter().Layout(TextSamples.Request(TextSamples.Body(TextSamples.P("Quarterly results", rPr: "sz=\"3200\"").Replace("/><a:t>", $"><a:latin typeface=\"{font}\"/></a:rPr><a:t>")), 600)).Lines);
        Near(Line("Calibri").Box, Line(family).Box, 0.01);
        Assert.NotEqual(Line("Times New Roman").Box.Width, Line(family).Box.Width, 1.0);
        // known stand-ins and fonts of code stay what they were, and so does everything outside of slides
        Near(Line("Arial").Box, Line("Liberation Sans").Box, 0.01);
        Assert.Equal(FontLibrary.Get("Consolas").Glyphs, FontLibrary.Get("Nosuch Mono", false, false, "Calibri").Glyphs);
        Assert.Equal(FontLibrary.Get("Times New Roman").Glyphs, FontLibrary.Get(family).Glyphs);
    }

    [Theory]
    [InlineData('\u00b7', false)]
    [InlineData('\u2013', false)]
    [InlineData('\u2026', false)]
    [InlineData('\u20ac', false)]
    [InlineData('\u2022', false)]
    [InlineData('.', true)]
    [InlineData('-', true)]
    [InlineData('\u00ab', true)]
    [InlineData('\u00a7', true)]
    [InlineData('\u00d7', true)]
    public void SomeSignsInHebrewKeepTheLatinFont(char sign, bool complex)
    {
        // Courier New for the one, Arial for the other: the widths tell which was taken
        double Wide(string signs) => Assert.Single(new TextLayouter().Layout(TextSamples.Request(TextSamples.Body(
            $"<a:p><a:r><a:rPr lang=\"he-IL\" sz=\"2000\"><a:latin typeface=\"Courier New\"/><a:cs typeface=\"Arial\"/></a:rPr><a:t>\u05e9\u05dc {signs} \u05e9\u05dc</a:t></a:r></a:p>"), 600)).Lines).Box.Width;
        var one = Wide(new string(sign, 12)) - Wide(new string(sign, 2));
        var face = FontLibrary.Get(complex ? "Arial" : "Courier New");
        Assert.Equal(10 * 20 * face.Advance(face.GlyphOf(sign)), one, 1.0);
        // the space behind such a sign goes with it
        var latin = FontLibrary.Get("Courier New");
        var arial = FontLibrary.Get("Arial");
        var space = Wide($"{sign} {sign}") - Wide($"{sign}{sign}");
        Assert.Equal(20 * (complex ? arial.Advance(arial.GlyphOf(' ')) : latin.Advance(latin.GlyphOf(' '))), space, 0.5);
    }

    // ───────────── light ─────────────

    /// <summary>A disc of middle gray with a slanted edge 22 points wide, as high as this share of it.</summary>
    private static Func<double, double, Color> Disc(double slope, string rig = "threePt", int turn = 0, string material = "warmMatte", string direction = "t") => Pixels(Scene(Deck.Of(Deck.Shape(10, 100, 100, 110, 110,
        $"<a:solidFill><a:srgbClr val=\"808080\"/></a:solidFill><a:scene3d><a:camera prst=\"orthographicFront\"/><a:lightRig rig=\"{rig}\" dir=\"{direction}\"><a:rot lat=\"0\" lon=\"0\" rev=\"{turn * 60000}\"/></a:lightRig></a:scene3d><a:sp3d prstMaterial=\"{material}\"><a:bevelT w=\"279400\" h=\"{(int)(279400 * slope)}\" prst=\"angle\"/></a:sp3d>", "ellipse"))));

    private static int On(Func<double, double, Color> disc, double azimuth) => disc(155 + 44 * Math.Sin(azimuth * Math.PI / 180), 155 - 44 * Math.Cos(azimuth * Math.PI / 180)).R;

    [Theory]
    // read off PowerPoint's picture of the same discs: slope, direction, brightness
    [InlineData(0.2, 0, 175)]
    [InlineData(0.2, 90, 126)]
    [InlineData(0.4, 0, 200)]
    [InlineData(0.4, 330, 224)]
    [InlineData(0.4, 180, 127)]
    [InlineData(1, 0, 141)]
    [InlineData(1, 90, 76)]
    [InlineData(1, 180, 75)]
    [InlineData(1, 270, 110)]
    [InlineData(1.5, 90, 53)]
    public void AnEdgeIsAsBrightAsInPowerPoint(double slope, double azimuth, int brightness) => Assert.InRange(On(Disc(slope), azimuth), brightness - 7, brightness + 7);

    [Fact]
    public void TurningTheLightTurnsItClockwise()
    {
        var (still, turned, side) = (Disc(0.4), Disc(0.4, turn: 90), Disc(0.4, direction: "r"));
        for (var a = 0; a < 360; a += 30)
        {
            Assert.InRange(On(turned, a + 90) - On(still, a), -4, 4);
            Assert.InRange(On(side, a + 90) - On(still, a), -4, 4);
        }
    }

    [Theory]
    [InlineData("threePt", "matte", 133)]
    [InlineData("threePt", "warmMatte", 138)]
    [InlineData("threePt", "legacyPlastic", 157)]
    [InlineData("threePt", "legacyMetal", 100)]
    [InlineData("harsh", "matte", 107)]
    [InlineData("contrasting", "matte", 127)]
    public void AFaceIsAsBrightAsInPowerPoint(string rig, string material, int brightness) => Assert.InRange((int)Disc(0.4, rig, material: material)(155, 155).R, brightness - 4, brightness + 4);

    [Fact]
    public void SidesCatchTheLightOfTheirOwn()
    {
        static Color Side(string camera, double x, double y) => Pixels(Scene(Deck.Of(Deck.Shape(10, 300, 200, 150, 100, $"<a:solidFill><a:srgbClr val=\"E97132\"/></a:solidFill><a:scene3d><a:camera prst=\"{camera}\"/><a:lightRig rig=\"threePt\" dir=\"t\"/></a:scene3d><a:sp3d extrusionH=\"381000\"/>"))))(x, y);
        // PowerPoint: above 174, right 41, left 138, below 242
        Assert.InRange((int)Side("obliqueTopRight", 380, 197).R, 166, 186);
        Assert.InRange((int)Side("obliqueTopRight", 453, 250).R, 30, 52);
        Assert.InRange((int)Side("obliqueBottomLeft", 297, 255).R, 128, 150);
        Assert.InRange((int)Side("obliqueBottomLeft", 370, 303).R, 232, 252);
    }

    [Fact]
    public void TheIntenseStyleOf2007HasALightLineAbove()
    {
        const string look = "<a:gradFill rotWithShape=\"1\"><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"DA423E\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"A03432\"/></a:gs></a:gsLst><a:lin ang=\"5400000\" scaled=\"0\"/></a:gradFill>"
            + "<a:scene3d><a:camera prst=\"orthographicFront\"><a:rot lat=\"0\" lon=\"0\" rev=\"0\"/></a:camera><a:lightRig rig=\"threePt\" dir=\"t\"><a:rot lat=\"0\" lon=\"0\" rev=\"1200000\"/></a:lightRig></a:scene3d><a:sp3d><a:bevelT w=\"63500\" h=\"25400\"/></a:sp3d>";
        var at = Pixels(Scene(Deck.Of(Deck.Shape(10, 100, 100, 200, 100, look))));
        var line = Enumerable.Range(100, 5).Max(y => (int)at(200, y).G);
        Assert.True(line > at(200, 112).G + 60, $"{line} over {at(200, 112).G}");
        Assert.InRange(at(200, 198).G - at(200, 190).G, -40, 45);
    }

    [Fact]
    public void AnEmptyPlaceholderIsPaintedByItsLayout()
    {
        // checked against PowerPoint: fill, line and shadow of the layout show in a show too, its words do not
        static string Place(int id, int index, double x, string look, string text) => Deck.Placeholder(id, "body", x, 100, 100, 100, text, index).Replace("</a:xfrm></p:spPr>", $"</a:xfrm>{look}</p:spPr>");
        const string line = "<a:noFill/><a:ln w=\"127000\"><a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill></a:ln>";
        var layout = Place(50, 20, 100, Deck.Red, "Prompt") + Place(51, 21, 300, line, "Prompt") + Place(52, 22, 500, Deck.Red, "Prompt") + Place(53, 23, 700, Deck.Red, "Prompt");
        string Own(int id, int index, string look = "") => Deck.Placeholder(id, "body", 0, 0, 0, 0, "", index).Replace("<p:spPr></p:spPr>", $"<p:spPr>{look}</p:spPr>");
        var (package, p) = Deck.Make([Own(2, 20) + Own(3, 21) + Own(4, 22, "<a:noFill/>")], layout: layout);
        foreach (var use in new[] { SceneUse.Show, SceneUse.Print, SceneUse.Thumbnail })
        {
            var at = Pixels(Renderer(package).Create(p, p.Slides[0], new SceneOptions(use) { DecodeInPlace = true }));
            for (var y = 105; y < 195; y += 5) Assert.Equal(Red, at(150, y));
            Assert.Equal(Blue, at(300, 150));
            Assert.Equal(White, at(350, 150));
            // the slide says it has none, and what the slide does not have at all stays away
            Assert.Equal(White, at(550, 150));
            Assert.Equal(White, at(750, 150));
        }
    }

    [Fact]
    public void ThinTableLinesAreSoftInAShowAndSharpOnTheCanvas()
    {
        static string Line(double width) => string.Concat(new[] { "lnL", "lnR", "lnT", "lnB" }.Select(s => $"<a:{s} w=\"{(int)(width * 12700)}\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill></a:{s}>"));
        int[] Down(SceneUse use, double width, double top)
        {
            var at = Pixels(Scene(Deck.Of(Deck.Table(10, 100, top, [100], Deck.Row(50, Deck.Cell("", properties: Line(width))))), new SceneOptions(use) { PixelsPerPoint = 1, DecodeInPlace = true }));
            return [.. Enumerable.Range((int)top - 3, 6).Select(y => (int)at(150, y).R)];
        }

        // where the line falls between two rows of pixels both are gray; up to a pixel and a half it is one pixel
        foreach (var use in new[] { SceneUse.Show, SceneUse.Print })
        {
            foreach (var width in new[] { 0.25, 1, 1.5 }) Assert.All(Down(use, width, 100)[2..4], static v => Assert.InRange(v, 120, 135));
            Assert.Equal([255, 255, 0, 0, 255, 255], Down(use, 2, 100));
            Assert.Equal([255, 255, 255, 0, 255, 255], Down(use, 0.5, 100.5));
        }
        foreach (var width in new[] { 0.25, 1 }) Assert.Single(Down(SceneUse.Edit, width, 100), 0);
    }

    [Fact]
    public void TheMarkerIsAsHighAsTheLineWithoutItsSpacing()
    {
        // 50 points of spacing, letters of 24 and 32: PowerPoint marks 38.4 points of it, down to 46
        static string Letters(int size, string marker) => $"<a:r><a:rPr lang=\"en-US\" sz=\"{size}00\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill>{marker}<a:latin typeface=\"Calibri\"/></a:rPr><a:t>Ab</a:t></a:r>";
        var text = "<a:pPr><a:lnSpc><a:spcPts val=\"5000\"/></a:lnSpc></a:pPr>" + Letters(24, "<a:highlight><a:srgbClr val=\"FFFF00\"/></a:highlight>") + Letters(32, "");
        var at = Pixels(Scene(Deck.Of(Deck.Shape(2, 100, 100, 300, 200, look: "<a:noFill/>", text: text, body: "lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\" anchor=\"t\"")), new SceneOptions(SceneUse.Print) { PixelsPerPoint = 1, DecodeInPlace = true }));
        var marked = Enumerable.Range(90, 80).Where(y => at(101, y) is { R: > 200, G: > 200, B: < 90 }).ToList();
        Assert.InRange(marked[0], 107, 108);
        Assert.InRange(marked[^1], 144, 146);
    }
}
