using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Slides.Timing;
using BetterNotepad.Slides.Wpf.Rendering;
using BetterNotepad.Slides.Wpf.Show.Engine;
using BetterNotepad.Slides.Wpf.Show.Stage;
using BetterNotepad.Slides.Wpf.Typesetting;

namespace BetterNotepad.Office.Tests.SlidesShow;

/// <summary>Numbers read from films PowerPoint made of the two decks of tools/SlidesShowCheck: how far a change or a filter has come at which time.</summary>
public sealed class FilmTests
{
    private const int Width = 320, Height = 180;

    /// <summary>How much of the picture is of the new slide at a tenth, a quarter, 0.4, half, 0.6, three quarters and 0.9 of the time.</summary>
    [Theory]
    [InlineData("<p:zoom/>", 0.0, 0.0, 0.0, 0.0, 0.04, 0.25, 0.65), InlineData("<p:zoom dir=\"in\"/>", 0.29, 0.71, 0.95, 1.0, 1.0, 1.0, 1.0)]
    [InlineData("<p:comb dir=\"vert\"/>", 0.0, 0.03, 0.23, 0.48, 0.83, 1.0, 1.0), InlineData("<p:comb/>", 0.0, 0.04, 0.15, 0.30, 0.49, 0.80, 0.98)]
    [InlineData("<p:wedge/>", 0.01, 0.15, 0.38, 0.50, 0.61, 0.84, 0.99), InlineData("<p:wheel spokes=\"4\"/>", 0.04, 0.18, 0.35, 0.50, 0.65, 0.82, 0.96), InlineData("<p14:wheelReverse spokes=\"1\"/>", 0.04, 0.22, 0.39, 0.50, 0.60, 0.77, 0.95)]
    [InlineData("<p:split orient=\"vert\" dir=\"in\"/>", 0.01, 0.09, 0.31, 0.50, 0.69, 0.91, 0.99), InlineData("<p:split dir=\"in\"/>", 0.01, 0.09, 0.30, 0.50, 0.69, 0.91, 0.99), InlineData("<p:split/>", 0.01, 0.09, 0.31, 0.50, 0.70, 0.91, 0.99)]
    [InlineData("<p:diamond/>", 0.0, 0.07, 0.28, 0.50, 0.72, 0.93, 1.0), InlineData("<p:plus/>", 0.04, 0.31, 0.60, 0.75, 0.86, 0.97, 1.0), InlineData("<p:randomBar dir=\"vert\"/>", 0.0, 0.07, 0.29, 0.49, 0.69, 0.90, 0.99), InlineData("<p:dissolve/>", 0.04, 0.19, 0.38, 0.50, 0.62, 0.78, 0.96)]
    [InlineData("<p14:reveal dir=\"r\"/>", 0.01, 0.11, 0.31, 0.47, 0.63, 0.84, 0.97), InlineData("<p14:warp dir=\"out\"/>", 0.04, 0.28, 0.58, 0.75, 0.87, 0.96, 0.99), InlineData("<p14:flythrough/>", 0.02, 0.12, 0.31, 0.48, 0.65, 0.85, 0.98), InlineData("<p14:pan dir=\"u\"/>", 0.06, 0.35, 0.61, 0.75, 0.85, 0.95, 1.0)]
    [InlineData("<p:cover dir=\"rd\"/>", 0.01, 0.16, 0.56, 0.77, 0.87, 0.96, 1.0), InlineData("<p:pull dir=\"ru\"/>", 0.07, 0.70, 1.0, 1.0, 1.0, 1.0, 1.0), InlineData("<p:push dir=\"r\"/>", 0.02, 0.12, 0.31, 0.49, 0.67, 0.87, 0.98), InlineData("<p:newsflash/>", 0.0, 0.04, 0.13, 0.22, 0.34, 0.43, 0.67)]
    public void Changes_are_as_far_as_in_PowerPoint(string element, params double[] film) => ShowHarness.Run(() =>
    {
        double[] times = [0.1, 0.25, 0.4, 0.5, 0.6, 0.75, 0.9];
        using var show = new Change($"<p:transition spd=\"med\" p14:dur=\"1000\">{element}</p:transition>");
        for (var i = 0; i < times.Length; i++)
        {
            var seen = show.At(times[i]);
            Assert.True(Math.Abs(seen.New - film[i]) < 0.055, $"{element} at {times[i]}: {seen.New:0.00}, in the film {film[i]:0.00}");
        }
    });

    [Fact]
    public void A_flash_is_white_for_a_while_and_a_cut_black_for_half_of_the_time() => ShowHarness.Run(() =>
    {
        using (var flash = new Change("<p:transition p14:dur=\"800\"><p14:flash/></p:transition>"))
        {
            // white has as much blue as red
            foreach (var (time, white) in new[] { (0.02, 0), (0.1, 0.5), (0.2, 1), (0.44, 1), (0.685, 0.5), (0.95, 0) })
            {
                var (old, fresh, _) = flash.At(time);
                Assert.Equal(white, Math.Min(old, fresh), 0.03);
            }
        }
        using var cut = new Change("<p:transition p14:dur=\"600\"><p:cut thruBlk=\"1\"/></p:transition>");
        Assert.True(cut.At(0.45).Old > 0.99 && cut.At(0.55).Black > 0.99 && cut.At(0.95).Black > 0.99 && cut.At(1).New > 0.99);
    });

    /// <summary>Slats begin in the middle; at a side both slides are seen beside each other, so hardly anything is black.</summary>
    [Fact]
    public void Slats_turn_from_the_middle_and_fields_from_one_side() => ShowHarness.Run(() =>
    {
        using (var blinds = new Change("<p:transition p14:dur=\"1600\"><p:blinds dir=\"vert\"/></p:transition>"))
        {
            blinds.At(0.4);
            Assert.True(blinds.Of(0.45, 0.55).New > 0.8 && blinds.Of(0, 0.15).Old > 0.95 && blinds.Of(0.85, 1).Old > 0.95);
            for (var p = 0.0; p < 1; p += 0.05) Assert.True(blinds.At(p).Black < 0.12);
        }
        using var fields = new Change("<p:transition p14:dur=\"1600\"><p:checker/></p:transition>");
        fields.At(0.5);
        Assert.True(fields.Of(0, 0.28).New > fields.Of(0.72, 1).New + 0.3);
        Assert.True(fields.At(0.09).Old > 0.99 && fields.At(0.9).New > 0.99);
    });

    /// <summary>Where along a line through a shape 0.9, 0.5 and 0.1 of it are seen.</summary>
    [Theory]
    [InlineData("wipe(left)", 0.495, false, 0.5, 0, 1, new[] { 0.434, 0.491, 0.548 }), InlineData("wipe(up)", 0.495, true, 0.5, 0, 1, new[] { 0.431, 0.488, 0.546 })]
    [InlineData("barn(inVertical)", 0.495, false, 0.5, 0, 0.5, new[] { 0.216, 0.244, 0.272 }), InlineData("circle(out)", 0.495, false, 0.5, 0.5, 1, new[] { 0.804, 0.845, 0.884 }), InlineData("circle(out)", 0.495, true, 0.5, 0.5, 1, new[] { 0.80, 0.843, 0.884 })]
    [InlineData("circle(in)", 0.66, false, 0.5, 0, 0.5, new[] { 0.233, 0.274, 0.314 }), InlineData("diamond(in)", 0.66, false, 0.5, 0, 0.5, new[] { 0.129, 0.185, 0.242 }), InlineData("plus(in)", 0.33, false, 0.04, 0, 0.5, new[] { 0.123, 0.151, 0.179 })]
    [InlineData("blinds(horizontal)", 0.5, true, 0.5, 0, 0.16, new[] { 0.071, 0.083, 0.095 }), InlineData("checkerboard(across)", 0.33, false, 0.05, 0, 0.16, new[] { 0.042, 0.052, 0.061 })]
    public void Edges_on_shapes_are_soft_and_where_PowerPoint_has_them(string filter, double time, bool down, double across, double from, double to, double[] film) => ShowHarness.Run(() =>
    {
        var line = Line(filter, time, true, down, across);
        for (var i = 0; i < 3; i++)
        {
            var level = 0.9 - 0.4 * i;
            var a = (int)(from * (line.Length - 1));
            while (a < (int)(to * (line.Length - 1)) && line[a] >= level) a++;
            Assert.True(Math.Abs((a + 0.5) / line.Length - film[i]) < 0.012, $"{filter}: {level:0.0} at {(a + 0.5) / line.Length:0.000}, in the film {film[i]:0.000}");
        }
        // what leaves is what has not been reached
        var rest = Line(filter, time, false, down, across);
        for (var i = 0; i < line.Length; i++) Assert.Equal(1, line[i] + rest[i], 0.02);
    });

    [Fact]
    public void Stairs_are_sixteen_and_soft() => ShowHarness.Run(() =>
    {
        // the uppermost stair, from the left: each field is of one color
        var line = Line("strips(downLeft)", 0.495, true, false, 0.02);
        double[] film = [0.45, 0.69, 0.93, 1, 1];
        for (var i = 0; i < film.Length; i++)
        {
            var field = line[(int)((i + 0.15) / 16 * line.Length)..(int)((i + 0.85) / 16 * line.Length)];
            Assert.Equal(film[i], field.Average(), 0.04);
            Assert.True(field.Max() - field.Min() < 0.02);
        }
    });

    [Theory, InlineData("dissolve", new[] { 0.2, 0.038, 0.33, 0.179, 0.46, 0.421, 0.59, 0.69, 0.73, 0.892, 0.86, 0.986 }), InlineData("randombar(horizontal)", new[] { 0.17, 0.063, 0.33, 0.232, 0.5, 0.522, 0.66, 0.751, 0.83, 0.949 })]
    public void Random_fields_on_shapes_come_mostly_in_the_middle(string filter, double[] film) => ShowHarness.Run(() =>
    {
        for (var i = 0; i < film.Length; i += 2) Assert.Equal(film[i + 1], Pixels(filter, film[i], true).Average(static b => b / 255.0), 0.07);
    });

    // ───────────── pictures ─────────────

    private const int W = 400, H = 240;

    private static byte[] Pixels(string filter, double time, bool enters)
    {
        var v = new DrawingVisual();
        using (var dc = v.RenderOpen()) dc.DrawRectangle(Brushes.Black, null, new Rect(0, 0, W, H));
        new Shutter().Apply(v, filter, new Rect(0, 0, W, H), time, enters, SoftEdge.OfShapes);
        var b = new RenderTargetBitmap(W, H, 96, 96, PixelFormats.Pbgra32);
        b.Render(v);
        var d = new byte[W * H * 4];
        b.CopyPixels(d, W * 4, 0);
        return [.. Enumerable.Range(0, W * H).Select(i => d[i * 4 + 3])];
    }

    private static double[] Line(string filter, double time, bool enters, bool down, double across)
    {
        var d = Pixels(filter, time, enters);
        return down ? [.. Enumerable.Range(0, H).Select(y => d[y * W + (int)(across * W)] / 255.0)] : [.. Enumerable.Range(0, W).Select(x => d[(int)(across * H) * W + x] / 255.0)];
    }

    /// <summary>A change from a red slide to a blue one.</summary>
    private sealed class Change : IDisposable
    {
        private readonly BetterNotepad.Office.Package.OfficePackage _package;
        private readonly TransitionStage _stage;
        private readonly ContainerVisual _holder;
        private byte[] _pixels = [];

        public Change(string xml)
        {
            var t = EffectFiles.TransitionOf(xml);
            Assert.NotNull(t);
            Assert.True(TransitionStage.Knows(t));
            // nothing stands on the slides: they are only backgrounds, as in most of the films' area
            (_package, var p) = Deck.Make(["", ""], more: static package =>
            {
                foreach (var (part, color) in new[] { ("ppt/slides/slide1.xml", Deck.Red), ("ppt/slides/slide2.xml", Deck.Blue) })
                    package.SetText(part, package.ReadText(part).Replace("<p:cSld>", $"<p:cSld><p:bg><p:bgPr>{color}<a:effectLst/></p:bgPr></p:bg>"));
            });
            var renderer = new SlideRenderer(_package, new TextLayouter());
            SlideStage from = Stage(0), to = Stage(1);
            _stage = new TransitionStage(from, to, t) { Pixel = 3 };
            _holder = new ContainerVisual { Transform = new ScaleTransform(1 / 3.0, 1 / 3.0), Children = { _stage } };

            SlideStage Stage(int i)
            {
                var slide = PreparedSlide.Make(renderer, p, p.Slides[i], 1 / 3.0, false);
                var stage = new SlideStage(slide, new SlideRun(SlideTiming.None, slide));
                stage.Show(0);
                return stage;
            }
        }

        public (double Old, double New, double Black) At(double time)
        {
            _stage.Show(time);
            var b = new RenderTargetBitmap(Width, Height, 96, 96, PixelFormats.Pbgra32);
            b.Render(_holder);
            _pixels = new byte[Width * Height * 4];
            b.CopyPixels(_pixels, Width * 4, 0);
            return Of(0, 1);
        }

        /// <summary>The same of a part of the last picture, from one share of its width to another.</summary>
        public (double Old, double New, double Black) Of(double from, double to)
        {
            double old = 0, fresh = 0, black = 0;
            int a = (int)(from * Width), b = (int)(to * Width);
            for (var y = 0; y < Height; y++)
                for (var x = a; x < b; x++)
                {
                    var i = (y * Width + x) * 4;
                    fresh += _pixels[i] / 255.0;
                    old += _pixels[i + 2] / 255.0;
                    if (_pixels[i] < 8 && _pixels[i + 2] < 8) black++;
                }
            double n = (b - a) * Height;
            return (old / n, fresh / n, black / n);
        }

        public void Dispose()
        {
            _stage.Release();
            _package.Dispose();
        }
    }
}
