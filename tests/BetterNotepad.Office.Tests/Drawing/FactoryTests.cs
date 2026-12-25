using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Tests.Drawing;

public class FactoryTests
{
    private const string Ns = $"xmlns:a=\"{Namespaces.A}\" xmlns:r=\"{Namespaces.R}\" xmlns:pic=\"{Namespaces.Pic}\" xmlns:xdr=\"{Namespaces.Xdr}\" xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:w=\"{Namespaces.W}\"";

    /// <summary>Left half red, right half blue.</summary>
    private static byte[] TwoColors(int width = 200, int height = 100)
    {
        var d = new byte[width * height * 4];
        for (var i = 0; i < width * height; i++) (d[4 * i + (i % width < width / 2 ? 2 : 0)], d[4 * i + 3]) = (255, 255);
        var png = new PngBitmapEncoder();
        png.Frames.Add(BitmapFrame.Create(BitmapSource.Create(width, height, 96, 96, PixelFormats.Bgra32, null, d, width * 4)));
        var ms = new MemoryStream();
        png.Save(ms);
        return ms.ToArray();
    }

    private static (DrawingScope Scope, string Id) With(byte[] picture, string extension = ".png")
    {
        var p = OfficePackage.CreateEmpty();
        p.SetText("word/document.xml", "<x/>");
        p.SetPart("word/media/image1" + extension, picture, "image/" + extension[1..]);
        return (new DrawingScope(p, "word/document.xml", Theme.Default), p.AddRel("word/document.xml", "image", "word/media/image1" + extension));
    }

    private static XElem Picture(string id, string inBlip = "", string afterBlip = "<a:stretch><a:fillRect/></a:stretch>", string spPr = "") => XmlParser.Parse(
        $"<pic:pic {Ns}><pic:blipFill><a:blip r:embed=\"{id}\">{inBlip}</a:blip>{afterBlip}</pic:blipFill><pic:spPr>{spPr}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>");

    /// <summary>Colors of points of a piece drawn 100 × 50 pixels large on white, one pixel per point.</summary>
    private static Color[] Look(IPiece piece, params ReadOnlySpan<(int X, int Y)> at)
    {
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen())
        {
            dc.DrawRectangle(Brushes.White, null, new Rect(0, 0, 100, 50));
            piece.Draw(dc);
        }
        var bmp = new RenderTargetBitmap(100, 50, 96, 96, PixelFormats.Pbgra32);
        bmp.Render(visual);
        var r = new Color[at.Length];
        for (var i = 0; i < at.Length; i++)
        {
            var px = new byte[4];
            bmp.CopyPixels(new Int32Rect(at[i].X, at[i].Y, 1, 1), px, 4, 0);
            r[i] = Color.FromRgb(px[2], px[1], px[0]);
        }
        return r;
    }

    private static void Near(Color expected, Color actual, int tolerance = 12) =>
        Assert.True(Math.Abs(expected.R - actual.R) <= tolerance && Math.Abs(expected.G - actual.G) <= tolerance && Math.Abs(expected.B - actual.B) <= tolerance, $"expected {expected}, was {actual}");

    private static readonly Size Place = new(100, 50);

    [Fact]
    public void Pictures_arrive_in_the_background()
    {
        var (scope, id) = With(TwoColors(4000, 2000));
        var factory = new DrawingFactory();
        var piece = Assert.IsAssignableFrom<ILoadingPiece>(factory.Create(Picture(id), Place, scope));
        using var ready = new ManualResetEventSlim();
        piece.Ready += ready.Set;
        Assert.True(piece.IsLoading);
        Near(Colors.White, Look(piece, (25, 25))[0]); // not there yet, nothing waits
        Assert.True(ready.Wait(60000));
        Look(piece, (25, 25)); // the first drawing after "ready" holds the picture
        var seen = Look(piece, (25, 25), (75, 25));
        Near(Colors.Red, seen[0]);
        Near(Colors.Blue, seen[1]);
    }

    [Fact]
    public void Large_pictures_are_decoded_small()
    {
        var (scope, id) = With(TwoColors(4000, 2000));
        var store = new PictureStore(scope.Package, null) { InPlace = true };
        var part = scope.Package.RelById(scope.Part, id)!.Target;
        var small = store.Get(part, PictureEffects.None, 200, 100, out _, null)!;
        Assert.InRange(small.PixelWidth, 200, 260);
        Assert.Same(small, store.Get(part, PictureEffects.None, 210, 105, out _, null)); // kept while in use
        Assert.Equal(4000, store.Get(part, PictureEffects.None, 3900, 1950, out _, null)!.PixelWidth);
        Assert.True(small.IsFrozen);
    }

    [Fact]
    public void The_file_of_a_decoded_picture_does_not_stay_in_memory()
    {
        var (scope, id) = With(TwoColors(400, 200));
        var part = scope.Package.RelById(scope.Part, id)!.Target;
        var picture = Assert.IsType<System.Windows.Media.Imaging.BitmapImage>(new PictureStore(scope.Package, null) { InPlace = true }.Get(part, PictureEffects.None, 400, 200, out _, null));
        Assert.False(picture.StreamSource.CanRead); // closed, and it let go of its bytes
        // the pixels are there, a copy too, and a PDF still finds the file
        var pixels = new byte[400 * 200 * 4];
        new System.Windows.Media.Imaging.FormatConvertedBitmap(picture.Clone(), PixelFormats.Bgra32, null, 0).CopyPixels(pixels, 1600, 0);
        Assert.Equal((0, 0, 255), (pixels[0], pixels[1], pixels[2]));
        Assert.Equal((255, 0, 0), (pixels[^4], pixels[^3], pixels[^2]));
        Assert.Equal(scope.Package.ReadBytes(part), BetterNotepad.Office.Wpf.Printing.PictureBytes.Get(picture));
        Assert.Equal(400, BetterNotepad.Office.Wpf.Viewing.PictureFile.Decode(scope.Package.ReadBytes(part))!.PixelWidth);
    }

    [Fact]
    public void Cropping_flips_and_effects()
    {
        var (scope, id) = With(TwoColors());
        var factory = new DrawingFactory { DecodeInPlace = true };
        Color[] Of(XElem e) => Look(factory.Create(e, Place, scope), (25, 25), (75, 25));

        // the left half cut away: all blue
        var c = Of(Picture(id, afterBlip: "<a:srcRect l=\"50000\"/><a:stretch><a:fillRect/></a:stretch>"));
        Near(Colors.Blue, c[0]);
        Near(Colors.Blue, c[1]);
        Near(Colors.Blue, Of(Picture(id, spPr: "<a:xfrm flipH=\"1\"/>"))[0]);
        Near(Colors.Blue, Of(Picture(id, spPr: "<a:xfrm rot=\"10800000\"/>"))[0]);
        // red has 30 % of the brightness, blue 11 %
        c = Of(Picture(id, "<a:grayscl/>"));
        Near(Color.FromRgb(76, 76, 76), c[0]);
        Near(Color.FromRgb(29, 29, 29), c[1]);
        Near(Color.FromRgb(255, 128, 128), Of(Picture(id, "<a:alphaModFix amt=\"50000\"/>"))[0]);
        Near(Colors.White, Of(Picture(id, "<a:lum bright=\"100000\"/>"))[0]);
        Near(Colors.White, Of(Picture(id, "<a:clrChange><a:clrFrom><a:srgbClr val=\"FF0000\"/></a:clrFrom><a:clrTo><a:srgbClr val=\"FF0000\"><a:alpha val=\"0\"/></a:srgbClr></a:clrTo></a:clrChange>"))[0]);
        Near(Colors.Black, Of(Picture(id, "<a:biLevel thresh=\"50000\"/>"))[0]);
    }

    [Fact]
    public void Metafiles_are_played()
    {
        foreach (var (data, extension) in new[] { (Metafile(true), ".emf"), (Metafile(false), ".wmf") })
        {
            Assert.True(GdiPlus.IsMetafile(data), extension);
            var (scope, id) = With(data, extension);
            var c = Look(new DrawingFactory { DecodeInPlace = true }.Create(Picture(id), Place, scope), (50, 25), (2, 2));
            Near(Color.FromRgb(0, 128, 0), c[0]);
            Near(Colors.White, c[1]); // outside of what was drawn stays transparent
        }
    }

    [Fact]
    public void Linked_missing_and_broken_pictures_leave_a_box()
    {
        var (scope, _) = With(TwoColors());
        var outside = scope.Package.AddRel(scope.Part, "image", "https://example.invalid/tracker.png", external: true);
        scope.Package.SetPart("word/media/image2.png", [1, 2, 3], "image/png");
        var broken = scope.Package.AddRel(scope.Part, "image", "word/media/image2.png");
        var factory = new DrawingFactory { DecodeInPlace = true };
        foreach (var id in new[] { outside, broken, "rId99" })
        {
            var piece = factory.Create(Picture(id), Place, scope);
            Near(Color.FromRgb(244, 244, 244), Look(piece, (6, 6))[0]);
            Assert.False(Assert.IsAssignableFrom<ILoadingPiece>(piece).IsLoading);
        }
    }

    [Fact]
    public void Groups_place_turn_and_mirror_their_children()
    {
        var (scope, _) = With(TwoColors());
        string Box(int x, string color) => $"<xdr:sp><xdr:spPr><a:xfrm><a:off x=\"{x}\" y=\"0\"/><a:ext cx=\"100\" cy=\"100\"/></a:xfrm><a:prstGeom prst=\"rect\"/><a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill></xdr:spPr></xdr:sp>";
        XElem Group(string attributes) => XmlParser.Parse($"<xdr:grpSp {Ns}><xdr:grpSpPr><a:xfrm {attributes}><a:off x=\"0\" y=\"0\"/><a:ext cx=\"200\" cy=\"100\"/><a:chOff x=\"1000\" y=\"0\"/><a:chExt cx=\"200\" cy=\"100\"/></a:xfrm></xdr:grpSpPr>{Box(1000, "FF0000")}{Box(1100, "0000FF")}</xdr:grpSp>");
        var factory = new DrawingFactory();
        Near(Colors.Red, Look(factory.Create(Group(""), Place, scope), (25, 25))[0]);
        Near(Colors.Blue, Look(factory.Create(Group("flipH=\"1\""), Place, scope), (25, 25))[0]);
        Near(Colors.Blue, Look(factory.Create(Group("rot=\"10800000\""), Place, scope), (25, 25))[0]);
    }

    [Fact]
    public void A_shape_on_its_side_gets_its_own_size_back()
    {
        // Excel gives the cells the turned shape covers: 100 x 50 for a shape 50 wide and 100 high
        var (scope, _) = With(TwoColors());
        var e = XmlParser.Parse($"<xdr:sp {Ns}><xdr:spPr><a:xfrm rot=\"5400000\"><a:off x=\"0\" y=\"0\"/><a:ext cx=\"635000\" cy=\"1270000\"/></a:xfrm><a:prstGeom prst=\"rect\"/><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></xdr:spPr></xdr:sp>");
        Assert.All(Look(new DrawingFactory().Create(e, Place, scope), (3, 3), (97, 3), (3, 47), (97, 47)), c => Near(Colors.Red, c));
    }

    [Fact]
    public void Patterns_and_gradients_reach_every_corner()
    {
        var (scope, _) = With(TwoColors());
        Color[] Of(string fill, params ReadOnlySpan<(int, int)> at) => Look(new DrawingFactory().Create(XmlParser.Parse($"<xdr:sp {Ns}><xdr:spPr><a:prstGeom prst=\"rect\"/>{fill}</xdr:spPr></xdr:sp>"), Place, scope), at);
        const string stops = "<a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FF0000\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"0000FF\"/></a:gs></a:gsLst>";
        // stretched bands run along the diagonal: both other corners have the color of the middle
        var c = Of($"<a:gradFill>{stops}<a:lin ang=\"2700000\" scaled=\"1\"/></a:gradFill>", (1, 1), (98, 1), (1, 48), (50, 25), (98, 48));
        Near(Colors.Red, c[0]);
        Near(c[3], c[1]);
        Near(c[3], c[2]);
        Near(Colors.Blue, c[4]);
        // a circle stays a circle: as far down as to the right gives the same color
        c = Of($"<a:gradFill>{stops}<a:path path=\"circle\"><a:fillToRect l=\"50000\" t=\"50000\" r=\"50000\" b=\"50000\"/></a:path></a:gradFill>", (50, 45), (70, 25), (99, 49));
        Near(c[0], c[1]);
        Near(Colors.Blue, c[2]);
        // every pattern shows both colors
        foreach (var name in NewDocumentTests.PatternNames)
        {
            var seen = Of($"<a:pattFill prst=\"{name}\"><a:fgClr><a:srgbClr val=\"000000\"/></a:fgClr><a:bgClr><a:srgbClr val=\"FFFFFF\"/></a:bgClr></a:pattFill>", [.. Enumerable.Range(0, 256).Select(i => (20 + i % 16, 10 + i / 16))]);
            Assert.True(seen.Any(x => x.R < 160) && seen.Any(x => x.R > 95), name);
        }
    }

    [Fact]
    public void Style_references_use_the_theme()
    {
        var theme = Theme.Parse(XmlParser.Parse($"""
            <a:theme {Ns}><a:themeElements><a:clrScheme name="x"><a:accent1><a:srgbClr val="00B050"/></a:accent1></a:clrScheme><a:fmtScheme><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:lumMod val="50000"/></a:schemeClr></a:solidFill></a:fillStyleLst>
            <a:lnStyleLst><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="dash"/></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst><a:outerShdw blurRad="50800" dist="25400" dir="2700000"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle></a:effectStyleLst></a:fmtScheme></a:themeElements></a:theme>
            """));
        var style = XmlParser.Parse($"<xdr:style {Ns}><a:lnRef idx=\"1\"><a:schemeClr val=\"accent1\"/></a:lnRef><a:fillRef idx=\"2\"><a:schemeClr val=\"accent1\"/></a:fillRef><a:effectRef idx=\"1\"><a:schemeClr val=\"accent1\"/></a:effectRef><a:fontRef idx=\"minor\"><a:schemeClr val=\"lt1\"/></a:fontRef></xdr:style>");
        var look = ShapeLook.Resolve(null, style, theme);
        Assert.Equal("005828", ((SolidFill)look.Fill).Color.Hex);
        Assert.Equal(1, look.Line.Width);
        Assert.Equal([4, 3], look.Line.Dash);
        Assert.Equal(4, look.Shadow!.Blur);
        Assert.Equal(Rgba.White, look.TextColor);
        // the shape's own words win, what they leave out stays from the theme
        look = ShapeLook.Resolve(XmlParser.Parse($"<xdr:spPr {Ns}><a:noFill/><a:ln w=\"38100\"/><a:effectLst/></xdr:spPr>"), style, theme);
        Assert.IsType<NoFill>(look.Fill);
        Assert.Equal(3, look.Line.Width);
        Assert.Equal("00B050", ((SolidFill)look.Line.Fill).Color.Hex);
        Assert.Null(look.Shadow);
    }

    [Fact]
    public void Diagrams_show_the_drawing_office_keeps_for_them()
    {
        var (scope, _) = With(TwoColors());
        scope.Package.SetText("word/diagrams/drawing1.xml", $"<dsp:drawing {Ns} xmlns:dsp=\"http://schemas.microsoft.com/office/drawing/2008/diagram\"><dsp:spTree><dsp:grpSpPr/><dsp:sp><dsp:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"635000\" cy=\"635000\"/></a:xfrm><a:prstGeom prst=\"rect\"/><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></dsp:spPr></dsp:sp></dsp:spTree></dsp:drawing>", "application/xml");
        scope.Package.AddRel(scope.Part, "diagramDrawing", "word/diagrams/drawing1.xml");
        var c = Look(new DrawingFactory().Create(XmlParser.Parse("<dgm:relIds xmlns:dgm=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\"/>"), Place, scope), (25, 25), (75, 25));
        Near(Colors.Red, c[0]);
        Near(Colors.White, c[1]);
    }

    [Fact]
    public void New_shapes_are_drawn_and_well_formed()
    {
        var (scope, _) = With(TwoColors());
        foreach (var shape in Enum.GetValues<NewShape>())
        {
            var word = XmlParser.Parse(ShapeBuilder.WordInline(shape, 100, 50, 1, "Kształt 1"));
            Assert.Equal("635000", word.Descendant("wp:extent")!["cy"]);
            var sheet = XmlParser.Parse(ShapeBuilder.SheetShape(shape, 0, 0, 1270000, 635000, 2, "Kształt 2", "A < B"));
            foreach (var e in new[] { word, sheet })
            {
                var c = Look(new DrawingFactory().Create(e, Place, scope), (50, 25), (50, 0));
                if (shape is NewShape.Line or NewShape.Arrow) Assert.NotEqual(Colors.White, c[0]);
                else Assert.NotEqual(Colors.White, c[1]);
            }
        }
    }

    [Fact]
    public void Odd_content_never_throws()
    {
        var (scope, id) = With(TwoColors());
        var chart = ChartBuilder.AddTo(scope.Package, scope.Part, ChartBuilder.Build(new ChartSpec { Kind = ChartKind.Bubble, Series = ChartBuilder.FromTable("S", 0, 0, ChartTests.Table, ChartKind.Bubble) }));
        string[] sources =
        [
            Text(Picture(id)), ShapeBuilder.WordInline(NewShape.Arrow, 100, 50, 1, "x"), ChartBuilder.WordInline(chart, 1, "x", 100, 50),
            $"<w:pict {Ns}><v:shape type=\"#_x0000_t62\" style=\"width:100pt;height:50pt;rotation:20\" adj=\"1,2\" path=\"m@0,l,@1,21600qx,5,5al1,2,3,4,5,6wa1,2,3,4,5,6,7,8xe\" coordsize=\"21600,21600\" fillcolor=\"red\"><v:fill type=\"gradient\" color2=\"blue\" angle=\"-45\"/><v:textpath on=\"t\" string=\"abc\"/></v:shape></w:pict>",
        ];
        var random = new Random(7);
        var factory = new DrawingFactory { DecodeInPlace = true };
        foreach (var source in sources)
            for (var i = 0; i < 400; i++)
            {
                // digits replaced by other digits, signs and nothing: the text stays well-formed, the values become absurd
                var t = source.ToCharArray();
                for (var k = 0; k < 6; k++)
                {
                    var at = random.Next(t.Length);
                    if (char.IsAsciiDigit(t[at]) && t[at - 1] != ':' && !source[..at].EndsWith("rId", StringComparison.Ordinal)) t[at] = "0123456789-.,e%"[random.Next(15)];
                }
                XElem e;
                try { e = XmlParser.Parse(new string(t)); }
                catch (InvalidDataException) { continue; }
                foreach (var size in new[] { Place, new Size(0, 0), new Size(double.NaN, 5) }) Look(factory.Create(e, size, scope), (1, 1));
            }
        Look(factory.Create(XmlParser.Parse("<what/>"), Place, scope), (1, 1));

        static string Text(XElem _) => $"<pic:pic {Ns}><pic:blipFill><a:blip r:embed=\"rId1\"><a:lum bright=\"20000\"/></a:blip><a:srcRect l=\"10000\" t=\"5000\"/><a:tile tx=\"100\" ty=\"100\" sx=\"50000\" sy=\"50000\"/></pic:blipFill><pic:spPr><a:xfrm rot=\"600000\"><a:off x=\"0\" y=\"0\"/><a:ext cx=\"1270000\" cy=\"635000\"/></a:xfrm><a:prstGeom prst=\"roundRect\"><a:avLst><a:gd name=\"adj\" fmla=\"val 20000\"/></a:avLst></a:prstGeom><a:ln w=\"12700\"><a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"112233\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"445566\"/></a:gs></a:gsLst><a:path path=\"rect\"><a:fillToRect l=\"50000\" t=\"50000\" r=\"50000\" b=\"50000\"/></a:path></a:gradFill></a:ln></pic:spPr></pic:pic>";
    }

    /// <summary>Times and memory, printed when BN_MEASURE is set (Release, a quiet machine).</summary>
    [Fact]
    public void Measure()
    {
        if (Environment.GetEnvironmentVariable("BN_MEASURE") is null) return;
        var log = new List<string>();
        var (scope, id) = With(TwoColors(4000, 3000));
        var factory = new DrawingFactory();
        var picture = Picture(id);
        var shape = XmlParser.Parse(ShapeBuilder.SheetShape(NewShape.RoundedRectangle, 0, 0, 1270000, 635000, 1, "x", "Tekst w kształcie"));
        Time("shape: create + draw", 2000, () => Record(factory.Create(shape, Place, scope)));
        Time("picture: create", 2000, () => factory.Create(picture, Place, scope));
        Time("picture 12 Mpx: decode for 480 pt at 2 px/pt", 5, () => new PictureStore(scope.Package, null) { InPlace = true }.Get("word/media/image1.png", PictureEffects.None, 960, 720, out _, null));
        var emf = Metafile(true);
        Time("metafile 960 x 720", 10, () => GdiPlus.RenderMetafile(emf, 960, 720));
        var chart = ChartBuilder.AddTo(scope.Package, scope.Part, ChartBuilder.Build(new ChartSpec { Series = ChartBuilder.FromTable("S", 0, 0, ChartTests.Table, ChartKind.Column), Title = "Tytuł" }));
        var frame = XmlParser.Parse(ChartBuilder.WordInline(chart, 1, "x", 432, 252));
        Time("chart 3 x 4: read, lay out, draw", 300, () => Record(factory.Create(frame, new Size(432, 252), scope)));
        var many = new object?[1001, 4];
        for (var r = 0; r <= 1000; r++) for (var c = 0; c < 4; c++) many[r, c] = r == 0 ? "S" + c : c == 0 ? "p" + r : Math.Sin(r / 50.0 + c) * 100;
        chart = ChartBuilder.AddTo(scope.Package, scope.Part, ChartBuilder.Build(new ChartSpec { Kind = ChartKind.Line, Series = ChartBuilder.FromTable("S", 0, 0, many, ChartKind.Line), Title = "Tytuł" }));
        frame = XmlParser.Parse(ChartBuilder.WordInline(chart, 1, "x", 432, 252));
        Time("line chart 3 x 1000", 30, () => Record(factory.Create(frame, new Size(432, 252), scope)));

        var before = Settled();
        var kept = Enumerable.Range(0, 100).Select(_ => { var p = factory.Create(frame, new Size(432, 252), scope); Record(p); return p; }).ToList();
        log.Add($"memory of a drawn line chart 3 x 1000: {(Settled() - before) / 100 / 1024.0:0.0} KB");
        GC.KeepAlive(kept);
        before = Settled();
        var shapes = Enumerable.Range(0, 1000).Select(_ => { var p = factory.Create(shape, Place, scope); Record(p); return p; }).ToList();
        log.Add($"memory of a drawn shape with text: {(Settled() - before) / 1000 / 1024.0:0.0} KB");
        GC.KeepAlive(shapes);
        File.WriteAllLines(Path.Combine(Samples.OutputDir, "measure.txt"), log);

        static long Settled()
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            return GC.GetTotalMemory(true);
        }

        void Time(string what, int times, Action run)
        {
            run();
            var best = double.MaxValue;
            for (var round = 0; round < 5; round++)
            {
                var w = Stopwatch.StartNew();
                for (var i = 0; i < times; i++) run();
                best = Math.Min(best, w.Elapsed.TotalMilliseconds / times);
            }
            log.Add($"{what}: {best:0.000} ms");
        }

        static void Record(IPiece p)
        {
            using var dc = new DrawingVisual().RenderOpen();
            p.Draw(dc);
        }
    }

    // ───────────── a metafile made by GDI ─────────────

    /// <summary>A green box in the middle third of a 300 × 150 picture.</summary>
    internal static byte[] Metafile(bool enhanced)
    {
        var frame = new Rect32 { Right = 7938, Bottom = 3969 }; // hundredths of a millimetre
        var dc = enhanced ? CreateEnhMetaFileW(0, null, ref frame, null) : CreateMetaFileW(null);
        if (!enhanced)
        {
            SetWindowOrgEx(dc, 0, 0, 0);
            SetWindowExtEx(dc, 300, 150, 0);
        }
        var brush = CreateSolidBrush(0x008000);
        SelectObject(dc, brush);
        if (enhanced)
        {
            // device units of the reference screen: a third of the frame
            int w = GetDeviceCaps(dc, 8), mm = GetDeviceCaps(dc, 4), h = GetDeviceCaps(dc, 10), mmh = GetDeviceCaps(dc, 6);
            double kx = w / (double)mm * 79.38, ky = h / (double)mmh * 39.69;
            Rectangle(dc, (int)(kx / 3), (int)(ky / 3), (int)(kx * 2 / 3), (int)(ky * 2 / 3));
            var emf = CloseEnhMetaFile(dc);
            var data = new byte[GetEnhMetaFileBits(emf, 0, null)];
            GetEnhMetaFileBits(emf, (uint)data.Length, data);
            DeleteEnhMetaFile(emf);
            DeleteObject(brush);
            return data;
        }
        Rectangle(dc, 100, 50, 200, 100);
        var wmf = CloseMetaFile(dc);
        var bits = new byte[GetMetaFileBitsEx(wmf, 0, null)];
        GetMetaFileBitsEx(wmf, (uint)bits.Length, bits);
        DeleteMetaFile(wmf);
        DeleteObject(brush);
        return bits;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct Rect32
    {
        public int Left, Top, Right, Bottom;
    }

    [DllImport("gdi32.dll", CharSet = CharSet.Unicode)] private static extern nint CreateEnhMetaFileW(nint reference, string? file, ref Rect32 frame, string? description);
    [DllImport("gdi32.dll", CharSet = CharSet.Unicode)] private static extern nint CreateMetaFileW(string? file);
    [DllImport("gdi32.dll")] private static extern nint CloseEnhMetaFile(nint dc);
    [DllImport("gdi32.dll")] private static extern nint CloseMetaFile(nint dc);
    [DllImport("gdi32.dll")] private static extern uint GetEnhMetaFileBits(nint emf, uint size, byte[]? data);
    [DllImport("gdi32.dll")] private static extern uint GetMetaFileBitsEx(nint wmf, uint size, byte[]? data);
    [DllImport("gdi32.dll")] private static extern bool DeleteEnhMetaFile(nint emf);
    [DllImport("gdi32.dll")] private static extern bool DeleteMetaFile(nint wmf);
    [DllImport("gdi32.dll")] private static extern nint CreateSolidBrush(int color);
    [DllImport("gdi32.dll")] private static extern nint SelectObject(nint dc, nint item);
    [DllImport("gdi32.dll")] private static extern bool DeleteObject(nint item);
    [DllImport("gdi32.dll")] private static extern bool Rectangle(nint dc, int left, int top, int right, int bottom);
    [DllImport("gdi32.dll")] private static extern bool SetWindowOrgEx(nint dc, int x, int y, nint old);
    [DllImport("gdi32.dll")] private static extern bool SetWindowExtEx(nint dc, int x, int y, nint old);
    [DllImport("gdi32.dll")] private static extern int GetDeviceCaps(nint dc, int index);
}
