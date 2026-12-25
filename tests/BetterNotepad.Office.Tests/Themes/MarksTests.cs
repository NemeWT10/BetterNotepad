using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Tests.Grid;
using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Office.Tests.SlidesViews;
using BetterNotepad.Office.Tests.WordViews;
using BetterNotepad.Sheet;
using BetterNotepad.UI.Themes;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using GridHost = BetterNotepad.Office.Tests.Grid.ViewHarness;
using ObjectTests = BetterNotepad.Office.Tests.WordViews.ObjectTests;
using PageHost = BetterNotepad.Office.Tests.WordViews.ViewHarness;

namespace BetterNotepad.Office.Tests.Themes;

/// <summary>
/// Selections, frames and handles in every theme of the app, over white, black and a ground in the very color of the marks. What is
/// compared is the picture with the mark and the one without it: enough pixels have to differ clearly.
/// </summary>
public class MarksTests
{
    public static TheoryData<string> Themes => [.. Palettes.All.Select(static p => p.Id)];

    /// <summary>Every theme with a slide that is white, black, or as the marks themselves.</summary>
    public static TheoryData<string, string> Slides
    {
        get
        {
            var all = new TheoryData<string, string>();
            foreach (var p in Palettes.All)
                foreach (var ground in new[] { "white", "black", "same" }) all.Add(p.Id, ground);
            return all;
        }
    }

    // ───────────── measuring ─────────────

    private static double Light(uint p)
    {
        static double L(uint v) => v / 255.0 is var x && x <= 0.03928 ? x / 12.92 : Math.Pow((x + 0.055) / 1.055, 2.4);
        return 0.2126 * L(p >> 16 & 255) + 0.7152 * L(p >> 8 & 255) + 0.0722 * L(p & 255);
    }

    /// <param name="area">Only this part, in units of a picture that is <paramref name="width"/> units wide: rulers, headings and bars change with the selection too.</param>
    private static uint[] Pixels(string path, Rect? area = null, double width = 900)
    {
        // from the bytes: WPF keeps the picture it once read from a path
        using var file = new MemoryStream(File.ReadAllBytes(path));
        var b = new FormatConvertedBitmap(new PngBitmapDecoder(file, BitmapCreateOptions.None, BitmapCacheOption.OnLoad).Frames[0], PixelFormats.Bgra32, null, 0);
        var part = new Int32Rect(0, 0, b.PixelWidth, b.PixelHeight);
        if (area is { } a)
        {
            var k = b.PixelWidth / width;
            a = Rect.Intersect(new Rect(a.X * k, a.Y * k, a.Width * k, a.Height * k), new Rect(0, 0, b.PixelWidth, b.PixelHeight));
            part = new Int32Rect((int)a.X, (int)a.Y, (int)a.Width, (int)a.Height);
        }
        var all = new uint[part.Width * part.Height];
        b.CopyPixels(part, all, part.Width * 4, 0);
        return all;
    }

    /// <summary>How many pixels differ by at least this contrast.</summary>
    private static int Seen(uint[] without, uint[] with, double contrast)
    {
        Assert.Equal(without.Length, with.Length);
        var n = 0;
        for (var i = 0; i < with.Length; i++)
        {
            if (with[i] == without[i]) continue;
            double a = Light(with[i]), b = Light(without[i]);
            if ((Math.Max(a, b) + 0.05) / (Math.Min(a, b) + 0.05) >= contrast) n++;
        }
        return n;
    }

    private static void Shows(uint[] without, uint[] with, double contrast, int pixels, string what)
    {
        var n = Seen(without, with, contrast);
        Assert.True(n >= pixels, $"{what}: only {n} pixels differ by {contrast}:1, {pixels} should");
    }

    // ───────────── Word ─────────────

    private const string Table = "<w:tbl><w:tblPr><w:tblW w:w=\"9000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"9000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"9000\" w:type=\"dxa\"/><w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"101820\"/></w:tcPr><w:p><w:r><w:t>Nagłówek tabeli na ciemnym tle</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";

    /// <summary>A place of the page in the picture of the whole view, with a little room around it.</summary>
    private static Rect Area(PageHost h, int page, Rect bounds)
    {
        var r = h.View.Surface.ToSurface(page, bounds);
        r.Inflate(8, 8);
        return new Rect(h.View.Surface.TranslatePoint(r.TopLeft, h.View), r.Size);
    }

    private static int Around(Rect area) => (int)(2 * (area.Width + area.Height - 32));

    private static byte[] Plain(uint color)
    {
        var all = Enumerable.Repeat(color, 260 * 170).ToArray();
        return Office.Wpf.Viewing.PictureFile.Png(BitmapSource.Create(260, 170, 96, 96, PixelFormats.Pbgra32, null, all, 260 * 4));
    }

    private static PageHost Page(string theme, params string[] paragraphs)
    {
        var h = PageHost.Of(paragraphs, width: 900, height: 420);
        h.View.ShowsCaretAlways = true;
        h.Use(Palettes.ById(theme));
        return h;
    }

    [Theory]
    [MemberData(nameof(Themes))]
    public void Selected_text_of_a_document(string theme) => PageHost.Run(() =>
    {
        using var h = Page(theme, BoxSamples.Filler, Table, "Koniec");
        h.Editor.Select(new DocRange(PageHost.At(2, 0)));
        h.Settle();
        var page = Area(h, 0, h.View.Shown!.Pages[0].Body);
        var plain = Pixels(h.Save("accent-word-text-" + theme), page);
        h.Editor.Select(new DocRange(PageHost.At(0, 0), PageHost.At(0, BoxSamples.Filler.Length)));
        h.Settle();
        Shows(plain, Pixels(h.Save("accent-word-text-" + theme), page), 1.15, 15000, "text on white");
        var cell = h.Document.FirstIn(StoryId.Body, BlockPath.Of(1).CellOf(0, 0));
        h.Editor.Select(new DocRange(cell, cell.At(20)));
        h.Settle();
        Shows(plain, Pixels(h.Save("accent-word-dark-cell-" + theme), page), 1.15, 2500, "text in a dark cell");
    });

    [Theory]
    [MemberData(nameof(Themes))]
    public void A_picture_with_handles_and_while_it_is_cropped(string theme) => PageHost.Run(() =>
    {
        foreach (var (name, color) in new[] { ("light", 0xFFFAFAFA), ("dark", 0xFF182028) })
        {
            using var h = Page(theme, "Przed", "Po");
            h.View.InsertPictures([(Plain(color), "a")]);
            h.Settle();
            var at = h.View.SelectedObject!.Value.At;
            var place = h.View.PlaceOf(at)!.Value;
            var area = Area(h, place.Page, place.Bounds);
            h.Editor.Select(new DocRange(PageHost.At(1, 0)));
            h.Settle();
            var plain = Pixels(h.Save($"accent-word-picture-{name}-{theme}"), area);
            h.Editor.Select(new DocRange(at, at.At(at.Offset + 1)));
            h.Settle();
            Shows(plain, Pixels(h.Save($"accent-word-picture-{name}-{theme}"), area), 3, Around(area), $"frame and handles of a {name} picture");
            h.View.StartCrop();
            h.Settle();
            Shows(plain, Pixels(h.Save($"accent-word-crop-{name}-{theme}"), area), 3, Around(area), $"frame of the crop of a {name} picture");
        }
    });

    [Theory]
    [MemberData(nameof(Themes))]
    public void A_text_box_that_is_written_in(string theme) => PageHost.Run(() =>
    {
        var box = BoxSamples.Float(BoxSamples.Shape(220, 90, BoxSamples.P("Tekst w polu")).Replace("FFFFDD", "101820", StringComparison.Ordinal), 220, 90);
        using var h = Page(theme, BoxSamples.Host(box), "Koniec");
        h.Editor.Select(new DocRange(PageHost.At(1, 0)));
        h.Settle();
        var place = h.View.PlaceOf(PageHost.At(0, 0))!.Value;
        var area = Area(h, place.Page, place.Bounds);
        var plain = Pixels(h.Save("accent-word-box-" + theme), area);
        Assert.True(h.View.EditTextBox(PageHost.At(0, 0)));
        h.Settle();
        // four of seven parts of the line are drawn
        Shows(plain, Pixels(h.Save("accent-word-box-" + theme), area), 3, Around(area) / 2, "the dashed frame");
    });

    [Fact]
    public void The_caret_is_light_where_the_ground_is_dark() => PageHost.Run(() =>
    {
        using var h = Page("daylight", BoxSamples.Filler, Table, "Koniec");
        Assert.False(h.View.CaretIsLight);
        h.Editor.Select(new DocRange(h.Document.FirstIn(StoryId.Body, BlockPath.Of(1).CellOf(0, 0))));
        h.Settle();
        Assert.True(h.View.CaretIsLight);
    });

    // ───────────── Excel ─────────────

    [Theory]
    [MemberData(nameof(Themes))]
    public void Selected_cells_and_a_picture_on_a_sheet(string theme) => GridHarness.OnUi(() =>
    {
        using var h = new GridHost(Workbook.New(SheetCulture.English));
        h.View.Resources.MergedDictionaries.Add(TestTheme.Of(Palettes.ById(theme)));
        h.Book.Editor.SetFormat(h.Sheet, [GridHost.R("F2:H8")], static s => s with { Fill = CellFill.Solid(SheetColor.Rgb(0x101820)) });
        h.View.Surface.IsActive = true;
        const int around = 2 * (3 * 64 + 7 * 20) - 24; // three columns and seven rows, without the corner of the fill handle
        var plain = Picture("K20");
        Shows(plain, Picture("B2:D8", "cells"), 1.15, 15000, "the fill of the cells");
        Shows(plain, Picture("B2:D8"), 3, around, "the frame of the cells");
        Shows(plain, Picture("F2:H8", "dark-cells"), 3, around, "the frame of dark cells");
        Shows(plain, Picture("G4", "dark-cell"), 3, 130, "the frame of a dark cell");
        h.View.Surface.IsActive = false;
        Shows(plain, Picture("B2:D8", "cells-inactive"), 3, around, "the frame while the keyboard is elsewhere");
        h.View.Surface.IsActive = true;

        h.Select("F3");
        h.View.InsertPicture(ObjectTests.Picture(150, 80, 0xFF202830), "png", 150, 80);
        Shows(plain, Picture(null, "picture"), 3, 700, "frame and handles of a picture");

        uint[] Picture(string? range, string? name = null)
        {
            if (range is not null) h.Select(range);
            var picture = GridHarness.Draw(h.View, 1000, 420);
            var cells = new Rect(h.View.Surface.TranslatePoint(new Point(h.View.Surface.Layout.HeadingWidth, h.View.Surface.Layout.HeadingHeight), h.View), new Size(660, 260));
            return Pixels(GridHarness.Save(picture, $"accent-sheet-{name ?? "plain"}-{theme}"), cells, 1000);
        }
    });

    [Theory]
    [MemberData(nameof(Themes))]
    public void Text_that_is_written_in_a_box_on_a_sheet(string theme) => GridHarness.OnUi(() =>
    {
        using var h = new GridHost(Workbook.New(SheetCulture.English));
        h.View.Resources.MergedDictionaries.Add(TestTheme.Of(Palettes.ById(theme)));
        h.View.Surface.IsActive = true;
        h.Select("C4");
        ((Office.Wpf.Ribbon.IRibbonCommands)BetterNotepad.Sheet.Wpf.SheetCommands.Connect(h.View)).Execute("sheet.textbox", null);
        foreach (var c in "Text in a box") h.View.TypeLetters(c.ToString());
        Assert.True(h.View.IsWriting);
        var plain = Picture();
        h.View.HandleKey(Key.A, false, true, false);
        Shows(plain, Picture(), 1.15, 700, "selected text in the box");

        uint[] Picture() => Pixels(GridHarness.Save(GridHarness.Draw(h.View.Surface, 1000, 420), $"accent-sheet-box-{theme}"));
    });

    /// <summary>Thin lines of a warning: the yellow of the dark themes is too pale for a white page.</summary>
    [Fact]
    public void Warnings_show_on_white_and_on_black()
    {
        var c = ((SolidColorBrush)Office.Wpf.Viewing.Handles.Amber).Color;
        var light = Light((uint)(c.R << 16 | c.G << 8 | c.B));
        Assert.True(1.05 / (light + 0.05) >= 3 && (light + 0.05) / 0.05 >= 3);
    }

    // ───────────── slides ─────────────

    private static string Ground(string ground, string theme) => ground switch { "white" => "FFFFFF", "black" => "000000", _ => Palettes.ById(theme).AccentOnPaper.ToString()[3..] };

    [Theory]
    [MemberData(nameof(Slides))]
    public void Everything_over_a_slide(string theme, string ground) => SlidesHarness.Run(() =>
    {
        var ink = ground == "white" ? "202020" : "FFFFFF";
        var text = $"<a:r><a:rPr sz=\"3200\"><a:solidFill><a:srgbClr val=\"{ink}\"/></a:solidFill></a:rPr><a:t>Tekst na slajdzie</a:t></a:r>";
        var look = $"<a:solidFill><a:srgbClr val=\"{Ground(ground, theme)}\"/></a:solidFill>";
        string[] shapes = [Deck.Shape(2, 100, 100, 420, 120, "<a:noFill/>", text: text) + Deck.Shape(3, 600, 120, 220, 160, look)];
        using var h = SlidesHarness.Of(shapes, width: 1100, height: 640, background: $"<p:bg><p:bgPr>{look}<a:effectLst/></p:bgPr></p:bg>");
        h.Use(Palettes.ById(theme));
        h.Key(Key.Escape);
        var name = $"{theme}-{ground}";
        var plain = Pixels(h.Save("accent-slide-frame-" + name));

        // a clear pixel all the way around
        int Around(double width, double height) => (int)(2 * (width + height) * h.View.Surface.Geometry.Scale);

        h.Click(700, 200);
        Assert.Equal([3], h.Selected);
        Shows(plain, Pixels(h.Save("accent-slide-frame-" + name)), 3, Around(220, 160), "frame and handles");

        h.Key(Key.Escape);
        h.DragMouse(new Point(60, 60), new Point(900, 420), release: false);
        Shows(plain, Pixels(h.Save("accent-slide-marquee-" + name)), ground == "same" ? 2.5 : 3, Around(840, 360), "the marquee");
        h.View.Release(h.At(900, 420), ModifierKeys.None);

        h.Click(140, 160, 2);
        h.Key(Key.A, ModifierKeys.Control);
        Assert.False(h.Editor.Selection.Text!.Value.IsEmpty);
        var with = Pixels(h.Save("accent-slide-text-" + name));
        if (ground == "same") Shows(plain, with, 2, 500, "the edge around selected text");
        else Shows(plain, with, 1.15, 8000, "selected text");
    });

    [Theory]
    [MemberData(nameof(Slides))]
    public void An_equation_that_is_written_on_a_slide(string theme, string ground) => SlidesHarness.Run(() =>
    {
        var look = $"<a:solidFill><a:srgbClr val=\"{Ground(ground, theme)}\"/></a:solidFill>";
        using var h = SlidesHarness.Of([Deck.Shape(2, 100, 100, 420, 120, "<a:noFill/>", text: "Wzór: ")], width: 1100, height: 640, background: $"<p:bg><p:bgPr>{look}<a:effectLst/></p:bgPr></p:bg>");
        h.Use(Palettes.ById(theme));
        h.View.WriteIn(2);
        h.Key(Key.End);
        h.View.RunCommand("slides.equation");
        h.View.MathBox!.Editor.Type("x+y");
        h.Settle();
        // selected parts are painted by the editor of equations itself
        Assert.Equal(Palettes.ById(theme).AccentOnPaper, ((SolidColorBrush)h.View.MathBox!.Accent).Color);
        var box = h.View.MathBox;
        var area = new Rect(box.TranslatePoint(new Point(-4, -4), h.View), new Size(box.ActualWidth + 8, box.ActualHeight + 8));
        var with = Pixels(h.Save($"accent-slide-equation-{theme}-{ground}"), area, 1100);
        // the blinking caret of the slide would count as a part of the frame
        h.View.ShowsCaretAlways = false;
        h.View.RunCommand("slides.equation.done");
        h.Settle();
        Shows(Pixels(h.Save($"accent-slide-equation-plain-{theme}-{ground}"), area, 1100), with, 3, (int)(area.Width + area.Height), "the frame of the equation");
    });

    // ───────────── the sources ─────────────

    /// <summary>
    /// What is painted over pages, cells, slides and pictures takes the accent that shows there: Skin.On(paper), Skin.OnAny, ViewInk.Mark or
    /// "Brush.AccentOnPaper". Who really paints on a surface of the theme there adds the line here.
    /// </summary>
    [Fact]
    public void No_view_paints_the_plain_accent_over_its_page()
    {
        string[] own =
        [
            "PageSurface.cs: get => _paper ??= PaperLook.Of(Skin.Of(this)", "WordView.cs: private void UpdatePaper()", // makes the paper itself
            "WordView.Selection.cs: _surface.Caret.Show(bounds,", // takes the text color of a dark page
            "WordView.Tables.cs: var own = Skin.Of(this);", "WordView.Forms.cs: private ChoiceLook EquationPicture", // a small plate, a list
            "SlideSurface.cs: var skin = Skin.Of(this);", // the shadow of the slide
        ];
        var src = Path.GetFullPath(Path.Combine(SlidesHarness.Here(), "..", "..", "..", "src"));
        var files = Files("BetterNotepad.Word.Wpf/View").Where(static f => !f.Contains("\\Parts\\", StringComparison.Ordinal)).Concat(Files("BetterNotepad.Slides.Wpf/View").Where(static f => !f.Contains("\\Panels\\", StringComparison.Ordinal)))
            .Concat(Files("BetterNotepad.Sheet.Wpf/View").Where(static f => !f.EndsWith("Headings.cs", StringComparison.Ordinal))).Concat(Files("BetterNotepad.Imaging").Where(static f => Path.GetFileName(f).StartsWith("ImageViewer", StringComparison.Ordinal)));
        var plain = new Regex("\"Brush\\.Accent\"|Skin\\.Of\\(\\w+\\)(?!\\.On)|\\b(ink|Theme)\\.Accent\\b");
        var found = files.SelectMany(f => File.ReadLines(f).Where(l => plain.IsMatch(l) && !l.Contains("r(\"Brush.Accent\"", StringComparison.Ordinal)).Select(l => Path.GetFileName(f) + ": " + l.Trim()))
            .Where(l => !own.Any(o => l.StartsWith(o, StringComparison.Ordinal))).ToList();
        Assert.True(found.Count == 0, "The accent of the theme can be white:\n" + string.Join('\n', found));

        IEnumerable<string> Files(string folder) => Directory.EnumerateFiles(Path.GetFullPath(Path.Combine(src, folder)), "*.cs", SearchOption.AllDirectories);
    }
}
