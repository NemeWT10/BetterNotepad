using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Pdf;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Wpf.Printing;
using BetterNotepad.Slides.Wpf.Rendering;
using BetterNotepad.Slides.Wpf.Typesetting;

namespace PrintCheck;

/// <summary>
/// Presentations: --layout slides|notes|outline|1|2|3|4|6|9, --ink gray|bw, --white, --comments, --hidden, --ref folder. With references (ref\&lt;name&gt;\slides.pdf,
/// slide-N.png, text of the PDF) every page is also compared with PowerPoint's: the number of pages, the pictures, where every word stands.
/// </summary>
internal static class SlidePages
{
    public static void Head() => Console.WriteLine($"{"presentation",-24} {"pages",9} {"open",5} {"lay",5} {"pdf ms",7} {"KB",6} {"theirs",6} {"pdf/screen",10} {"worst",9} {"pdf/PPT",8} {"worst",9} {"words",11} {"found",6} {"off pt",7} {"90%",6} {"links",5} {"marks",5}");

    public static void One(string file, string name, string pdf, Func<string, string?> option, bool diff, double limit, int repeat)
    {
        var clock = Stopwatch.StartNew();
        using var package = OfficePackage.Open(File.ReadAllBytes(file));
        var p = PresentationReader.Read(package);
        var open = clock.Elapsed.TotalMilliseconds;
        var o = new SlidesPrintOptions { Hidden = option("--hidden") is not null, WhiteBackground = option("--white") is not null, Comments = option("--comments") is not null };
        o = option("--layout") switch
        {
            null or "slides" => o, "notes" => o with { Layout = PrintedLayout.Notes }, "outline" => o with { Layout = PrintedLayout.Outline }, var n => o with { Layout = PrintedLayout.Handouts, PerPage = int.Parse(n!) },
        };
        o = o with { Ink = option("--ink") switch { "gray" => PrintInk.Gray, "bw" => PrintInk.BlackAndWhite, _ => PrintInk.Color } };
        double lay = 0, best = double.MaxValue;
        IReadOnlyList<PrintPage> pages = [];
        for (var i = 0; i < repeat; i++)
        {
            clock.Restart();
            var layouter = new TextLayouter();
            pages = SlidesPrinting.Pages(p, package, new SlideRenderer(package, layouter), layouter, o, SlidesPrintTexts.Polish, null, true, new DateTime(2026, 12, 23, 12, 0, 0));
            lay = clock.Elapsed.TotalMilliseconds;
            clock.Restart();
            PdfWriter.Write(pages, pdf, SlidesPrinting.Information(p, package, name));
            best = Math.Min(best, clock.Elapsed.TotalMilliseconds);
        }
        var reference = option("--ref") is { } root && Directory.Exists(Path.Combine(root, name)) && o is { Layout: PrintedLayout.Slides, Ink: PrintInk.Color, WhiteBackground: false } ? Path.Combine(root, name) : null;
        double own = 0, ownWorst = 0, theirs = 0, theirsWorst = 0;
        int ownAt = 0, theirsAt = 0, compared = 0, words = 0, found = 0;
        var away = new List<double>();
        var doc = PdfDocumentHandle.OpenAsync(pdf).GetAwaiter().GetResult();
        var numbers = Enumerable.Range(0, p.Slides.Length).Where(i => o.Hidden || !p.Slides[i].Hidden).ToList();
        if (diff)
            for (var i = 0; i < Math.Min(pages.Count, 70); i++)
            {
                var written = PageDiff.Shrink(doc.RenderPageAsync(i, PageDiff.RenderScale(1.5)).GetAwaiter().GetResult());
                var drawn = PageDiff.Draw(pages[i], 1.5);
                var d = PageDiff.Compare(drawn, written, null);
                if (d > limit) PageDiff.Compare(drawn, written, Path.Combine(Path.GetDirectoryName(pdf)!, "diff", $"{name}-{i + 1}.png"));
                own += d;
                if (d > ownWorst) (ownWorst, ownAt) = (d, i + 1);
                if (reference is null || !File.Exists(Path.Combine(reference, $"slide-{numbers[i] + 1}.png"))) continue;
                var picture = Fit(Path.Combine(reference, $"slide-{numbers[i] + 1}.png"), written.PixelWidth, written.PixelHeight);
                var t = PageDiff.Compare(picture, written, null);
                if (t > limit) PageDiff.Compare(picture, written, Path.Combine(Path.GetDirectoryName(pdf)!, "diff", $"{name}-{i + 1}-ppt.png"));
                compared++;
                theirs += t;
                if (t > theirsWorst) (theirsWorst, theirsAt) = (t, i + 1);
            }
        var theirPages = 0;
        if (reference is not null && File.Exists(Path.Combine(reference, "slides.pdf")))
        {
            var ppt = PdfDocumentHandle.OpenAsync(Path.Combine(reference, "slides.pdf")).GetAwaiter().GetResult();
            theirPages = ppt.PageCount;
            for (var i = 0; i < Math.Min(theirPages, pages.Count); i++)
            {
                var here = Words(doc.GetPageTextLayoutAsync(i).GetAwaiter().GetResult());
                foreach (var w in Words(ppt.GetPageTextLayoutAsync(i).GetAwaiter().GetResult()))
                {
                    words++;
                    var near = here.Where(h => h.Text == w.Text).Select(h => Math.Max(Math.Abs(h.X - w.X), Math.Abs(h.Y - w.Y))).DefaultIfEmpty(1e9).Min();
                    if (near > 40)
                    {
                        if (option("--words") is not null) Console.WriteLine($"    {i + 1}: {w.Text} ({w.X:0}, {w.Y:0})");
                        continue;
                    }
                    found++;
                    away.Add(near);
                }
            }
            ppt.DisposeAsync().AsTask().GetAwaiter().GetResult();
        }
        doc.DisposeAsync().AsTask().GetAwaiter().GetResult();
        away.Sort();
        var n70 = Math.Max(1, Math.Min(pages.Count, 70));
        Console.WriteLine($"{name,-24} {pages.Count,4}/{(reference is null ? "-" : theirPages.ToString()),-4} {open,5:0} {lay,5:0} {best,7:0} {new FileInfo(pdf).Length / 1024.0,6:0} {(reference is null ? 0 : new FileInfo(Path.Combine(reference, "slides.pdf")).Length / 1024.0),6:0} {own / n70,10:P2} {ownWorst,5:P0} {ownAt,3} {theirs / Math.Max(1, compared),8:P1} {theirsWorst,5:P0} {theirsAt,3} {words,11} {(words == 0 ? 0 : (double)found / words),6:P0} {(away.Count == 0 ? 0 : away[away.Count / 2]),7:0.00} {(away.Count == 0 ? 0 : away[away.Count * 9 / 10]),6:0.00} {pages.Sum(static x => x.Links.Count),5} {pages.Sum(static x => x.Bookmarks.Count),5}");
    }

    private static BitmapSource Fit(string png, int width, int height)
    {
        var b = BitmapFrame.Create(new Uri(png), BitmapCreateOptions.None, BitmapCacheOption.OnLoad);
        var group = new DrawingGroup();
        RenderOptions.SetBitmapScalingMode(group, BitmapScalingMode.Fant);
        group.Children.Add(new ImageDrawing(b, new Rect(0, 0, width, height)));
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen()) dc.DrawDrawing(group);
        var made = new RenderTargetBitmap(width, height, 96, 96, PixelFormats.Pbgra32);
        made.Render(visual);
        return made;
    }

    /// <summary>Words with the left and lower edge of their first letter, both files read by the same program.</summary>
    private static List<(string Text, double X, double Y)> Words(PdfPageText text)
    {
        var list = new List<(string, double, double)>();
        for (var i = 0; i < text.Length;)
        {
            var from = i;
            while (i < text.Length && !char.IsWhiteSpace(text.Text[i])) i++;
            if (i > from && from < text.CharBoxes.Length) list.Add((text.Text[from..i], text.CharBoxes[from].Left, text.CharBoxes[from].Bottom));
            i++;
        }
        return list;
    }
}
