using System.Diagnostics;
using System.Globalization;
using System.IO;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Pdf;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf.Printing;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.Printing;

namespace PrintCheck;

/// <summary>
/// PrintCheck &lt;file or folder, or the word fonts&gt; --out dir [--only text] [--png percent] [--no-diff] [--repeat N]
/// Writes every docx as PDF into the folder, then compares each page with our own drawing of it; --png also saves pictures of
/// the pages that differ in more than so many percent of their ink. --repeat: export again and again, for the time. Presentations: see <see cref="SlidePages"/>.
/// </summary>
internal static class Program
{
    private const double Scale = 1.5;

    private sealed class Seen(Action<int> tell) : IProgress<int>
    {
        public void Report(int value) => tell(value);
    }

    [STAThread]
    private static int Main(string[] args)
    {
        CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
        Console.OutputEncoding = System.Text.Encoding.UTF8;
        string from = args[0], to = Option("--out") ?? throw new ArgumentException("--out missing");
        var only = Option("--only");
        var limit = double.Parse(Option("--png") ?? "1000") / 100;
        var repeat = int.Parse(Option("--repeat") ?? "1");
        Directory.CreateDirectory(to);
        if (from == "cff")
        {
            // bare CFF fonts (*.cff in the folder) cut down to every third glyph, for comparing the outlines with another program
            foreach (var f in Directory.GetFiles(to, "*.cff"))
                File.WriteAllBytes(Path.ChangeExtension(f, ".sub"), CffSubset.Build(File.ReadAllBytes(f), [.. Enumerable.Range(0, int.Parse(Option("--only")!)).Where(i => i % 3 == 0).Select(i => (ushort)i)], "Sub") ?? []);
            return 0;
        }
        if (from == "fonts")
        {
            foreach (var (family, page) in FontPages.Make())
            {
                var pdf = Path.Combine(to, "font " + family + ".pdf");
                PdfWriter.Write([page], pdf);
                var raw = System.Text.Encoding.Latin1.GetString(File.ReadAllBytes(pdf));
                Report(family + (raw.Contains("/FontFile2") ? " T" : "") + (raw.Contains("/FontFile3") ? " C" : ""), [page], pdf, 0, 0);
            }
            return 0;
        }
        var files = File.Exists(from) ? [from] : Directory.GetFiles(from).Where(f => Path.GetExtension(f) is ".docx" or ".xlsx" or ".pptx" or ".pptm" or ".potx" or ".ppsx" && (only is null || Path.GetFileName(f).Contains(only, StringComparison.OrdinalIgnoreCase))).Order().ToArray();
        if (files.Any(static f => Path.GetExtension(f)[1] == 'p')) SlidePages.Head();
        else Console.WriteLine($"{"document",-30} {"pages",6} {"open ms",8} {"pdf ms",8} {"KB",7} {"worst page",12} {"mean",7}");
        foreach (var file in files)
        {
            var name = Path.GetFileNameWithoutExtension(file);
            var pdf = Path.Combine(to, name + ".pdf");
            try
            {
                One(file, name, pdf);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"{name,-30} FAILED {ex}");
            }
        }
        return 0;

        string? Option(string name) => Array.IndexOf(args, name) is >= 0 and var i && i + 1 < args.Length ? args[i + 1] : null;

        void One(string file, string name, string pdf)
        {
            if (Path.GetExtension(file)[1] == 'p')
            {
                SlidePages.One(file, name, pdf, n => Option(n) ?? (args.Contains(n) ? "" : null), !args.Contains("--no-diff"), limit, repeat);
                return;
            }
            var clock = Stopwatch.StartNew();
            if (Path.GetExtension(file) == ".xlsx")
            {
                using var book = Workbook.Open(OfficePackage.Open(file), SheetCulture.Polish);
                if (args.Contains("--plan"))
                {
                    // what the print view does when it is opened, and at every change
                    book.LoadAllAsync().GetAwaiter().GetResult();
                    for (var i = 0; i < 3; i++)
                    {
                        clock.Restart();
                        var source = new PrintSource(book.Active);
                        var setup = PrintSetup.Of(book.Active);
                        var plan = new PrintPlan(source, setup);
                        var first = clock.Elapsed.TotalMilliseconds;
                        clock.Restart();
                        var fitted = new PrintPlan(source, setup.FitWidth());
                        var change = clock.Elapsed.TotalMilliseconds;
                        clock.Restart();
                        var found = plan.Findings.Count;
                        Console.WriteLine($"{name}: first plan {first:0} ms ({plan.PageCount} pages), fitted {change:0.0} ms ({fitted.PageCount} pages, {fitted.Percent} %), {found} findings {clock.Elapsed.TotalMilliseconds:0} ms");
                    }
                    return;
                }
                var sheets = SheetPrinting.Pages(book, new SheetPrintOptions { What = PrintWhat.Workbook, FileName = Path.GetFileName(file) });
                var loaded = clock.Elapsed.TotalMilliseconds;
                clock.Restart();
                var most = 0L;
                var watched = new Seen(n =>
                {
                    if (n % 200 != 0) return;
                    var now = GC.GetTotalMemory(false);
                    most = Math.Max(most, now);
                    if (n % 2000 == 0) Console.WriteLine($"    {n} pages after {clock.ElapsedMilliseconds} ms, managed {now >> 20} MB, private {Process.GetCurrentProcess().PrivateMemorySize64 >> 20} MB");
                });
                PdfWriter.Write(sheets, pdf, SheetPrinting.Information(book, name), watched);
                Report(name, sheets, pdf, loaded, clock.Elapsed.TotalMilliseconds);
                return;
            }
            using var package = OfficePackage.Open(file);
            var document = WordReader.Read(package);
            var pages = WordPrinting.Pages(new LayoutEngine(package).Layout(document), package);
            var open = clock.Elapsed.TotalMilliseconds;
            var best = double.MaxValue;
            for (var i = 0; i < repeat; i++)
            {
                clock.Restart();
                PdfWriter.Write(pages, pdf, WordPrinting.Information(document, package, name));
                best = Math.Min(best, clock.Elapsed.TotalMilliseconds);
            }
            Report(name, pages, pdf, open, best);
        }

        void Report(string name, IReadOnlyList<PrintPage> pages, string pdf, double open, double writing)
        {
            double worst = 0, sum = 0;
            int at = 0, n = Math.Min(pages.Count, 70);
            if (!args.Contains("--no-diff"))
            {
                var doc = PdfDocumentHandle.OpenAsync(pdf).GetAwaiter().GetResult();
                for (var i = 0; i < n; i++)
                {
                    var ours = PageDiff.Draw(pages[i], Scale);
                    var theirs = PageDiff.Shrink(doc.RenderPageAsync(i, PageDiff.RenderScale(Scale)).GetAwaiter().GetResult());
                    var d = PageDiff.Compare(ours, theirs, null);
                    if (d > limit) PageDiff.Compare(ours, theirs, Path.Combine(Path.GetDirectoryName(pdf)!, "diff", $"{name}-{i + 1}.png"));
                    sum += d;
                    if (d > worst) (worst, at) = (d, i + 1);
                }
                doc.DisposeAsync().AsTask().GetAwaiter().GetResult();
            }
            Console.WriteLine($"{name,-30} {pages.Count,6} {open,8:0} {writing,8:0} {new FileInfo(pdf).Length / 1024.0,7:0} {worst,7:P1} p{at,-3} {sum / Math.Max(1, n),7:P1}");
        }
    }
}
