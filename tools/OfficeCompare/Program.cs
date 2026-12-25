using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Word.Hyphenation;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.Rendering;

namespace OfficeCompare;

/// <summary>
/// OfficeCompare &lt;corpus&gt; [name …] [--diff N] [--png dir] [--pages 1-3] [--workers N] [--docs dir] [--suffix -doc]
/// --words list: divides words as given lists say (see <see cref="UseWords"/>).
/// OfficeCompare &lt;corpus&gt; [name …] --check: looks for lost text, wrong caret places and clicks (see <see cref="LayoutCheck"/>).
/// OfficeCompare &lt;corpus&gt; name … --boxes [--pages 1-3]: prints lines, rows and drawings with their places.
/// OfficeCompare &lt;corpus&gt; [name …] --speed: times and memory of reading, laying out, drawing and editing.
/// corpus\docx\**\*.docx against corpus\ref\&lt;name&gt;\lines.json: a table with pages, share of lines with the same text on the same
/// page and how far they stand from Word's on average (left edge, right edge, baseline); --diff prints the first differences, --png writes Word's page (left) next to ours.
/// </summary>
internal static class Program
{
    private sealed record Result(string Name, int Pages, int RefPages, int Same, int Lines, int RefLines, double Dx, double Dr, double Dy, double MaxDy, double ReadMs, double FirstMs, double AllMs, List<string> Notes, DocumentLayout? Layout, string? Error);

    [STAThread]
    private static int Main(string[] args)
    {
        CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
        Console.OutputEncoding = System.Text.Encoding.UTF8;
        var root = args.FirstOrDefault(a => !a.StartsWith("--")) ?? throw new ArgumentException("corpus folder missing");
        int diff = int.Parse(Option("--diff") ?? "0"), workers = int.Parse(Option("--workers") ?? "3");
        var png = Option("--png");
        _pictures = png is not null;
        var pages = (Option("--pages") ?? "1-999").Split('-').Select(int.Parse).ToArray();
        var names = new List<string>();
        for (var i = 0; i < args.Length; i++)
        {
            if (args[i] is "--speed" or "--cold" or "--boxes" or "--check") continue;
            if (args[i].StartsWith("--")) i++;
            else if (args[i] != root) names.Add(args[i]);
        }
        if (Option("--cold-one") is { } single) return Speed.Cold(single);
        if (Option("--words") is { } given) UseWords(given);
        if (args.Contains("--cold")) return Speed.ColdAll(root, names);
        if (args.Contains("--speed")) return Speed.Run(root, names);
        if (args.Contains("--check")) return Check(root, names);
        if (args.Contains("--boxes")) return Boxes(root, names, pages);
        // documents from elsewhere whose references have an addition to their name (converted old files: --docs folder --suffix -doc)
        var docs = Option("--docs") ?? Path.Combine(root, "docx");
        _suffix = Option("--suffix") ?? "";
        var files = Directory.EnumerateFiles(docs, "*.docx", SearchOption.AllDirectories)
            .Where(f => File.Exists(RefOf(root, f)) && (names.Count == 0 || names.Exists(n => Path.GetFileNameWithoutExtension(f).Contains(n, StringComparison.OrdinalIgnoreCase)))).OrderBy(f => Path.GetRelativePath(root, f)).ToArray();
        var clock = Stopwatch.StartNew();
        var results = new Result[files.Length];
        Parallel.For(0, files.Length, new ParallelOptions { MaxDegreeOfParallelism = workers }, i => results[i] = Compare(files[i], RefOf(root, files[i]), diff));
        Console.WriteLine($"{"document",-28} {"pages",9} {"lines same",16} {"share",7} {"|dx|",6} {"|dr|",6} {"|dy|",6} {"max dy",7} {"read",6} {"first",6} {"all ms",7}");
        foreach (var r in results)
        {
            if (r.Error is not null)
            {
                Console.WriteLine($"{r.Name,-28} ERROR {r.Error}");
                continue;
            }
            Console.WriteLine($"{r.Name,-28} {r.Pages + (r.Pages == r.RefPages ? " = " : " ! ") + r.RefPages,9} {r.Same + " / " + r.RefLines,16} {Share(r),6:0.0}% {r.Dx,6:0.00} {r.Dr,6:0.00} {r.Dy,6:0.00} {r.MaxDy,7:0.0} {r.ReadMs,6:0} {r.FirstMs,6:0} {r.AllMs,7:0}");
            foreach (var n in r.Notes) Console.WriteLine("    " + n);
        }
        var good = results.Where(r => r.Error is null).ToArray();
        Console.WriteLine($"{good.Count(r => r.Pages == r.RefPages)} of {files.Length} with the same number of pages, {100.0 * good.Sum(r => r.Same) / Math.Max(1, good.Sum(r => Math.Max(r.Lines, r.RefLines))):0.0}% of all lines, {clock.ElapsedMilliseconds} ms");
        if (png is not null)
        {
            Directory.CreateDirectory(png);
            foreach (var r in good)
                foreach (var p in r.Layout!.Pages)
                    if (p.Index + 1 >= pages[0] && p.Index + 1 <= pages[^1]) SideBySide(p, Path.Combine(root, "ref", r.Name + _suffix, $"page-{p.Index + 1}.png"), Path.Combine(png, $"{r.Name}-{p.Index + 1}.png"));
        }
        return 0;

        string? Option(string name) => Array.IndexOf(args, name) is >= 0 and var i && i + 1 < args.Length ? args[i + 1] : null;
    }

    private static readonly List<object> Kept = [];

    /// <summary>
    /// Divides words as two lists say (name-pl.txt, name-en-us.txt: one word with its hyphens per line) instead of by the patterns: shows
    /// whether lines differ because of the layout or because of the words.
    /// </summary>
    private static void UseWords(string name)
    {
        var loaded = (System.Collections.IDictionary)typeof(Hyphenator).GetField("Loaded", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!.GetValue(null)!;
        foreach (var language in new[] { "pl", "en-us" })
        {
            var h = new Hyphenator(LiangPatterns.Parse("", File.ReadAllText($"{name}_{language}.txt")));
            Kept.Add(h);
            loaded[language] = new WeakReference<Hyphenator>(h);
        }
    }

    private static int Check(string root, List<string> names)
    {
        var bad = 0;
        foreach (var f in Directory.EnumerateFiles(Path.Combine(root, "docx"), "*.docx", SearchOption.AllDirectories).Where(f => names.Count == 0 || names.Exists(n => f.Contains(n, StringComparison.OrdinalIgnoreCase))))
        {
            using var package = OfficePackage.Open(f);
            var problems = LayoutCheck.Problems(new LayoutEngine(package).Layout(WordReader.Read(package)));
            bad += problems.Count;
            if (problems.Count > 0) Console.WriteLine($"{Path.GetFileNameWithoutExtension(f)}: {problems.Count}");
            foreach (var p in problems.Take(6)) Console.WriteLine("    " + p);
        }
        Console.WriteLine($"{bad} problems");
        return bad;
    }

    /// <summary>Prints what stands where on the pages, for finding out why a line is where it is.</summary>
    private static int Boxes(string root, List<string> names, int[] pages)
    {
        foreach (var f in Directory.EnumerateFiles(Directory.Exists(Path.Combine(root, "docx")) ? Path.Combine(root, "docx") : root, "*.docx", SearchOption.AllDirectories).Where(f => names.Exists(n => f.Contains(n, StringComparison.OrdinalIgnoreCase))))
        {
            using var package = OfficePackage.Open(f);
            foreach (var p in new LayoutEngine(package).Layout(WordReader.Read(package)).Pages.Where(p => p.Index + 1 >= pages[0] && p.Index + 1 <= pages[^1]))
            {
                Console.WriteLine($"{Path.GetFileNameWithoutExtension(f)} page {p.Index + 1} body {p.Body.Top:0.00}…{p.Body.Bottom:0.00} blocks {p.FirstBlock}…{p.EndBlock} header {p.Header} footer {p.Footer}");
                foreach (var t in p.Tables)
                    foreach (var r in t.Rows) Console.WriteLine($"   table {t.Path} row {r.Row} {r.Top:0.00}…{r.Bottom:0.00}{(r.Repeated ? " repeated" : "")}{(r.HasStart ? "" : " goes on")}{(r.HasEnd ? "" : " cut")}  x {string.Join(' ', r.Cells.Select(c => $"{c.Bounds.Left:0.0}-{c.Bounds.Right:0.0}"))}");
                foreach (var l in p.Lines) Console.WriteLine($"   {l.Paragraph.Story.Kind} {l.Paragraph.Path} {l.Top,7:0.00} base {l.Baseline:0.00} h {l.Height:0.00}  x {l.Left:0.0}-{l.Right:0.0}  {l}".TrimEnd());
                foreach (var b in p.Floats) Console.WriteLine($"   float {b.Anchor} {b.Bounds} {b.Wrap}");
            }
        }
        return 0;
    }

    private static double Share(Result r) => r.RefLines == 0 ? 100 : 100.0 * r.Same / Math.Max(r.Lines, r.RefLines);

    private static string _suffix = "";
    private static bool _pictures;

    private static string RefOf(string root, string docx) => Path.Combine(root, "ref", Path.GetFileNameWithoutExtension(docx) + _suffix, "lines.json");

    private static Result Compare(string docx, string reference, int diff)
    {
        var name = Path.GetFileNameWithoutExtension(docx);
        try
        {
            var clock = Stopwatch.StartNew();
            var package = OfficePackage.Open(docx);
            using var closed = _pictures ? null : package; // pages drawn later still read their pictures
            var document = WordReader.Read(package);
            double read = clock.Elapsed.TotalMilliseconds, first = 0;
            clock.Restart();
            var layout = new LayoutEngine(package, new DrawingFactory { DecodeInPlace = _pictures }).Layout(document, null, _ => first = first == 0 ? clock.Elapsed.TotalMilliseconds : first);
            var all = clock.Elapsed.TotalMilliseconds;
            var theirs = PageLines.Reference(reference);
            var notes = new List<string>();
            int same = 0, lines = 0, refLines = 0;
            double dx = 0, dr = 0, dy = 0, most = 0;
            for (var p = 0; p < Math.Max(theirs.Count, layout.Pages.Count); p++)
            {
                var a = p < theirs.Count ? theirs[p] : [];
                var b = p < layout.Pages.Count ? PageLines.Ours(layout.Pages[p]) : [];
                lines += b.Count;
                refLines += a.Count;
                (a, b) = TextRow.Settle(a, b);
                foreach (var (i, j) in Match(a, b))
                {
                    if (i < 0) Note($"p{p + 1} only ours  {b[j].Y,6:0.0} x{b[j].X,6:0.0}  {Cut(b[j].Text)}");
                    else if (j < 0) Note($"p{p + 1} only Word {a[i].Y,6:0.0} x{a[i].X,6:0.0}  {Cut(a[i].Text)}");
                    else
                    {
                        same += a[i].Rows;
                        double ex = Math.Abs(a[i].X - b[j].X), er = Math.Abs(a[i].Right - b[j].Right), ey = Math.Abs(a[i].Y - b[j].Y);
                        dx += ex;
                        dr += er;
                        dy += ey;
                        most = Math.Max(most, ey);
                        if (ey > 0.6 || ex > 0.6 || er > 0.9) Note($"p{p + 1} moved x{b[j].X - a[i].X,6:+0.0;-0.0} right{b[j].Right - a[i].Right,6:+0.0;-0.0} y{b[j].Y - a[i].Y,6:+0.0;-0.0}  at {a[i].Y,6:0.0}  {Cut(a[i].Text)}");
                    }
                }
            }
            return new Result(name, layout.Pages.Count, theirs.Count, same, lines, refLines, dx / Math.Max(1, same), dr / Math.Max(1, same), dy / Math.Max(1, same), most, read, first, all, notes, layout, null);

            void Note(string s)
            {
                if (notes.Count < diff) notes.Add(s);
            }
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            return new Result(name, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, [], null, ex.GetType().Name + ": " + ex.Message + " " + string.Join(" < ", ex.StackTrace?.Split('\n').Take(6).Select(l => l.Trim()) ?? []));
        }

        static string Cut(string s) => s.Length > 90 ? s[..90] + "…" : s;
    }

    /// <summary>Longest common subsequence of equal lines, in order; the rest as −1 on the other side.</summary>
    private static IEnumerable<(int A, int B)> Match(List<TextRow> a, List<TextRow> b)
    {
        var n = new int[a.Count + 1, b.Count + 1];
        for (var i = a.Count - 1; i >= 0; i--)
            for (var j = b.Count - 1; j >= 0; j--) n[i, j] = a[i].Key == b[j].Key ? n[i + 1, j + 1] + 1 : Math.Max(n[i + 1, j], n[i, j + 1]);
        int x = 0, y = 0;
        while (x < a.Count || y < b.Count)
        {
            if (x < a.Count && y < b.Count && a[x].Key == b[y].Key) yield return (x++, y++);
            else if (y >= b.Count || x < a.Count && n[x + 1, y] >= n[x, y + 1]) yield return (x++, -1);
            else yield return (-1, y++);
        }
    }

    // ───────────── pictures ─────────────

    private static void SideBySide(PageLayout page, string reference, string file)
    {
        double w = page.Width * 96 / 72, h = page.Height * 96 / 72;
        var v = new DrawingVisual();
        using (var dc = v.RenderOpen())
        {
            dc.DrawRectangle(Brushes.Gray, null, new Rect(0, 0, 2 * w + 12, h));
            if (File.Exists(reference))
            {
                var bmp = new BitmapImage();
                bmp.BeginInit();
                bmp.CacheOption = BitmapCacheOption.OnLoad;
                bmp.UriSource = new Uri(Path.GetFullPath(reference));
                bmp.EndInit();
                dc.DrawImage(bmp, new Rect(0, 0, w, h));
            }
            dc.PushTransform(new TranslateTransform(w + 12, 0));
            dc.DrawRectangle(Brushes.White, null, new Rect(0, 0, w, h));
            dc.PushTransform(new ScaleTransform(96.0 / 72, 96.0 / 72));
            dc.DrawDrawing(PageRenderer.Record(page));
            dc.Pop();
            dc.Pop();
        }
        var target = new RenderTargetBitmap((int)Math.Ceiling(2 * w + 12), (int)Math.Ceiling(h), 96, 96, PixelFormats.Pbgra32);
        target.Render(v);
        var png = new PngBitmapEncoder();
        png.Frames.Add(BitmapFrame.Create(target));
        using var s = File.Create(file);
        png.Save(s);
    }
}
