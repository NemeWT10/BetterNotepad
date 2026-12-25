using System.Collections.Concurrent;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Wpf;
using BetterNotepad.Slides.Wpf.Rendering;
using BetterNotepad.Slides.Wpf.Typesetting;

namespace SlidesPictures;

/// <summary>
/// SlidesPictures &lt;corpus&gt; [name …] [--out dir] [--slides 1-3] [--workers N] [--full] [--no-text] [--tolerance N]
/// Draws the slides of corpus\pptx\*.pptx (and corpus\micro) as pictures 1920 pixels wide and compares them with corpus\ref\&lt;name&gt;\slide-N.png. Writes for
/// every file one overview (PowerPoint, ours, differences), index.html with all of them, and prints the share of different pixels. --full
/// also writes each slide in full size.
/// SlidesPictures &lt;corpus&gt; [name …] --pages: masters, layouts, notes and the slides as on the canvas (with prompts), as name-pages.jpg.
/// SlidesPictures &lt;corpus&gt; [name …] --speed: time and memory of opening and drawing.
/// </summary>
internal static class Program
{
    /// <summary>What is said about a slide; the pictures it was found from are gone by then.</summary>
    private sealed record Found(double Share, double Mean, string Areas);

    private sealed record Page(string File, int Slide, double Ms, Found? Difference, string Problem);

    private const int Across = 1920;

    private static int Main(string[] args)
    {
        CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
        Console.OutputEncoding = Encoding.UTF8;
        string[] withValue = ["--out", "--slides", "--workers", "--tolerance"];
        var plain = args.Where((a, i) => !a.StartsWith("--", StringComparison.Ordinal) && (i == 0 || !withValue.Contains(args[i - 1]))).ToList();
        if (plain.Count == 0) throw new ArgumentException("corpus folder missing");
        var root = plain[0];
        var names = plain.Skip(1).ToList();
        var files = new[] { "pptx", "micro" }.Select(d => Path.Combine(root, d)).Where(Directory.Exists).SelectMany(static d => Directory.EnumerateFiles(d, "*.p*", SearchOption.AllDirectories)).Where(static f => Path.GetExtension(f).ToLowerInvariant() is ".pptx" or ".pptm" or ".potx" or ".ppsx" && !Path.GetFileName(f).StartsWith('~'))
            .Where(f => names.Count == 0 || names.Exists(n => Path.GetFileNameWithoutExtension(f).Contains(n, StringComparison.OrdinalIgnoreCase))).OrderBy(static f => f, StringComparer.OrdinalIgnoreCase).ToList();
        if (args.Contains("--speed")) return Speed.Run(files);

        var output = Option("--out") ?? Path.Combine(root, "..", "slides-ui-review", "render");
        Directory.CreateDirectory(output);
        var range = (Option("--slides") ?? "1-9999").Split('-').Select(int.Parse).ToArray();
        int workers = int.Parse(Option("--workers") ?? "4"), tolerance = int.Parse(Option("--tolerance") ?? "48");
        bool full = args.Contains("--full"), noText = args.Contains("--no-text");
        if (args.Contains("--pages")) return Pages.Run(files, output);
        var clock = Stopwatch.StartNew();

        var jobs = new ConcurrentQueue<(string File, int From, int To)>();
        foreach (var f in files)
        {
            using var package = OfficePackage.Open(File.ReadAllBytes(f));
            var n = PresentationReader.Read(package).Slides.Length;
            int first = range[0], last = Math.Min(range[^1], n);
            for (var i = first; i <= last; i += 12) jobs.Enqueue((f, i, Math.Min(i + 11, last)));
        }
        var pages = new ConcurrentBag<Page>();
        var strips = new ConcurrentDictionary<(string, int), (byte[]? Theirs, byte[] Ours, byte[]? Difference)>();
        var threads = Enumerable.Range(0, workers).Select(_ =>
        {
            var t = new Thread(() =>
            {
                // the references show numbers of charts the way of the computer they were made on
                CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("pl-PL");
                while (jobs.TryDequeue(out var job))
                    Draw(job.File, job.From, job.To);
                Dispatcher.FromThread(Thread.CurrentThread)?.InvokeShutdown();
            }) { IsBackground = true, Priority = ThreadPriority.BelowNormal };
            t.SetApartmentState(ApartmentState.STA);
            t.Start();
            return t;
        }).ToList();
        foreach (var t in threads) t.Join();

        var html = new StringBuilder("<!DOCTYPE html><meta charset=\"utf-8\"><title>Slides</title><style>body{font:14px Segoe UI,sans-serif;margin:24px;background:#fff;color:#222}img{max-width:100%;border:1px solid #ccc}td{padding:2px 14px 2px 0}</style><h1>PowerPoint, ours, differences</h1>");
        Console.WriteLine($"{"file",-34} {"slides",6} {"different",10} {"worst",18} {"mean",6} {"ms/slide",9}");
        foreach (var g in pages.GroupBy(static p => p.File).OrderBy(static g => g.Key, StringComparer.OrdinalIgnoreCase))
        {
            var list = g.OrderBy(static p => p.Slide).ToList();
            var compared = list.Where(static p => p.Difference is not null).ToList();
            var worst = compared.MaxBy(static p => p.Difference!.Share);
            Console.WriteLine($"{g.Key,-34} {list.Count,6} {(compared.Count == 0 ? "no ref" : $"{compared.Average(static p => p.Difference!.Share) * 100:0.00}%"),10} {(worst is null ? "" : $"{worst.Difference!.Share * 100:0.00}% on {worst.Slide}"),18} {(compared.Count == 0 ? 0 : compared.Average(static p => p.Difference!.Mean)),6:0.00} {list.Average(static p => p.Ms),9:0}");
            html.Append($"<h2>{g.Key}</h2><table>");
            foreach (var p in list)
            {
                if (p.Problem.Length > 0) Console.WriteLine($"    {p.Slide}: {p.Problem}");
                if (p.Difference is { } d)
                {
                    if (names.Count > 0) Console.WriteLine($"    {p.Slide,3}: {d.Share * 100,6:0.00}%  mean {d.Mean,5:0.00}  {d.Areas}");
                    html.Append($"<tr><td>{p.Slide}<td>{d.Share * 100:0.00}%<td>{d.Areas}");
                }
            }
            html.Append($"</table><img src=\"{g.Key}.jpg\">");
            // long files in parts: one picture of all would take gigabytes
            foreach (var (part, k) in list.Chunk(40).Select(static (c, k) => (c, k))) Overview(Path.Combine(output, g.Key + (k == 0 ? "" : $"~{k + 1}") + ".jpg"), [.. part.Select(p => (p.Slide, strips[(g.Key, p.Slide)]))]);
        }
        File.WriteAllText(Path.Combine(output, "index.html"), html.ToString());
        var all = pages.Where(static p => p.Difference is not null).ToList();
        if (all.Count > 0) Console.WriteLine($"{all.Count} slides compared, {all.Average(static p => p.Difference!.Share) * 100:0.00}% of pixels differ on average; {clock.Elapsed.TotalSeconds:0} s, {Process.GetCurrentProcess().PeakWorkingSet64 / 1048576:0} MB at most");
        return 0;

        string? Option(string name) => Array.IndexOf(args, name) is >= 0 and var i && i + 1 < args.Length ? args[i + 1] : null;

        void Draw(string file, int from, int to)
        {
            var name = Path.GetFileNameWithoutExtension(file);
            using var package = OfficePackage.Open(File.ReadAllBytes(file));
            var presentation = PresentationReader.Read(package);
            // the legend words of waterfall charts, too, are those of the PowerPoint that made the references
            var renderer = new SlideRenderer(package, new TextLayouter(), new SceneLabels { Drawing = new DrawingLabels { Increase = "Zwiększenie", Decrease = "Zmniejszenie", Total = "Suma" } });
            for (var i = from; i <= to; i++)
            {
                var problem = "";
                var reference = Path.Combine(root, "ref", name, $"slide-{i}.png");
                var theirs = File.Exists(reference) ? Picture.Load(reference) : null;
                var (w, h) = presentation.SlideSize;
                int across = theirs?.Width ?? Across, down = theirs?.Height ?? (int)Math.Round((double)Across * h / w);
                var time = Stopwatch.StartNew();
                Picture ours;
                try
                {
                    var scene = renderer.Create(presentation, presentation.Slides[i - 1], new SceneOptions(SceneUse.Print) { PixelsPerPoint = across / (w / 12700.0), DecodeInPlace = true, Now = new DateTime(2026, 12, 23, 12, 0, 0) });
                    ours = Picture.Draw(across, down, dc =>
                    {
                        dc.DrawRectangle(Brushes.White, null, new Rect(0, 0, across, down));
                        dc.PushTransform(new ScaleTransform(across / scene.Width, down / scene.Height));
                        if (noText)
                        {
                            scene.Backdrop.Draw(dc);
                            foreach (var s in scene.Shapes)
                            {
                                dc.PushTransform(new MatrixTransform(s.ToPage));
                                s.DrawWithoutText(dc);
                                dc.Pop();
                            }
                        }
                        else scene.Draw(dc);
                        dc.Pop();
                    });
                }
                catch (Exception e)
                {
                    problem = e.ToString();
                    ours = Picture.Draw(across, down, static _ => { });
                }
                var ms = time.Elapsed.TotalMilliseconds;
                var difference = theirs is null ? null : ours.Compare(theirs, tolerance);
                var shown = difference?.Show(theirs!);
                if (full)
                {
                    ours.Save(Path.Combine(output, $"{name}-{i}.png"));
                    shown?.Save(Path.Combine(output, $"{name}-{i}-diff.png"));
                }
                // bitmaps lie outside of what the collector counts: they pile up unless it is told
                if ((i - from) % 4 == 3 || i == to)
                {
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                }
                strips[(name, i)] = (Small(theirs)?.Packed(), Small(ours)!.Packed(), Small(shown)?.Packed());
                pages.Add(new Page(name, i, ms, difference is { } d ? new Found(d.Share, d.Mean, string.Join(", ", d.Worst(3).Select(static b => $"({b.Box.X:0}, {b.Box.Y:0}) {b.Share * 100:0}%"))) : null, problem));
            }
        }
    }

    private const int Thumb = 960;

    private static Picture? Small(Picture? p)
    {
        if (p is null) return null;
        var h = Math.Max(p.Height * Thumb / p.Width, 1);
        return Picture.Draw(Thumb, h, dc =>
        {
            var g = new DrawingGroup();
            RenderOptions.SetBitmapScalingMode(g, BitmapScalingMode.Fant);
            g.Children.Add(new ImageDrawing(p.ToImage(), new Rect(0, 0, Thumb, h)));
            dc.DrawDrawing(g);
        });
    }

    /// <summary>All slides of a file under each other: PowerPoint's, ours, the differences.</summary>
    private static void Overview(string path, List<(int Slide, (byte[]? Theirs, byte[] Ours, byte[]? Difference) Pictures)> list)
    {
        const int gap = 8;
var h = Picture.Unpacked(list[0].Pictures.Ours)!.Height;
        var w = Thumb * 3 + gap * 2;
        var all = new byte[w * (h + gap) * list.Count * 4];
        Array.Fill(all, (byte)90);
        for (var i = 0; i < list.Count; i++)
        {
            var (theirs, ours, difference) = list[i].Pictures;
            var k = 0;
            foreach (var p in new[] { theirs, ours, difference }.Select(Picture.Unpacked))
            {
                if (p is not null)
                    for (var y = 0; y < Math.Min(p.Height, h); y++) Array.Copy(p.Pixels, y * p.Width * 4, all, ((i * (h + gap) + y) * w + k * (Thumb + gap)) * 4, p.Width * 4);
                k++;
            }
        }
        new Picture(w, (h + gap) * list.Count, all).Save(path, 88);
    }
}
