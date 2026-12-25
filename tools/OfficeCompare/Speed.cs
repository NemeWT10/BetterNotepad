using System.Diagnostics;
using System.IO;
using BetterNotepad.Office.Package;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.Rendering;

namespace OfficeCompare;

/// <summary>
/// Measures one document after the other, each a few times (the best counts, other programs run too): reading, the first page, all
/// pages, a pass with everything kept, typing a letter in the middle and near the start, a new paragraph, drawing a page, memory.
/// </summary>
internal static class Speed
{
    public static int Run(string root, List<string> names)
    {
        var files = Directory.EnumerateFiles(Path.Combine(root, "docx"), "*.docx").Where(f => names.Count == 0 || names.Exists(n => f.Contains(n, StringComparison.OrdinalIgnoreCase))).Order().ToArray();
        Console.WriteLine($"{"milliseconds",-26} {"pages",5} {"read",7} {"first",7} {"all",7} | {"again",7} {"type mid",8} {"type top",8} {"new para",8} | {"draw",6} | {"MB text",8} {"kept",5}");
        foreach (var f in files) One(f);
        return 0;
    }

    /// <summary>One document in a process that has done nothing yet: what the first document of a session costs. Prints the times and the memory of the process.</summary>
    public static int Cold(string file)
    {
        var c = Stopwatch.StartNew();
        var package = OfficePackage.Open(file);
        var document = WordReader.Read(package);
        var read = c.Elapsed.TotalMilliseconds;
        c.Restart();
        var seen = 0.0;
        var layout = new LayoutEngine(package).Layout(document, null, _ => seen = seen == 0 ? c.Elapsed.TotalMilliseconds : seen);
        var all = c.Elapsed.TotalMilliseconds;
        if (seen == 0) seen = all;
        c.Restart();
        PageRenderer.Record(layout.Pages[0]);
        var draw = c.Elapsed.TotalMilliseconds;
        var managed = Settled() / 1048576.0;
        using var process = Process.GetCurrentProcess();
        Console.WriteLine($"{Path.GetFileNameWithoutExtension(file),-26} {layout.Pages.Count,5} {read,7:0} {seen,7:0} {all,7:0} {draw,6:0} | {managed,8:0.0} {process.PrivateMemorySize64 / 1048576.0,8:0}");
        GC.KeepAlive(layout);
        GC.KeepAlive(package);
        return 0;
    }

    /// <summary>Starts a new process for every document, one after the other; the middle one of five runs counts.</summary>
    public static int ColdAll(string root, List<string> names)
    {
        Console.WriteLine($"{"fresh process, ms",-26} {"pages",5} {"read",7} {"first",7} {"all",7} {"draw",6} | {"managed",8} {"private",8} MB");
        foreach (var f in Directory.EnumerateFiles(Path.Combine(root, "docx"), "*.docx").Where(f => names.Count == 0 || names.Exists(n => f.Contains(n, StringComparison.OrdinalIgnoreCase))).Order())
        {
            var runs = new List<string>();
            for (var i = 0; i < 5; i++)
            {
                using var p = Process.Start(new ProcessStartInfo(Environment.ProcessPath!, [root, "--cold-one", f]) { RedirectStandardOutput = true })!;
                runs.Add(p.StandardOutput.ReadToEnd().TrimEnd());
                p.WaitForExit();
            }
            Console.WriteLine(runs.OrderBy(r => double.Parse(r[26..].Split(' ', StringSplitOptions.RemoveEmptyEntries)[2])).ElementAt(2));
        }
        return 0;
    }

    private static void One(string file)
    {
        double read = double.MaxValue, first = double.MaxValue, all = double.MaxValue, again = double.MaxValue, middle = double.MaxValue, top = double.MaxValue, split = double.MaxValue, draw = double.MaxValue;
        var pages = 0;
        double memory = 0;
        var kept = 0;
        for (var round = 0; round < 8; round++)
        {
            var c = Stopwatch.StartNew();
            using var package = OfficePackage.Open(file);
            var document = WordReader.Read(package);
            Best(ref read, c);

            var before = round == 7 ? Settled() : 0;
            var engine = new LayoutEngine(package);
            c.Restart();
            var seen = double.MaxValue;
            var layout = engine.Layout(document, null, _ => seen = Math.Min(seen, c.Elapsed.TotalMilliseconds));
            first = Math.Min(first, Math.Min(seen, c.Elapsed.TotalMilliseconds));
            Best(ref all, c);
            pages = layout.Pages.Count;
            if (round == 7) memory = (Settled() - before) / 1048576.0;

            c.Restart();
            engine.Layout(document, layout);
            Best(ref again, c);

            var blocks = document.Body.Blocks;
            var mid = Enumerable.Range(blocks.Length / 2, blocks.Length - blocks.Length / 2).FirstOrDefault(i => blocks[i] is Paragraph { Text.Length: > 20 }, -1);
            var low = Enumerable.Range(0, blocks.Length).FirstOrDefault(i => blocks[i] is Paragraph { Text.Length: > 20 }, -1);
            if (mid >= 0)
            {
                var typed = Typed(document, mid, "x");
                c.Restart();
                var next = engine.Layout(typed, layout);
                Best(ref middle, c);
                kept = next.Pages.Count(p => layout.Pages.Any(q => ReferenceEquals(q.Picture, p.Picture)));

                var more = document with { Body = With(document.Body, [.. blocks[..mid], blocks[mid], new Paragraph { Text = "", Runs = [], Props = ((Paragraph)blocks[mid]).Props }, .. blocks[(mid + 1)..]]) };
                c.Restart();
                engine.Layout(more, layout);
                Best(ref split, c);
            }
            if (low >= 0)
            {
                var typed = Typed(document, low, "y");
                c.Restart();
                engine.Layout(typed, layout);
                Best(ref top, c);
            }
            c.Restart();
            foreach (var p in layout.Pages) PageRenderer.Record(p);
            draw = Math.Min(draw, c.Elapsed.TotalMilliseconds / pages);
        }
        Console.WriteLine($"{Path.GetFileNameWithoutExtension(file),-26} {pages,5} {read,7:0.0} {first,7:0.0} {all,7:0.0} | {again,7:0.0} {Shown(middle),8} {Shown(top),8} {Shown(split),8} | {draw,6:0.00} | {memory,8:0.0} {kept,5}");

        static string Shown(double v) => v == double.MaxValue ? "-" : v.ToString("0.0");
    }

    private static void Best(ref double best, Stopwatch c) => best = Math.Min(best, c.Elapsed.TotalMilliseconds);

    private static long Settled()
    {
        for (var i = 0; i < 3; i++)
        {
            GC.Collect(2, GCCollectionMode.Forced, true, true);
            GC.WaitForPendingFinalizers();
        }
        return GC.GetTotalMemory(true);
    }

    private static Story With(Story s, Block[] blocks) => new() { Id = s.Id, Part = s.Part, Blocks = [.. blocks], Attributes = s.Attributes, Source = s.Source, NoteType = s.NoteType };

    /// <summary>The document with a letter typed into a paragraph after its tenth character.</summary>
    private static WordDocument Typed(WordDocument d, int block, string letter)
    {
        var p = (Paragraph)d.Body.Blocks[block];
        const int at = 10;
        var changed = new Paragraph
        {
            Text = p.Text.Insert(at, letter), Runs = [.. p.Runs.Select(r => r.End > at ? new RunSpan(r.End + 1, r.Props) : r)], Objects = [.. p.Objects.Select(o => o.Offset >= at ? new ObjectAt(o.Offset + 1, o.Object) : o)],
            Marks = [.. p.Marks.Select(m => m.Offset > at ? new MarkAt(m.Offset + 1, m.Mark) : m)], Props = p.Props, MarkProps = p.MarkProps, Section = p.Section,
        };
        return d with { Body = With(d.Body, [.. d.Body.Blocks.SetItem(block, changed)]) };
    }
}
