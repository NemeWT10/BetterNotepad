using System.Diagnostics;
using System.Text;
using SlidesCorpus.Check;
using SlidesCorpus.Decks;
using SlidesCorpus.Xml;

namespace SlidesCorpus;

/// <summary>Writes the presentations, their index, and checks what it wrote.</summary>
public static class Program
{
    /// <summary>A folder for passing files, inside the output.</summary>
    public static string Scratch { get; private set; } = "";

    [STAThread]
    public static int Main(string[] args)
    {
        Console.OutputEncoding = Encoding.UTF8;
        if (args is ["check", var what]) return CheckAll(Directory.Exists(what) ? Directory.EnumerateFiles(what, "*.p*", SearchOption.AllDirectories).Where(IsDeck) : [what]);
        if (args.Length == 0) { Console.WriteLine("SlidesCorpus <output folder> [filter] | check <file or folder>"); return 2; }
        var root = Path.GetFullPath(args[0]);
        var filter = args.Length > 1 ? args[1] : "";
        Scratch = root;
        var written = new List<string>();
        if (filter == "more") { Write(Corpus.More, root, "", written); return CheckAll(written); }
        var full = Write(Corpus.Full, Path.Combine(root, "pptx"), filter, written);
        var micro = Write(Corpus.Micro, Path.Combine(root, "micro"), filter, written);
        // The index is written only from a complete run.
        if (filter.Length == 0) File.WriteAllText(Path.Combine(root, "INDEX.md"), IndexFile.Write(full, micro));
        return CheckAll(written);
    }

    private static bool IsDeck(string file) => Path.GetExtension(file) is ".pptx" or ".pptm" or ".potx" or ".ppsx" && !Path.GetFileName(file).StartsWith('~');

    private static List<Deck> Write(List<(string Name, Func<string, Deck> Make)> decks, string folder, string filter, List<string> written)
    {
        var made = new List<Deck>();
        foreach (var (name, make) in decks)
        {
            if (filter.Length > 0 && !name.Contains(filter, StringComparison.OrdinalIgnoreCase)) continue;
            Directory.CreateDirectory(folder);
            var watch = Stopwatch.StartNew();
            var deck = make(name);
            var bytes = deck.Build();
            var path = Path.Combine(folder, $"{name}.{deck.Kind}");
            // An unchanged file keeps its date, so that its references stay valid.
            if (!File.Exists(path) || !File.ReadAllBytes(path).AsSpan().SequenceEqual(bytes)) File.WriteAllBytes(path, bytes);
            written.Add(path);
            made.Add(deck);
            Console.WriteLine($"{name}.{deck.Kind}: {deck.Slides.Count} slides, {bytes.Length / 1024.0:N0} KB, {watch.ElapsedMilliseconds} ms");
        }
        return made;
    }

    private static int CheckAll(IEnumerable<string> files)
    {
        int count = 0, bad = 0;
        foreach (var file in files)
        {
            count++;
            var problems = Checker.Check(file);
            if (problems.Count == 0) continue;
            bad++;
            Console.WriteLine($"{Path.GetFileName(file)}: {problems.Count} problems");
            foreach (var p in problems.Take(40)) Console.WriteLine("  " + p);
        }
        Console.WriteLine($"Checked {count} files, {bad} with problems.");
        return bad == 0 ? 0 : 1;
    }
}
