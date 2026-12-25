using System.Globalization;
using OfficeCorpus.RefTool;

// RefTool pages <file.pdf> <outDir> [--password p] [--max-images n] [--scale pixelsPerPoint]
// RefTool sanitize <file>...
// RefTool verify <file or folder>...
if (args.Length >= 3 && args[0] == "pages")
{
    string? Option(string name) { int i = Array.IndexOf(args, name); return i >= 0 && i + 1 < args.Length ? args[i + 1] : null; }
    double scale = double.Parse(Option("--scale") ?? (192.0 / 72.0).ToString(CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);
    return PdfPages.Run(args[1], args[2], scale, Option("--password"), int.Parse(Option("--max-images") ?? "200", CultureInfo.InvariantCulture));
}
if (args.Length >= 2 && args[0] == "sanitize")
{
    foreach (var file in args.Skip(1)) Sanitizer.Sanitize(file);
    return 0;
}
if (args.Length >= 2 && args[0] == "verify")
{
    var files = args.Skip(1).SelectMany(a => Directory.Exists(a) ? Directory.GetFiles(a, "*", SearchOption.AllDirectories) : [a]).ToList();
    var hits = files.SelectMany(Sanitizer.Check).Distinct().ToList();
    foreach (var hit in hits) Console.WriteLine(hit);
    Console.WriteLine($"checked {files.Count} files, {Sanitizer.PrivateStrings().Length} private strings, {hits.Count} hits");
    return hits.Count == 0 ? 0 : 2;
}
Console.Error.WriteLine("usage: RefTool pages <pdf> <outDir> | sanitize <file>... | verify <path>...");
return 1;
