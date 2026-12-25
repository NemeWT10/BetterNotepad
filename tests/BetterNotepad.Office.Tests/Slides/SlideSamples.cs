using System.Runtime.CompilerServices;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>Presentations the tests work on: a corpus when there is one on this computer (BN_SLIDES_CORPUS or artifacts\slides-corpus above), and small ones made here.</summary>
internal static class SlideSamples
{
    public static IEnumerable<string> CorpusFiles()
    {
        var folder = Environment.GetEnvironmentVariable("BN_SLIDES_CORPUS");
        if (folder is null)
            for (var d = new DirectoryInfo(AppContext.BaseDirectory); d is not null && folder is null; d = d.Parent)
                if (Directory.Exists(Path.Combine(d.FullName, "artifacts", "slides-corpus", "pptx"))) folder = Path.Combine(d.FullName, "artifacts", "slides-corpus", "pptx");
        if (folder is null || !Directory.Exists(folder)) yield break;
        foreach (var f in Directory.EnumerateFiles(folder).Where(static f => Path.GetExtension(f).ToLowerInvariant() is ".pptx" or ".pptm" or ".potx" or ".ppsx").Order(StringComparer.OrdinalIgnoreCase)) yield return f;
    }

    /// <summary>File names for a theory; one empty name when there is no corpus, so that the test is not reported as missing.</summary>
    public static TheoryData<string> Corpus()
    {
        var data = new TheoryData<string>();
        foreach (var f in CorpusFiles()) data.Add(f);
        if (data.Count == 0) data.Add("");
        return data;
    }

    public static (OfficePackage Package, Presentation Presentation) Open(string path)
    {
        var package = OfficePackage.Open(File.ReadAllBytes(path));
        return (package, PresentationReader.Read(package));
    }

    public static (OfficePackage Package, Presentation Presentation) Open(byte[] bytes)
    {
        var package = OfficePackage.Open(bytes);
        return (package, PresentationReader.Read(package));
    }
}

/// <summary>Puts what a test wrote where another program can open it: only when BN_SLIDES_OUT names a folder.</summary>
internal static class Handout
{
    public static void Give(string name, byte[] file)
    {
        if (Environment.GetEnvironmentVariable("BN_SLIDES_OUT") is not { Length: > 0 } folder) return;
        Directory.CreateDirectory(folder);
        using var package = OfficePackage.Open(file);
        var type = package.ContentTypeOf(package.MainPart);
        // the name has to match what the file says it is
        var extension = new[] { ".pptx", ".pptm", ".potx", ".potm", ".ppsx", ".ppsm" }.First(e => BetterNotepad.Slides.Writing.ContentTypes.Of(BetterNotepad.Slides.Writing.PresentationWriter.FormatOf(e)!.Value) == type);
        File.WriteAllBytes(Path.Combine(folder, name + extension), file);
    }
}
