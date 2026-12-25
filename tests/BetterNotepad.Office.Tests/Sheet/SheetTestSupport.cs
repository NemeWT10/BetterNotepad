using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Fonts;
using BetterNotepad.Sheet;

namespace BetterNotepad.Office.Tests.Sheet;

/// <summary>Finds the test workbooks (made with Excel, not in the repository) and gives small helpers to the sheet tests.</summary>
internal static class SheetCorpus
{
    /// <summary>BN_OFFICE_CORPUS, or artifacts\office-corpus / corpus in a folder above; null when there is none here.</summary>
    public static readonly string? Root = Find();

    private static string? Find()
    {
        if (Environment.GetEnvironmentVariable("BN_OFFICE_CORPUS") is { Length: > 0 } set) return Directory.Exists(set) ? set : null;
        for (var d = new DirectoryInfo(AppContext.BaseDirectory); d is not null; d = d.Parent)
            foreach (var name in new[] { "artifacts\\office-corpus", "corpus" })
                if (Directory.Exists(Path.Combine(d.FullName, name, "xlsx"))) return Path.Combine(d.FullName, name);
        return null;
    }

    public static IEnumerable<string> Files => Root is null ? [] : Directory.EnumerateFiles(Path.Combine(Root, "xlsx"), "*.xls?").Where(f => !Path.GetFileName(f).StartsWith('~')).OrderBy(f => f, StringComparer.Ordinal);

    public static string Output(string name)
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null && !File.Exists(Path.Combine(dir.FullName, "BetterNotepad.sln"))) dir = dir.Parent;
        var to = Path.Combine(dir?.FullName ?? AppContext.BaseDirectory, "tests", "output", "sheet");
        Directory.CreateDirectory(to);
        return Path.Combine(to, name);
    }

    public static Workbook Open(string path, SheetCulture? culture = null) => Open(OfficePackage.Open(path), culture);

    public static Workbook Open(OfficePackage package, SheetCulture? culture = null)
    {
        var w = Workbook.Open(package, culture ?? SheetCulture.Polish);
        w.DigitWidth = Digit(w.Styles.NormalFont);
        return w;
    }

    public static int Digit(CellFont f) => (int)Math.Round(FontLibrary.Get(f.Name, f.Bold, f.Italic).MaxDigitWidth * f.Size * 96 / 72);

    /// <summary>Width in pixels at 100 %.</summary>
    public static double Measure(string text, CellFont f)
    {
        var face = FontLibrary.Get(f.Name, f.Bold, f.Italic);
        double w = 0;
        foreach (var r in text.EnumerateRunes()) w += face.Advance(face.GlyphOf(r.Value));
        return w * f.Size * 96 / 72;
    }
}
