using System.Collections.Concurrent;
using System.IO;
using System.Windows;
using System.Windows.Media;
using Microsoft.Win32;

namespace BetterNotepad.Office.Wpf.Fonts;

/// <summary>
/// Finds the font a document names: installed, downloaded by Office on demand (Aptos and other "cloud fonts"), or the closest
/// stand-in. Loaded faces are shared by all documents and kept; <see cref="Trim"/> drops them when no Office tab is open.
/// </summary>
public static class FontLibrary
{
    private static readonly ConcurrentDictionary<(string Family, bool Bold, bool Italic), FontFace> Faces = new();
    private static readonly ConcurrentDictionary<(int Block, bool Bold, bool Italic, int Code), FontFace?> Fallbacks = new();

    /// <summary>Stand-ins for families that are often missing, the closest in width first.</summary>
    private static readonly Dictionary<string, string[]> Substitutes = new(StringComparer.OrdinalIgnoreCase)
    {
        ["Aptos"] = ["Segoe UI", "Calibri"], ["Aptos Display"] = ["Segoe UI", "Calibri"], ["Aptos Narrow"] = ["Calibri", "Arial Narrow"], ["Aptos Light"] = ["Segoe UI Light", "Calibri Light"],
        ["Aptos Mono"] = ["Consolas"], ["Aptos Serif"] = ["Cambria", "Times New Roman"], ["Aptos SemiBold"] = ["Segoe UI Semibold"], ["Aptos ExtraBold"] = ["Segoe UI Black"],
        ["Helvetica"] = ["Arial"], ["Helvetica Neue"] = ["Arial"], ["Liberation Sans"] = ["Arial"], ["Arimo"] = ["Arial"], ["Nimbus Sans"] = ["Arial"], ["DejaVu Sans"] = ["Verdana"],
        ["Times"] = ["Times New Roman"], ["Liberation Serif"] = ["Times New Roman"], ["Tinos"] = ["Times New Roman"], ["Nimbus Roman"] = ["Times New Roman"], ["Times CE"] = ["Times New Roman"],
        ["Times New Roman CE"] = ["Times New Roman"], ["Arial CE"] = ["Arial"], ["CMU Serif"] = ["Cambria"], ["Latin Modern Roman"] = ["Cambria"], ["DejaVu Serif"] = ["Georgia"],
        ["Courier"] = ["Courier New"], ["Liberation Mono"] = ["Courier New"], ["Cousine"] = ["Courier New"], ["DejaVu Sans Mono"] = ["Consolas"], ["Menlo"] = ["Consolas"], ["Monaco"] = ["Consolas"],
        ["Carlito"] = ["Calibri"], ["Caladea"] = ["Cambria"], ["Open Sans"] = ["Segoe UI"], ["Roboto"] = ["Segoe UI", "Arial"], ["Lato"] = ["Calibri"], ["Inter"] = ["Segoe UI"], ["San Francisco"] = ["Segoe UI"],
        ["Garamond"] = ["Times New Roman"], ["Book Antiqua"] = ["Palatino Linotype"], ["Palatino"] = ["Palatino Linotype"], ["Bookman Old Style"] = ["Georgia"], ["Century"] = ["Georgia", "Times New Roman"],
        ["Century Schoolbook"] = ["Georgia"], ["Century Gothic"] = ["Segoe UI"], ["Geneva"] = ["Verdana"], ["OpenSymbol"] = ["Segoe UI Symbol"], ["StarSymbol"] = ["Segoe UI Symbol"],
        ["Tms Rmn"] = ["Times New Roman"], ["Helv"] = ["Arial"], ["MS Sans Serif"] = ["Microsoft Sans Serif"], ["Arial Narrow"] = ["Arial"],
    };

    /// <summary>Fonts tried for characters the document's font does not have.</summary>
    private static readonly string[] FallbackFamilies =
    [
        "Segoe UI", "Segoe UI Symbol", "Cambria Math", "Segoe UI Emoji", "Yu Gothic", "MS Gothic", "Microsoft YaHei", "SimSun", "Malgun Gothic", "Microsoft JhengHei", "Nirmala UI", "Leelawadee UI",
        "Ebrima", "Gadugi", "Segoe UI Historic", "Arial Unicode MS",
    ];

    public static FontFace Get(string family, bool bold = false, bool italic = false) =>
        Faces.TryGetValue((family, bold, italic), out var f) ? f : Faces.GetOrAdd((family, bold, italic), static k => Load(k.Family, k.Bold, k.Italic));

    /// <summary>The same, but a family that is neither on this computer nor among the known stand-ins becomes another one: programs differ in what they take then.</summary>
    public static FontFace Get(string family, bool bold, bool italic, string unknown)
    {
        var face = Get(family, bold, italic);
        return face.IsSubstitute && !Substitutes.ContainsKey(family.Split(',')[0].Trim()) && !IsMono(family) && Get(unknown, bold, italic) is { IsSubstitute: false } other ? other : face;
    }

    private static bool IsMono(string family) => family.Contains("Mono", StringComparison.OrdinalIgnoreCase) || family.Contains("Code", StringComparison.OrdinalIgnoreCase);

    /// <summary>The face to draw a character with: the given one, or the first fallback that has the glyph (the given one again when nobody has).</summary>
    public static FontFace For(FontFace face, int codePoint)
    {
        if (codePoint < 0x20 || face.GlyphOf(codePoint) != 0) return face;
        bool bold = face.SimulateBold || face.Glyphs.Weight.ToOpenTypeWeight() >= 600, italic = face.SimulateItalic || face.Glyphs.Style != FontStyles.Normal;
        return Fallbacks.GetOrAdd((0, bold, italic, codePoint), static k =>
        {
            foreach (var name in FallbackFamilies)
            {
                var f = Get(name, k.Bold, k.Italic);
                if (!f.IsSubstitute && f.GlyphOf(k.Code) != 0) return f;
            }
            return null;
        }) ?? face;
    }

    /// <summary>Whether a family is on this computer (installed or downloaded by Office).</summary>
    public static bool Has(string family) => !Get(family).IsSubstitute;

    /// <summary>Forgets every loaded face (the last Office tab was closed).</summary>
    public static void Trim()
    {
        Faces.Clear();
        Fallbacks.Clear();
    }

    private static FontFace Load(string family, bool bold, bool italic)
    {
        if (Installed(family, bold, italic) is { } own) return new FontFace(own, family, bold, italic, false);
        if (Downloaded(family, bold, italic) is { } cloud) return new FontFace(cloud, family, bold, italic, false);
        // "Arial CE", "Times New Roman,Bold" and other decorated names
        var plain = family.Split(',')[0].Trim();
        if (plain != family && Installed(plain, bold, italic) is { } p) return new FontFace(p, family, bold, italic, false);
        if (Listed(plain, bold, italic) is { } hidden) return new FontFace(hidden, family, bold, italic, false);
        foreach (var s in Substitutes.GetValueOrDefault(plain) ?? [])
            if (Installed(s, bold, italic) is { } g) return new FontFace(g, family, bold, italic, true);
        foreach (var s in new[] { IsMono(plain) ? "Consolas" : "Times New Roman", "Arial", "Segoe UI" })
            if (Installed(s, bold, italic) is { } g) return new FontFace(g, family, bold, italic, true);
        throw new InvalidOperationException("No usable font on this computer.");
    }

    private static GlyphTypeface? Installed(string family, bool bold, bool italic)
    {
        if (family.Length == 0) return null;
        try
        {
            var ff = new FontFamily(family);
            var t = new Typeface(ff, italic ? FontStyles.Italic : FontStyles.Normal, bold ? FontWeights.Bold : FontWeights.Normal, FontStretches.Normal);
            if (!t.TryGetGlyphTypeface(out var g)) return null;
            // an unknown name silently gives the default font: the family's names tell
            return Names(g).Any(n => string.Equals(n, family, StringComparison.OrdinalIgnoreCase)) || ff.FamilyNames.Values.Any(n => string.Equals(n, family, StringComparison.OrdinalIgnoreCase)) ? g : null;
        }
        catch (Exception ex) when (ex is ArgumentException or IOException or UnauthorizedAccessException or NotSupportedException or InvalidOperationException or System.Runtime.InteropServices.COMException)
        {
            return null; // a damaged font file
        }
    }

    /// <summary>What Windows lists as installed, by full name: "Eras Light ITC" → its file, for a face in a collection with its number.</summary>
    private static readonly Lazy<Dictionary<string, string>> List = new(static () =>
    {
        var list = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var folder = Environment.GetFolderPath(Environment.SpecialFolder.Fonts);
        foreach (var root in new[] { Registry.LocalMachine, Registry.CurrentUser })
        {
            try
            {
                using var key = root.OpenSubKey(@"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts");
                foreach (var name in key?.GetValueNames() ?? [])
                {
                    if (key!.GetValue(name) is not string file || !name.EndsWith(')') || Path.GetExtension(file).ToLowerInvariant() is not (".ttf" or ".otf" or ".ttc")) continue;
                    var faces = name[..name.LastIndexOf('(')].Split('&', StringSplitOptions.TrimEntries);
                    for (var i = 0; i < faces.Length; i++) list.TryAdd(faces[i], Path.Combine(folder, file) + (faces.Length > 1 ? "#" + i : ""));
                }
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.Security.SecurityException or ArgumentException)
            {
                // without the list these few families stay unknown
            }
        }
        return list;
    });

    /// <summary>Families WPF files under another name ("Eras Light ITC" is a weight of "Eras ITC" to it), so that asking for them finds nothing.</summary>
    private static GlyphTypeface? Listed(string family, bool bold, bool italic)
    {
        var style = (bold, italic) switch { (true, true) => " Bold Italic", (true, false) => " Bold", (false, true) => " Italic", _ => "" };
        foreach (var name in style.Length > 0 ? new[] { family + style, family } : [family])
        {
            if (!List.Value.TryGetValue(name, out var file)) continue;
            try
            {
                var at = file.LastIndexOf('#');
                var g = new GlyphTypeface(new Uri(at > 0 ? new Uri(file[..at]).AbsoluteUri + file[at..] : new Uri(file).AbsoluteUri));
                if (Names(g).Any(n => string.Equals(n, family, StringComparison.OrdinalIgnoreCase) || string.Equals(n, name, StringComparison.OrdinalIgnoreCase))) return g;
            }
            catch (Exception ex) when (ex is ArgumentException or IOException or UnauthorizedAccessException or NotSupportedException or FormatException or InvalidOperationException or System.Runtime.InteropServices.COMException)
            {
                // gone or damaged
            }
        }
        return null;
    }

    /// <summary>"Calibri", "Calibri Light", "Arial Narrow": by family, by the old four-style family, and family + style name.</summary>
    private static IEnumerable<string> Names(GlyphTypeface g)
    {
        foreach (var n in g.Win32FamilyNames.Values) yield return n;
        foreach (var n in g.FamilyNames.Values) yield return n;
        foreach (var n in g.FamilyNames.Values)
            foreach (var s in g.FaceNames.Values) yield return n + " " + s;
    }

    private static readonly string CloudDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), @"Microsoft\FontCache\4\CloudFonts");

    /// <summary>Names of the fonts Office downloaded for this user; for font lists. Only folder names are read.</summary>
    public static IEnumerable<string> DownloadedNames() => NamesIn(CloudDir);

    internal static IEnumerable<string> NamesIn(string folder)
    {
        try
        {
            return Directory.Exists(folder) ? [.. Directory.EnumerateDirectories(folder).Where(static d => Directory.EnumerateFiles(d, "*.ttf").Any()).Select(static d => Path.GetFileName(d)!)] : [];
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            return [];
        }
    }

    /// <summary>Fonts Office downloaded for this user (not installed in Windows): the default font of new documents, Aptos, is one.</summary>
    private static GlyphTypeface? Downloaded(string family, bool bold, bool italic)
    {
        if (family.AsSpan().IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 || family is "." or "..") return null;
        var dir = Path.Combine(CloudDir, family);
        if (!Directory.Exists(dir)) return null;
        GlyphTypeface? best = null;
        var bestScore = int.MaxValue;
        foreach (var file in Directory.EnumerateFiles(dir, "*.ttf"))
        {
            try
            {
                var g = new GlyphTypeface(new Uri(file));
                var score = Math.Abs(g.Weight.ToOpenTypeWeight() - (bold ? 700 : 400)) + (g.Style == FontStyles.Normal == italic ? 1000 : 0);
                if (score >= bestScore) continue;
                best = g;
                bestScore = score;
            }
            catch (Exception ex) when (ex is IOException or FileFormatException or UnauthorizedAccessException or NotSupportedException or ArgumentException)
            {
                // a download in progress or a damaged file
            }
        }
        return best;
    }
}
