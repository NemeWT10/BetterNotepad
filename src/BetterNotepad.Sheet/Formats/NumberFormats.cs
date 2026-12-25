using System.Collections.Concurrent;

namespace BetterNotepad.Sheet;

/// <summary>The formats every workbook knows by number, and the cache of parsed codes.</summary>
public static class NumberFormats
{
    private static readonly Dictionary<int, string> English = new()
    {
        [0] = "General", [1] = "0", [2] = "0.00", [3] = "#,##0", [4] = "#,##0.00",
        [5] = "\"$\"#,##0_);\\(\"$\"#,##0\\)", [6] = "\"$\"#,##0_);[Red]\\(\"$\"#,##0\\)", [7] = "\"$\"#,##0.00_);\\(\"$\"#,##0.00\\)", [8] = "\"$\"#,##0.00_);[Red]\\(\"$\"#,##0.00\\)",
        [9] = "0%", [10] = "0.00%", [11] = "0.00E+00", [12] = "# ?/?", [13] = "# ??/??", [14] = "m/d/yyyy", [15] = "d-mmm-yy", [16] = "d-mmm", [17] = "mmm-yy",
        [18] = "h:mm AM/PM", [19] = "h:mm:ss AM/PM", [20] = "h:mm", [21] = "h:mm:ss", [22] = "m/d/yyyy h:mm",
        [37] = "#,##0_);\\(#,##0\\)", [38] = "#,##0_);[Red]\\(#,##0\\)", [39] = "#,##0.00_);\\(#,##0.00\\)", [40] = "#,##0.00_);[Red]\\(#,##0.00\\)",
        [41] = "_(* #,##0_);_(* \\(#,##0\\);_(* \"-\"_);_(@_)", [42] = "_(\"$\"* #,##0_);_(\"$\"* \\(#,##0\\);_(\"$\"* \"-\"_);_(@_)",
        [43] = "_(* #,##0.00_);_(* \\(#,##0.00\\);_(* \"-\"??_);_(@_)", [44] = "_(\"$\"* #,##0.00_);_(\"$\"* \\(#,##0.00\\);_(\"$\"* \"-\"??_);_(@_)",
        [45] = "mm:ss", [46] = "[h]:mm:ss", [47] = "mm:ss.0", [48] = "##0.0E+0", [49] = "@",
    };

    /// <summary>What Polish regional settings make of the formats with money and brackets.</summary>
    private static readonly Dictionary<int, string> Polish = new()
    {
        [5] = "#,##0\\ \"zł\";\\-#,##0\\ \"zł\"", [6] = "#,##0\\ \"zł\";[Red]\\-#,##0\\ \"zł\"", [7] = "#,##0.00\\ \"zł\";\\-#,##0.00\\ \"zł\"", [8] = "#,##0.00\\ \"zł\";[Red]\\-#,##0.00\\ \"zł\"",
        [37] = "#,##0;\\-#,##0", [38] = "#,##0;[Red]\\-#,##0", [39] = "#,##0.00;\\-#,##0.00", [40] = "#,##0.00;[Red]\\-#,##0.00",
        [41] = "_-* #,##0_-;\\-* #,##0_-;_-* \"-\"_-;_-@_-", [42] = "_-* #,##0\\ \"zł\"_-;\\-* #,##0\\ \"zł\"_-;_-* \"-\"\\ \"zł\"_-;_-@_-",
        [43] = "_-* #,##0.00_-;\\-* #,##0.00_-;_-* \"-\"??_-;_-@_-", [44] = "_-* #,##0.00\\ \"zł\"_-;\\-* #,##0.00\\ \"zł\"_-;_-* \"-\"??\\ \"zł\"_-;_-@_-",
    };

    private static readonly Dictionary<string, int> Ids = English.Where(p => !IsRegional(p.Key)).ToDictionary(p => p.Value, p => p.Key, StringComparer.Ordinal);

    private static readonly ConcurrentDictionary<string, NumberFormat> Parsed = new(StringComparer.Ordinal);

    /// <summary>True for built-in numbers whose look follows the region: their code is asked for when a cell is shown.</summary>
    public static bool IsRegional(int id) => id is >= 14 and <= 17 or >= 20 and <= 22 or >= 5 and <= 8 or >= 37 and <= 44 or >= 27 and <= 36 or >= 50 and <= 58;

    /// <summary>The number of the formats typing gives, by their English code; null for all others.</summary>
    internal static int? TypedId(string code) => English.FirstOrDefault(p => p.Key is >= 9 and <= 22 or >= 45 and <= 47 && p.Value == code) is { Key: > 0 } known ? known.Key : null;

    /// <summary>The code of a built-in number in a region; "General" for a number nobody defined.</summary>
    public static string BuiltIn(int id, SheetCulture culture) => id switch
    {
        14 => culture.ShortDate,
        >= 15 and <= 17 when !culture.Name.StartsWith("en", StringComparison.Ordinal) => English[id].Replace('-', '/'), // with the region's date separator
        20 => culture.ShortTime.Replace(" AM/PM", ""),
        21 => culture.ShortTime.StartsWith("hh", StringComparison.Ordinal) ? "hh:mm:ss" : "h:mm:ss",
        22 => culture.ShortDate + " " + culture.ShortTime.Replace(" AM/PM", ""),
        _ when culture.Currency == "zł" && Polish.TryGetValue(id, out var p) => p,
        >= 5 and <= 8 or 42 or 44 when culture.Currency != "$" => Money(English[id], culture),
        >= 27 and <= 36 or >= 50 and <= 58 => culture.ShortDate, // East Asian dates
        _ => English.TryGetValue(id, out var e) ? e : "General",
    };

    private static string Money(string code, SheetCulture c) => code.Replace("\"$\"", '"' + c.Currency + '"');

    /// <summary>The number of a code that means the same everywhere, null when it needs its own entry in the file.</summary>
    /// <summary>Money formats have their numbers, but a file has to say the code with them: without it they show the money of whoever opens it.</summary>
    internal static bool IsMoney(int id) => id is >= 5 and <= 8 or >= 41 and <= 44;

    /// <summary>The number of a money format by its code in some region this program writes.</summary>
    internal static int? MoneyId(string code)
    {
        foreach (var id in (ReadOnlySpan<int>)[5, 6, 7, 8, 41, 42, 43, 44])
            if (English[id] == code || Polish[id] == code) return id;
        return null;
    }

    public static int? BuiltInId(string code) => Ids.TryGetValue(code, out var id) ? id : null;

    /// <summary>The parsed code (cached). A code that makes no sense shows numbers as General.</summary>
    public static NumberFormat Get(string code) => Parsed.GetOrAdd(code, static c => new NumberFormat(c));
}
