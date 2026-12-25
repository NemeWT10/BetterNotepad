using System.Globalization;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>Lengths, percentages, angles, colors and times as OpenDocument writes them.</summary>
public static class OdfUnits
{
    /// <summary>"1.5cm", "12pt", "0.5in", "3mm", "2pc", "10px" in points; null for a percentage, a number without a unit or nonsense.</summary>
    public static double? Points(string? s)
    {
        if (s is null) return null;
        var t = s.AsSpan().Trim();
        var n = t.Length;
        while (n > 0 && (char.IsAsciiLetter(t[n - 1]) || t[n - 1] == '%')) n--;
        // "1e" can only be the start of an exponent, which nobody writes
        if (n == 0 || !double.TryParse(t[..n], NumberStyles.Float, CultureInfo.InvariantCulture, out var v)) return null;
        var points = t[n..] switch
        {
            "cm" => v * 72 / 2.54, "mm" => v * 7.2 / 2.54, "in" or "inch" => v * 72, "pt" => v, "pc" or "pi" => v * 12, "px" => v * 0.75, "twip" => v / 20, "" when v == 0 => 0, _ => double.NaN,
        };
        return double.IsFinite(points) && Math.Abs(points) < 1e7 ? points : null;
    }

    public static int? Twips(string? s) => Points(s) is { } p ? (int)Math.Round(p * 20) : null;

    public static long? Emu(string? s) => Points(s) is { } p ? (long)Math.Round(p * 12700) : null;

    /// <summary>"150%" → 1.5; null for anything else.</summary>
    public static double? Percent(string? s) => s?.Trim() is [.., '%'] t && double.TryParse(t.AsSpan(0, t.Length - 1), NumberStyles.Float, CultureInfo.InvariantCulture, out var v) && double.IsFinite(v) ? v / 100 : null;

    public static double? Number(string? s) => double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) && double.IsFinite(v) ? v : null;

    /// <summary>An angle in degrees, counterclockwise. A bare number means tenths of a degree in gradients and hatches of old files, degrees elsewhere.</summary>
    public static double? Degrees(string? s, bool tenths = false)
    {
        if (s is null) return null;
        s = s.Trim();
        foreach (var (unit, factor) in new[] { ("grad", 0.9), ("deg", 1.0), ("rad", 180 / Math.PI) })
            if (s.EndsWith(unit, StringComparison.Ordinal)) return Number(s[..^unit.Length]) * factor;
        return tenths ? Number(s) / 10 : Number(s);
    }

    /// <summary>"#ff8800"; null for "transparent", "auto" and nonsense.</summary>
    public static Rgba? Color(string? s) => s is ['#', ..] ? Rgba.Parse(s) : s switch
    {
        "black" => Rgba.Black, "white" => Rgba.White, "red" => Rgba.Parse("FF0000"), "green" => Rgba.Parse("008000"), "blue" => Rgba.Parse("0000FF"), "yellow" => Rgba.Parse("FFFF00"), "gray" => Rgba.Parse("808080"), _ => null,
    };

    /// <summary>"RRGGBB" for "#rrggbb".</summary>
    public static string? Hex(string? s) => Color(s)?.Hex;

    public static string Color(Rgba c) => "#" + c.Hex.ToLowerInvariant();

    /// <summary>ISO 8601 "PT1H2M3.5S" as OpenDocument stores times.</summary>
    public static TimeSpan? Duration(string? s)
    {
        if (string.IsNullOrEmpty(s)) return null;
        try
        {
            return System.Xml.XmlConvert.ToTimeSpan(s);
        }
        catch (Exception e) when (e is FormatException or OverflowException)
        {
            return null;
        }
    }

    public static DateTime? Date(string? s) => DateTime.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var d) ? d : null;

    // ───────────── writing ─────────────

    /// <summary>A number with up to four places, always with a point.</summary>
    public static string N(double v) => Math.Round(v, 4).ToString("0.####", CultureInfo.InvariantCulture) is var s && s == "-0" ? "0" : s;

    /// <summary>Points as "12.5pt".</summary>
    public static string Pt(double points) => N(points) + "pt";

    public static string TwipsToPt(double twips) => Pt(twips / 20);

    /// <summary>EMU as centimeters, the way drawings are written; fine enough to come back as the same number: what just fits on a page has to go on fitting.</summary>
    public static string EmuToCm(double emu) => Math.Round(emu / 360000, 6).ToString("0.######", CultureInfo.InvariantCulture) is var s && s == "-0" ? "0cm" : s + "cm";

    public static string Pct(double part) => N(part * 100) + "%";
}
