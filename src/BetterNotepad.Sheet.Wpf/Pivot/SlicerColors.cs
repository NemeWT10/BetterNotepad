using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Sheet.Wpf.Pivoting;

/// <summary>A button in one of its states.</summary>
internal readonly record struct ButtonColors(Rgba Fill, Rgba Line, Rgba Text);

/// <summary>
/// The built-in styles of slicers and timelines ("SlicerStyleLight1"…, "TimeSlicerStyleDark3"…) in the colors of the workbook's theme.
/// A style of the file's own is shown as the first light one.
/// </summary>
internal sealed record SlicerColors(Rgba Ground, Rgba? Frame, Rgba? Head, Rgba HeadText, Rgba? HeadLine, ButtonColors On, ButtonColors OnEmpty, ButtonColors Off, ButtonColors OffEmpty, Rgba Accent)
{
    public static readonly string[] SlicerNames = [.. Enumerable.Range(1, 6).Select(static i => "SlicerStyleLight" + i), .. Enumerable.Range(1, 2).Select(static i => "SlicerStyleOther" + i), .. Enumerable.Range(1, 6).Select(static i => "SlicerStyleDark" + i)];

    public static readonly string[] TimelineNames = [.. Enumerable.Range(1, 6).Select(static i => "TimeSlicerStyleLight" + i), .. Enumerable.Range(1, 6).Select(static i => "TimeSlicerStyleDark" + i)];

    public static SlicerColors Of(string? name, Palette p)
    {
        var kind = "Light";
        var number = 1;
        if (name is not null)
            foreach (var k in new[] { "Light", "Dark", "Other" })
                if (name.IndexOf("SlicerStyle" + k, StringComparison.OrdinalIgnoreCase) is >= 0 and var at && int.TryParse(name.AsSpan(at + 11 + k.Length), out var n) && n is >= 1 and <= 6) (kind, number) = (k, n);
        Rgba white = p.Theme.Color("lt1") ?? Rgba.White, black = p.Theme.Color("dk1") ?? Rgba.Black;
        var accent = kind == "Other" ? ColorMath.ExcelTint(black, 0.5) : p.Theme.Color("accent" + number) ?? black;
        Rgba T(double tint) => ColorMath.ExcelTint(accent, tint);
        Rgba gray = new(0xFFCCCCCC), faint = new(0xFF959595), pale = new(0xFFDFDFDF);
        if (kind == "Dark")
            return new SlicerColors(white, accent, accent, white, null, new(accent, T(-0.25), white), new(T(0.6), T(0.4), new(0xFF666666)), new(T(0.8), T(0.6), black), new(T(0.9), T(0.8), faint), accent);
        return kind == "Other" && number == 2
            ? new SlicerColors(white, null, null, black, null, new(T(0.4), T(0), white), new(T(0.75), T(0.6), faint), new(white, gray, black), new(white, pale, faint), accent)
            : new SlicerColors(white, T(0.4), null, black, T(0.4), new(T(0.6), T(0.4), black), new(T(0.8), T(0.6), faint), new(white, gray, black), new(white, pale, faint), accent);
    }
}
