using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Sheet;

public enum ColorKind : byte { None, Auto, Rgb, Theme, Indexed }

/// <summary>A color as Excel stores it: a fixed one, a place in the theme or in the old 56 color palette, with a tint (-1 darker … 1 lighter).</summary>
public readonly record struct SheetColor(ColorKind Kind, uint Value, double Tint = 0)
{
    public static readonly SheetColor None = default;
    public static readonly SheetColor Auto = new(ColorKind.Auto, 0);

    public bool IsSet => Kind != ColorKind.None;

    public static SheetColor Rgb(uint rgb) => new(ColorKind.Rgb, rgb | 0xFF000000);
    public static SheetColor Rgb(Rgba c) => new(ColorKind.Rgb, c.Value | 0xFF000000);
    public static SheetColor Theme(int index, double tint = 0) => new(ColorKind.Theme, (uint)index, tint);
    public static SheetColor Indexed(int index) => new(ColorKind.Indexed, (uint)index);
}

/// <summary>Turns <see cref="SheetColor"/> into real colors: the workbook's theme and its (maybe changed) color palette.</summary>
public sealed class Palette(Theme theme, IReadOnlyList<Rgba>? custom = null)
{
    private static readonly uint[] Standard =
    [
        0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF,
        0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF,
        0x800000, 0x008000, 0x000080, 0x808000, 0x800080, 0x008080, 0xC0C0C0, 0x808080,
        0x9999FF, 0x993366, 0xFFFFCC, 0xCCFFFF, 0x660066, 0xFF8080, 0x0066CC, 0xCCCCFF,
        0x000080, 0xFF00FF, 0xFFFF00, 0x00FFFF, 0x800080, 0x800000, 0x008080, 0x0000FF,
        0x00CCFF, 0xCCFFFF, 0xCCFFCC, 0xFFFF99, 0x99CCFF, 0xFF99CC, 0xCC99FF, 0xFFCC99,
        0x3366FF, 0x33CCCC, 0x99CC00, 0xFFCC00, 0xFF9900, 0xFF6600, 0x666699, 0x969696,
        0x003366, 0x339966, 0x003300, 0x333300, 0x993300, 0x993366, 0x333399, 0x333333,
    ];

    public Theme Theme { get; } = theme;

    /// <summary>The palette of the file when it has its own.</summary>
    public IReadOnlyList<Rgba>? Custom { get; } = custom;

    /// <summary>The color, null for none and automatic (text: window text, fill: no fill, line: black) — the caller knows what that means.</summary>
    public Rgba? Resolve(SheetColor c)
    {
        Rgba? rgb = c.Kind switch
        {
            ColorKind.Rgb => new Rgba(c.Value | 0xFF000000),
            ColorKind.Theme => Theme.ExcelColor((int)c.Value),
            ColorKind.Indexed => IndexedColor((int)c.Value),
            _ => null,
        };
        return rgb is { } v && c.Tint != 0 ? ColorMath.ExcelTint(v, c.Tint) : rgb;
    }

    /// <summary>[Color 1…56] of a number format: the palette starts at index 8.</summary>
    public Rgba? FormatColor(int n) => n is >= 1 and <= 56 ? IndexedColor(n + 7) : null;

    private Rgba? IndexedColor(int i) => i switch
    {
        64 => Rgba.Black, // window text
        65 => Rgba.White, // window background
        81 => Rgba.Black, // tooltip text
        < 0 => null,
        _ => Custom is not null && i < Custom.Count ? Custom[i] : i < Standard.Length ? new Rgba(Standard[i] | 0xFF000000) : null,
    };
}
