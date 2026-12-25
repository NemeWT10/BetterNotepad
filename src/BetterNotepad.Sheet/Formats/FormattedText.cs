using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Sheet;

/// <summary>A gap as wide as a character ("_)" in a format): a space in the text at that place stands for it.</summary>
public readonly record struct FormatGap(int Index, char Width);

/// <summary>What a cell shows: the text, a color the format asks for, and what the text alone cannot say.</summary>
public readonly struct FormattedText(string text)
{
    public string Text { get; } = text;

    /// <summary>Color from the format ([Red]); null: the font's.</summary>
    public FormatColor Color { get; init; }

    /// <summary>Where to repeat <see cref="FillChar"/> until the cell is full ("* " in accounting formats); -1 = nowhere. The text does not hold the character.</summary>
    public int FillAt { get; init; } = -1;
    public char FillChar { get; init; }

    /// <summary>Spaces that are as wide as another character; null = none.</summary>
    public FormatGap[]? Gaps { get; init; }

    /// <summary>A date that cannot be shown (negative, too large): the cell is filled with #.</summary>
    public bool Overflow { get; init; }

    public override string ToString() => Text;
}

/// <summary>A color named in a format: one of the eight basic ones or [Color n] of the palette.</summary>
public readonly record struct FormatColor(byte Kind, int Value)
{
    public bool IsSet => Kind != 0;

    internal static FormatColor Rgb(int rgb) => new(1, rgb);
    internal static FormatColor Index(int n) => new(2, n);

    public Rgba? Resolve(Palette palette) => Kind switch { 1 => new Rgba((uint)Value | 0xFF000000), 2 => palette.FormatColor(Value), _ => null };
}
