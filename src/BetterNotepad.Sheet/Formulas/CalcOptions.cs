namespace BetterNotepad.Sheet.Formulas;

/// <summary>What calculation takes from the user's settings and from outside.</summary>
public sealed class CalcOptions
{
    /// <summary>Used where text becomes a number ("1,5") and a number becomes text.</summary>
    public char DecimalSeparator { get; init; } = '.';

    /// <summary>Booleans that become text read PRAWDA / FAŁSZ, amounts of DOLLAR are in złoty, "rrrr" is a year in TEXT.</summary>
    public bool Polish { get; init; }

    /// <summary>Thousands are set apart by a plain space, so that TEXT(1234567,"0 ") counts thousands: "1235".</summary>
    public bool SpaceGroups { get; init; }

    /// <summary>The Windows code page CHAR and CODE count in: 1252 (Western) or 1250 (Central European).</summary>
    public int AnsiCodePage { get; init; } = 1252;

    /// <summary>The time NOW and TODAY give.</summary>
    public Func<DateTime> Clock { get; init; } = () => DateTime.Now;

    public Random Random { get; init; } = new();

    /// <summary>The workbook's file name, for CELL("filename").</summary>
    public string FileName { get; init; } = "";
}
