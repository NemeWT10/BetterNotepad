using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Sheet;

/// <summary>
/// A data bar inside a cell, in fractions of the cell's width: it goes from <see cref="From"/> to <see cref="To"/>; <see cref="Axis"/> =
/// place of the zero line, null = none to draw.
/// </summary>
public sealed record BarLook(double From, double To, double? Axis, Rgba Color, bool Gradient, Rgba? Border, Rgba? AxisColor, bool Negative);

/// <summary>How a cell looks after table style and conditional formats: complete, nothing left to combine.</summary>
public readonly record struct CellLook(CellStyle Style)
{
    /// <summary>Color of a color scale: covers the fill.</summary>
    public Rgba? Scale { get; init; }
    public BarLook? Bar { get; init; }
    public IconRef? Icon { get; init; }
    /// <summary>Only bar or icon is shown.</summary>
    public bool HideValue { get; init; }
    /// <summary>A conditional format gives another number format than the cell's.</summary>
    public string? NumberFormat { get; init; }
}

public sealed partial class Worksheet
{
    private Conditional.RuleEvaluator? _rules;
    private Conditional.TableLook? _tableLook;
    private readonly Lock _looks = new();

    /// <summary>The cell's format together with the style of its table or pivot table and conditional formats.</summary>
    public CellLook Look(int row, int column)
    {
        var style = Style(row, column);
        if (Tables.Count == 0 && Pivots.Count == 0 && Rules.Count == 0) return new CellLook(style);
        lock (_looks) return Look(style, row, column); // the print preview asks from a thread of its own, and both remember what they counted
    }

    private CellLook Look(CellStyle style, int row, int column)
    {
        if (Tables.Count > 0) style = (_tableLook ??= new Conditional.TableLook(this)).Over(style, row, column);
        if (Pivots.Count > 0) style = Conditional.PivotLook.Over(this, style, row, column);
        return Rules.Count == 0 ? new CellLook(style) : (_rules ??= new Conditional.RuleEvaluator(this)).Over(style, row, column);
    }

    /// <summary>Values or rows changed: averages, ranks and stripes are counted again when next needed.</summary>
    internal void ResetLook()
    {
        _rules = null;
        _tableLook = null;
    }
}

public sealed partial class Workbook
{
    /// <summary>Font, fill and lines as shown, a color scale's color as a solid fill.</summary>
    internal CellStyle Look(Worksheet s, int row, int column)
    {
        var look = s.Look(row, column);
        return look.Scale is { } c ? look.Style with { Fill = CellFill.Solid(SheetColor.Rgb(c)) } : look.Style;
    }

    internal IconRef? IconOf(Worksheet s, int row, int column) => s.Look(row, column).Icon;
}
