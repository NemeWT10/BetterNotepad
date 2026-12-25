using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Sheet.Wpf.Drawing;

/// <summary>What the content of a cell means for its place: text may flow over empty neighbours, numbers become ###, the rest is centered.</summary>
internal enum LookKind : byte { Empty, Text, Number, Logical }

/// <summary>A bar of a data bar rule. Positions are fractions of the cell's width.</summary>
internal readonly record struct BarPaint(double From, double To, double Axis, Rgba Color, Rgba? Border, bool Gradient, bool Leftwards, Rgba? AxisColor);

/// <summary>Everything needed to draw one cell: its format with table style and conditional formats already applied, and the text it shows.</summary>
internal sealed class CellPaint
{
    public CellStyle Style = CellStyle.Default;
    public LookKind Kind;
    public string Text = "";
    public RichText? Rich;
    /// <summary>The number behind the text when its format is General: shown with fewer digits in a narrow column.</summary>
    public double? General;
    /// <summary>Asked for by the number format ([Red]).</summary>
    public Rgba? Color;
    public int FillAt = -1;
    public char FillChar;
    public FormatGap[]? Gaps;
    /// <summary>Cannot be shown at all (a negative date): only ###.</summary>
    public bool Hashes;
    /// <summary>From a color scale: over the cell's own fill.</summary>
    public Rgba? ScaleColor;
    public BarPaint? Bar;
    public IconRef? Icon;
    /// <summary>The rule shows only its bar or icon.</summary>
    public bool HideText;
    public bool HasNote, HasComment;
    /// <summary>A filter arrow stands in the cell: 0 none, 1 plain, 2 filtered, 3 sorted up, 4 sorted down, 5 / 6 filtered and sorted.</summary>
    public byte FilterButton;
    /// <summary>The button of an item with details in a pivot table: 0 none, 1 "+", 2 "-".</summary>
    public byte FoldButton;
    public SparklineGroup? Sparkline;
    public double?[]? SparkValues;
    /// <summary>Text that looks like a number: Excel's green corner.</summary>
    public bool Suspicious;

    public bool ShowsText => Text.Length > 0 && !HideText;
}

/// <summary>Where the painter gets the cells of one sheet from.</summary>
internal interface ICellLooks
{
    Palette Palette { get; }

    /// <summary>The font of the workbook's normal style: indents are counted in it.</summary>
    CellFont NormalFont { get; }

    /// <summary>The looks of a row's cells for the given columns; entries of cells without format and content may be null.</summary>
    void Row(int row, ReadOnlySpan<int> columns, CellPaint?[] looks);

    CellPaint? Look(int row, int column);

    /// <summary>Some format of the workbook turns texts by another angle than 90 degrees. Without one nobody looks for them.</summary>
    bool HasTurned { get; }

    /// <summary>The nearest cell with content left (-1) or right (1) of a column, -1 = none.</summary>
    int Filled(int row, int column, int step);

    IEnumerable<CellRange> MergesIn(CellRange range);

    /// <summary>A General number in at most this many characters; null when even the shortest form is longer.</summary>
    string? FitGeneral(double value, int characters);
}
