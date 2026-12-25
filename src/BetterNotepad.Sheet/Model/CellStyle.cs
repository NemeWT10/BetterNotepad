namespace BetterNotepad.Sheet;

public enum UnderlineKind : byte { None, Single, Double, SingleAccounting, DoubleAccounting }

public enum ScriptPosition : byte { Baseline, Superscript, Subscript }

public enum FontScheme : byte { None, Minor, Major }

/// <summary>A font of a cell or of a piece of its text.</summary>
public sealed record CellFont
{
    public static readonly CellFont Default = new();

    public string Name { get; init; } = "Calibri";
    /// <summary>Points.</summary>
    public double Size { get; init; } = 11;
    public bool Bold { get; init; }
    public bool Italic { get; init; }
    public UnderlineKind Underline { get; init; }
    public bool Strike { get; init; }
    public ScriptPosition Script { get; init; }
    public SheetColor Color { get; init; }
    public FontScheme Scheme { get; init; }
    public int? Family { get; init; }
    public int? Charset { get; init; }
    public bool Outline { get; init; }
    public bool Shadow { get; init; }
    public bool Condense { get; init; }
    public bool Extend { get; init; }
}

public enum FillPattern : byte
{
    None, Solid, MediumGray, DarkGray, LightGray, DarkHorizontal, DarkVertical, DarkDown, DarkUp, DarkGrid, DarkTrellis,
    LightHorizontal, LightVertical, LightDown, LightUp, LightGrid, LightTrellis, Gray125, Gray0625,
}

public readonly record struct GradientStop(double Position, SheetColor Color);

/// <summary>A gradient fill: linear with an angle in degrees (0 = left to right, 90 = top to bottom), or from a rectangle inside the cell outwards.</summary>
public sealed record GradientFill
{
    public bool Path { get; init; }
    public double Degree { get; init; }
    /// <summary>The inner rectangle of a path gradient, as fractions of the cell.</summary>
    public double Left { get; init; }
    public double Right { get; init; }
    public double Top { get; init; }
    public double Bottom { get; init; }
    public Seq<GradientStop> Stops { get; init; }
}

/// <summary>The background of a cell. A solid fill has its color in <see cref="Foreground"/> (in a <see cref="DiffStyle"/> in <see cref="Background"/>).</summary>
public sealed record CellFill
{
    public static readonly CellFill None = new();

    public FillPattern Pattern { get; init; }
    public SheetColor Foreground { get; init; }
    public SheetColor Background { get; init; }
    public GradientFill? Gradient { get; init; }

    public bool IsNone => Pattern == FillPattern.None && Gradient is null;

    public static CellFill Solid(SheetColor c) => new() { Pattern = FillPattern.Solid, Foreground = c, Background = SheetColor.Indexed(64) };
}

public enum LineKind : byte { None, Thin, Medium, Dashed, Dotted, Thick, Double, Hair, MediumDashed, DashDot, MediumDashDot, DashDotDot, MediumDashDotDot, SlantDashDot }

public readonly record struct BorderLine(LineKind Kind, SheetColor Color)
{
    public bool IsSet => Kind != LineKind.None;

    /// <summary>In a table style: no line here, whatever less important parts say.</summary>
    internal static readonly BorderLine NoLine = new(LineKind.None, SheetColor.Auto);
}

/// <summary>The lines around a cell. Of two neighbours' lines on the same edge the stronger one shows (<see cref="Stronger"/>).</summary>
public sealed record CellBorder
{
    public static readonly CellBorder None = new();

    public BorderLine Left { get; init; }
    public BorderLine Right { get; init; }
    public BorderLine Top { get; init; }
    public BorderLine Bottom { get; init; }
    public BorderLine Diagonal { get; init; }
    public bool DiagonalUp { get; init; }
    public bool DiagonalDown { get; init; }
    /// <summary>Inner lines: only in table styles.</summary>
    public BorderLine Vertical { get; init; }
    public BorderLine Horizontal { get; init; }

    public bool IsNone => !Left.IsSet && !Right.IsSet && !Top.IsSet && !Bottom.IsSet && !Diagonal.IsSet && !Vertical.IsSet && !Horizontal.IsSet;

    /// <summary>
    /// Which of two neighbours' lines shows on the edge they share: the heavier one, of equal ones the darker, as Excel does it.
    /// True for the first.
    /// </summary>
    public static bool Stronger(LineKind a, BetterNotepad.Office.Drawing.Rgba aColor, LineKind b, BetterNotepad.Office.Drawing.Rgba bColor)
    {
        int x = Strength(a), y = Strength(b);
        return x != y ? x > y : Brightness(aColor) <= Brightness(bColor);

        // as the eye sees it: a grey 808080 wins over orange E97132 and green 4EA72E, a blue 156082 over the grey
        static int Brightness(BetterNotepad.Office.Drawing.Rgba c) => 2126 * c.R + 7152 * c.G + 722 * c.B;
    }

    /// <summary>How heavy a line is, for <see cref="Stronger"/>.</summary>
    public static int Strength(LineKind k) => k switch
    {
        LineKind.None => 0, LineKind.Hair => 1, LineKind.Dotted => 2, LineKind.DashDotDot => 3, LineKind.DashDot => 4, LineKind.Dashed => 5, LineKind.Thin => 6,
        LineKind.MediumDashDotDot => 7, LineKind.SlantDashDot => 8, LineKind.MediumDashDot => 9, LineKind.MediumDashed => 10, LineKind.Medium => 11, LineKind.Double => 12, _ => 13,
    };
}

public enum HorizontalAlign : byte { General, Left, Center, Right, Fill, Justify, CenterContinuous, Distributed }

public enum VerticalAlign : byte { Bottom, Top, Center, Justify, Distributed }

public sealed record CellAlignment
{
    public static readonly CellAlignment Default = new();

    public HorizontalAlign Horizontal { get; init; }
    public VerticalAlign Vertical { get; init; }
    /// <summary>Degrees counter-clockwise, -90…90; 255 = letters below each other.</summary>
    public int Rotation { get; init; }
    public bool Wrap { get; init; }
    public bool ShrinkToFit { get; init; }
    /// <summary>In steps of three spaces of the normal font.</summary>
    public int Indent { get; init; }
    public bool JustifyLastLine { get; init; }
    /// <summary>0 = by content, 1 = left to right, 2 = right to left.</summary>
    public int ReadingOrder { get; init; }

    public const int Stacked = 255;
}

/// <summary>The complete format of a cell.</summary>
public sealed record CellStyle
{
    public static readonly CellStyle Default = new();

    public CellFont Font { get; init; } = CellFont.Default;
    public CellFill Fill { get; init; } = CellFill.None;
    public CellBorder Border { get; init; } = CellBorder.None;
    public CellAlignment Alignment { get; init; } = CellAlignment.Default;
    /// <summary>The format code as in the file ("General", "0.00", "m/d/yyyy").</summary>
    public string NumberFormat { get; init; } = "General";
    /// <summary>The number of a built-in format (0…163) when the file or the user chose one: some follow the system's settings (14 = short date).</summary>
    public int? BuiltInFormat { get; init; } = 0;
    public bool Locked { get; init; } = true;
    public bool FormulaHidden { get; init; }
    /// <summary>The named style it is based on: its place in <see cref="StyleTable.Named"/>.</summary>
    public int Named { get; init; }
    /// <summary>The text was typed with a leading ': shown as text whatever it looks like.</summary>
    public bool QuotePrefix { get; init; }
    public bool PivotButton { get; init; }

    public CellStyle WithFormat(string code) => NumberFormats.BuiltInId(code) is { } id ? this with { NumberFormat = code, BuiltInFormat = id } : this with { NumberFormat = code, BuiltInFormat = null };
}

/// <summary>A named cell style ("Normal", "Good", "Currency").</summary>
public sealed record NamedStyle(string Name, CellStyle Style, int? BuiltIn = null)
{
    public bool Hidden { get; init; }
    /// <summary>What it sets; the rest of a cell's format stays when the style is chosen.</summary>
    public StyleParts Applies { get; init; } = StyleParts.All;
    /// <summary>A built-in style somebody changed.</summary>
    internal bool Custom { get; init; }
    /// <summary>Its name in the file; null for one made here.</summary>
    internal string? FileName { get; init; }
}

[Flags]
public enum StyleParts { None = 0, Number = 1, Font = 2, Fill = 4, Border = 8, Alignment = 16, Protection = 32, All = 63 }

/// <summary>Changes a conditional format or a table style makes: only what is set counts.</summary>
public sealed record DiffStyle
{
    public bool? Bold { get; init; }
    public bool? Italic { get; init; }
    public bool? Strike { get; init; }
    public UnderlineKind? Underline { get; init; }
    public SheetColor FontColor { get; init; }
    public string? FontName { get; init; }
    public double? FontSize { get; init; }
    public CellFill? Fill { get; init; }
    public CellBorder? Border { get; init; }
    public string? NumberFormat { get; init; }
    public CellAlignment? Alignment { get; init; }

    public bool IsEmpty => this == Empty;

    public static readonly DiffStyle Empty = new();

    /// <summary>The color of the background; solid fills keep it in the background color, unlike a cell's own fill.</summary>
    public SheetColor FillColor => Fill is not { } f || f.Gradient is not null ? SheetColor.None
        : f.Pattern is FillPattern.Solid or FillPattern.None ? f.Background.IsSet ? f.Background : f.Foreground : f.Foreground;

    /// <summary>This one over a complete style.</summary>
    public CellStyle Over(CellStyle s)
    {
        if (Bold is not null || Italic is not null || Strike is not null || Underline is not null || FontColor.IsSet || FontName is not null || FontSize is not null)
            s = s with
            {
                Font = s.Font with
                {
                    Bold = Bold ?? s.Font.Bold, Italic = Italic ?? s.Font.Italic, Strike = Strike ?? s.Font.Strike, Underline = Underline ?? s.Font.Underline,
                    Color = FontColor.IsSet ? FontColor : s.Font.Color, Name = FontName ?? s.Font.Name, Size = FontSize ?? s.Font.Size,
                },
            };
        if (Fill is { } f) s = s with { Fill = CellFillOf(f) };
        if (Border is { } b)
            s = s with
            {
                Border = s.Border with
                {
                    Left = b.Left.IsSet ? b.Left : s.Border.Left, Right = b.Right.IsSet ? b.Right : s.Border.Right,
                    Top = b.Top.IsSet ? b.Top : s.Border.Top, Bottom = b.Bottom.IsSet ? b.Bottom : s.Border.Bottom,
                },
            };
        if (NumberFormat is { } n) s = s.WithFormat(n);
        return s;
    }

    /// <summary>The fill as a cell would have it.</summary>
    public static CellFill CellFillOf(CellFill f) =>
        f.Gradient is not null ? f
        : f.Pattern is FillPattern.Solid or FillPattern.None ? f.Background.IsSet || f.Foreground.IsSet ? CellFill.Solid(f.Background.IsSet ? f.Background : f.Foreground) : CellFill.None
        : f;
}
