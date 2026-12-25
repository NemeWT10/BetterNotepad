using System.Collections.Concurrent;

namespace BetterNotepad.Sheet;

/// <summary>
/// The styles for tables and pivot tables every Excel has, as Excel itself writes their definitions. Most come seven times: in black
/// and in the six accent colors of the theme.
/// </summary>
internal static class BuiltInStyleData
{
    // Parts: W whole, H header, T totals, F/L first and last column, r/s row bands, c/d column bands, C S subtotal columns and rows and
    // K R headings of groups by level, B blank rows, fh the first heading, P/V page filters. Then b = bold, c = font color, f = fill, and the lines (Left,
    // Right, Top, Bottom, Horizontal, Vertical; 1 thin, 2 medium, 3 thick, = double, 0 none whatever other parts say). Colors: number in the theme or A = the accent,
    // with + or - percent of tint. An entry covers Count styles from First on.
    private static readonly (string Family, int First, int Count, string Parts)[] All =
    [
        ("TableStyleLight", 1, 1, "W c1 T11 B11; H b c1 B11; T b c1 T11; F b c1; L b c1; r f0-15; c f0-15"),
        ("TableStyleLight", 2, 6, "W cA-25 T1A B1A; H b cA-25 B1A; T b cA-25 T1A; F b cA-25; L b cA-25; r fA+80; c fA+80"),
        ("TableStyleLight", 8, 1, "W c1 L11 R11 T11 B11; H b c0 f1; T b c1 T=1; F b c1; L b c1; r T11; s T11; c L11; d L11"),
        ("TableStyleLight", 9, 6, "W c1 L1A R1A T1A B1A; H b c0 fA; T b c1 T=A; F b c1; L b c1; r T1A; s T1A; c L1A; d L1A"),
        ("TableStyleLight", 15, 1, "W c1 L11 R11 T11 B11 V11 H11; H b c1 B21; T b c1 T=1; F b c1; L b c1; r f0-15; c f0-15"),
        ("TableStyleLight", 16, 6, "W c1 L1A R1A T1A B1A V1A H1A; H b c1 B2A; T b c1 T=A; F b c1; L b c1; r fA+80; c fA+80"),
        ("TableStyleMedium", 1, 1, "W c1 L11 R11 T11 B11 H11; H b c0 f1; T b c1 T=1; F b c1; L b c1; r f0-15; c f0-15"),
        ("TableStyleMedium", 2, 6, "W c1 L1A+40 R1A+40 T1A+40 B1A+40 H1A+40; H b c0 fA; T b c1 T=A; F b c1; L b c1; r fA+80; c fA+80"),
        ("TableStyleMedium", 8, 1, "W c1 f0-15 V10 H10; H b c0 f1 B30; T b c0 f1 T30; F b c0 f1; L b c0 f1; r f0-35; c f0-35"),
        ("TableStyleMedium", 9, 6, "W c1 fA+80 V10 H10; H b c0 fA B30; T b c0 fA T30; F b c0 fA; L b c0 fA; r fA+60; c fA+60"),
        ("TableStyleMedium", 15, 1, "W c1 L11 R11 T21 B21 V11 H11; H b c0 f1 B21; T T=1; F b c0 f1; L b c0 f1; r f0-15; c f0-15"),
        ("TableStyleMedium", 16, 6, "W c1 T21 B21; H b c0 fA B21; T T=1; F b c0 fA; L b c0 fA; r f0-15; c f0-15"),
        ("TableStyleMedium", 22, 1, "W c1 f0-15 L11 R11 T11 B11 V11 H11; H b c1; T b c1 T21; F b c1; L b c1; r f0-35; c f0-35"),
        ("TableStyleMedium", 23, 6, "W c1 fA+80 L1A+40 R1A+40 T1A+40 B1A+40 V1A+40 H1A+40; H b c1; T b c1 T2A; F b c1; L b c1; r fA+60; c fA+60"),
        ("TableStyleDark", 1, 1, "W c0 f1+45; H b c0 f1 B20; T b c0 f1+15 T20; F b c0 f1+25 R20; L b c0 f1+25 L20; r f1+25; c f1+25"),
        ("TableStyleDark", 2, 6, "W c0 fA; H b c0 f1 B20; T b c0 fA-50 T20; F b c0 fA-25 R20; L b c0 fA-25 L20; r fA-25; c fA-25"),
        ("TableStyleDark", 8, 1, "W f0-15; H c0 f1; T b c1 T=1; F b c1; L b c1; r f0-35; c f0-35"),
        ("TableStyleDark", 9, 1, "W f4+80; H c0 f5; T b c1 T=1; F b c1; L b c1; r f4+60; c f4+60"),
        ("TableStyleDark", 10, 1, "W f6+80; H c0 f7; T b c1 T=1; F b c1; L b c1; r f6+60; c f6+60"),
        ("TableStyleDark", 11, 1, "W f8+80; H c0 f9; T b c1 T=1; F b c1; L b c1; r f8+60; c f8+60"),
        ("PivotStyleLight", 1, 1, "W c1 H10-15; H b c1 T11+50 B11+50; T b c1 f0 T11+50 B11+50; r f0-15 T10-35 B10-35; c f0-15 L10-35 R10-35 T10-35 B10-35 V10-35 H10-35; S1 b c1; S2 b c1+50; R1 b c1; R2 b c1+50; P T11+50 B11+50; V T11+50 B11+50"),
        ("PivotStyleLight", 2, 6, "W c1 H1A+80; H b c1 T1A B1A; T b c1 f0 T1A B1A; r fA+80 T1A+60 B1A+60; c fA+80 L1A+60 R1A+60 T1A+60 B1A+60 V1A+60 H1A+60; S1 b c1; S2 b cA; R1 b c1; R2 b cA; P T1A B1A; V T1A B1A"),
        ("PivotStyleLight", 2, 1, "W c1 H14+80; H b c1 T14 B14; T b c1 f0 T14 B14; r f4+80 T14+60 B14+60; c f4+80 L14+60 R14+60 T14+60 B14+60 V14+60 H14+60; S1 b c1; S2 c4; R1 b c1; R2 c4; P T14 B14; V T14 B14"),
        ("PivotStyleLight", 8, 1, "W c1 H10-15; H b c1 L21+50 R21+50 T21+50 B21+50 H10; T b c1 L21+50 R21+50 T21+50 B21+50; F R11+50; r L10-35 R10-35 T10-35 B10-35; c L10-45 R10-45 T10-45 B10-45; S1 b c1 f0-15 T10-35 B10-35; S2 b c1; K2 T10-35; R1 b c1 f0-15 B10; R2 b c1"),
        ("PivotStyleLight", 9, 6, "W cA-25 H1A+80; H b c1 L2A R2A T2A B2A H10; T b c1 L2A R2A T2A B2A; F R1A; r L1A+60 R1A+60 T1A+60 B1A+60; c L1A R1A T1A B1A; S1 b c1 fA+80 T1A+60 B1A+60; S2 b c1; K2 T1A+80; K3 T1A+80; R1 b c1 fA+80 B10; R2 b c1"),
        ("PivotStyleLight", 15, 1, "H b c1 f0-15 B10-35; T b c1 f0-15 T10-35; r f0-15; c f0-15 L10-25 R10-25; C1 f0-15; S1 b c1 T11+50 B11+50; S2 b c1; R1 b c1 B10-35; R2 b c1; P f0-15 B10-35; V f0-15 B10-35"),
        ("PivotStyleLight", 16, 6, "H b c1 fA+80 B1A+40; T b c1 fA+80 T1A+40; r f0-15; c f0-15 L10-25 R10-25; C1 f0-15; S1 b c1 T1A B1A; S2 b c1; R1 b c1 B1A+40; R2 b c1; P fA+80 B1A+40; V fA+80 B1A+40"),
        ("PivotStyleLight", 22, 1, "W c1 L11+50 R11+50 T11+50 B11+50 V11+50; H b c1 B11+50; T b c1 T11+50; F b c1; r f0-15 T11+50 B11+50; c f0-15; C1 b c1 L10-35 R10-35; S1 b c1; S2 b c1; P b c1"),
        ("PivotStyleLight", 23, 6, "W cA-25 L1A R1A T1A B1A V1A; H cA-25 B1A; T cA-25 T1A; F cA-25; r fA+80 T11+50 B11+50; c fA+80; C1 cA-25; S1 cA-25; S2 cA-25; P cA-25"),
        ("PivotStyleMedium", 1, 1, "W c1 H10-15; H c0 f1+50 H11+50; T b c1 T=1+50; r T11+50 B11+50 H11+50; c L11+50 R11+50; fh b c0; S1 b c0 f0-35; S2 b c1 f0-15; K1 B10-15; R1 c0 f0-35 B10-15 H10-15; R2 f0-15 B10-15; P T10-15 B10-15; V T10-15 B10-15"),
        ("PivotStyleMedium", 2, 6, "W c1 H1A+80; H c0 fA-25 H1A-25; T b c1 T=A-25; r T1A-25 B1A-25 H1A-25; c L1A-25 R1A-25; fh b c0; S1 b c0 fA+40; S2 b c1 f0-15; K1 B1A+60; R1 c0 fA+40 B1A+80 H1A+40; R2 fA+80 B1A; P T1A+80 B1A+80; V T1A+80 B1A+80"),
        ("PivotStyleMedium", 8, 1, "W c1; H b c0 f1+50 T21+50; T b c1 T11 B21+50; r T10-25 B10-25 H10-25; c L20-15 R20-15; C1 b c1 L20-25 R20-25 T20-25 B20-25; S1 b c1 f0-25; S2 b c1; R1 b c1 f0-15; R2 b c1; P f0-15; V f0-15"),
        ("PivotStyleMedium", 9, 6, "W c1; H b c0 fA T2A-25; T b c1 T1A-25 B2A-25; r T1A+40 B1A+40 H1A+40; c L1A+40 R1A+40; C1 b c1 L2A+60 R2A+60 T2A+60 B2A+60; S1 b c1 fA+60; S2 b c1; R1 b c1 fA+80; R2 b c1; P fA+80; V fA+80"),
        ("PivotStyleMedium", 15, 1, "W c1 f0-5 L10-15 R10-15 V10-15; H c0 f1 L0 R0 V0; T c0 f1 L0 R0 V0; r f0-15 T10-25 B10-25; c f0-15 L10-25 R10-25; C1 c1 f0-25 L10-35 R10-35 T10-35; S1 b c1 B10-25; S2 b c1+50; R1 b c1; R2 b c1+50; R3 b c1; P T11 B11; V T11 B11"),
        ("PivotStyleMedium", 16, 6, "W c1 fA+80 L1A+60 R1A+60 V1A+60; H c0 f1 L0 R0 V0; T c0 f1 L0 R0 V0; r fA+80 T1A+60 B1A+60; c fA+80 L1A+60 R1A+60; C1 c1 fA+60 L1A+40 R1A+40 T1A+40; S1 b c1 B1A+60; S2 b c1+50; R1 b c1; R2 b c1+50; R3 b c1; P T11 B11; V T11 B11"),
        ("PivotStyleMedium", 22, 1, "W c1+50 f0-15 V10; H b c1+50 B10; T b c1+50; F b c1+50 f0-25; s f0-25; d f0-25; S1 b c1; S2 b c1; R1 b c1; P b c1+50 f0-25"),
        ("PivotStyleMedium", 23, 6, "W cA-25 fA+80 V10; H b cA-25 B10; T b cA-25; F b cA-25 fA+60; s fA+60; d fA+60; S1 b c1; S2 b c1; R1 b c1; P b cA-25 fA+60"),
        ("PivotStyleDark", 1, 1, "W c1 f0-25 H10-15; H b c0 f1+50 B10 H11+50; T b c0 f1+50; s f0-35; d L10-15 R10-15; S1 b c1 B10-35; R1 b c1 f0-15 T10-35 B10-35; R2 b c1; P b c0 f1+50 H11+50; V c0 f1+50 H11+50"),
        ("PivotStyleDark", 2, 6, "W c1 fA+60 H1A+80; H b c0 fA-50 B1A H1A-50; T b c0 fA-50; s fA+40; d L1A+80 R1A+80; S1 b c1 B1A+80; R1 b c1 fA+80 T1A+40 B1A+40; R2 b c1; P b c0 fA-50 H1A-50; V c0 fA-50 H1A-50"),
        ("PivotStyleDark", 8, 1, "W c1 f0-15 L21+50 R21+50 T21+50 B21+50; H b c0 f1+25; T b c0 f1+25; s T10-25 B10-25; c L10-45 R10-45; d L10-45 R10-45; S1 b c1 f0-25; K2 T20-25; K3 T20-25; R1 b c1 f0-25 B20-15; R2 b c1; P L21+50 T21+50 B21+50; V R21+50 T21+50 B21+50"),
        ("PivotStyleDark", 9, 6, "W c1 fA+80 L21+50 R21+50 T21+50 B21+50; H b c0 f1+25; T b c0 f1+25; s T1A+60 B1A+60; c L1A+40 R1A+40; d L1A+40 R1A+40; S1 b c1 fA+60; K2 T2A+80; K3 T2A+80; R1 b c1 fA+60 B2A+80; R2 b c1; P L21+50 T21+50 B21+50; V R21+50 T21+50 B21+50"),
        ("PivotStyleDark", 15, 1, "W c0-15 f0-45; H b c0 f1; T b c0 f1; r T10-35 B10-35; c L10-25 R10-25; C1 f1+50 L10-35 R10-35 T10-35 B10-35; S1 b c0; K1 B10-35; R1 b c0 f1+50 B14+80; R2 b c0; P b c0"),
        ("PivotStyleDark", 16, 6, "W cA+80 fA; H b c0 f1; T b c0 f1; r T1A+40 B1A+40; c L1A+40 R1A+40; C1 fA-25 L1A+40 R1A+40 T1A+40 B1A+40; S1 b c0; K1 B1A+40; R1 b c0 fA-25; R2 b c0; P b c0"),
        ("PivotStyleDark", 22, 1, "W c0-15 f0-50 V10; H f1+50 B20; T b c0 T20; F f1+50; s f0-45; d f0-45; fh b c0; S1 b c0-15; S2 b c1; R1 b c0; R2 b c0; P f1+50"),
        ("PivotStyleDark", 23, 6, "W cA+80 fA V10; H fA-25 B20; T b c0 T20; F fA-25; s fA+40; d fA+40; fh b c0; S1 cA+80; S2 b c0; R1 b c0; R2 b c0; P fA-25"),
    ];

    private static readonly ConcurrentDictionary<string, TableStyle?> Cache = new(StringComparer.OrdinalIgnoreCase);

    public static TableStyle? Get(string name) => Cache.GetOrAdd(name, Make);

    private static TableStyle? Make(string name)
    {
        var digits = name.AsSpan().TrimEnd("0123456789").Length;
        if (digits == name.Length || !int.TryParse(name.AsSpan(digits), out var number)) return null;
        string? parts = null;
        var accent = 0;
        // an exception stands behind the entry it is taken out of
        foreach (var x in All)
            if (name.AsSpan(0, digits).Equals(x.Family, StringComparison.OrdinalIgnoreCase) && number >= x.First && number < x.First + x.Count) (parts, accent) = (x.Parts, 4 + number - x.First);
        if (parts is null) return null;
        var pivot = name.StartsWith("Pivot", StringComparison.OrdinalIgnoreCase);
        return new TableStyle(name, Seq<TableStylePart>.Of(parts.Split("; ").Select(p => Part(p, accent)))) { ForTables = !pivot, ForPivots = pivot };
    }

    private static TableStylePart Part(string text, int accent)
    {
        var words = text.Split(' ');
        var part = words[0] switch
        {
            "W" => TableElement.Whole, "H" => TableElement.Header, "T" => TableElement.Totals, "F" => TableElement.FirstColumn, "L" => TableElement.LastColumn, "r" => TableElement.RowStripe1, "s" => TableElement.RowStripe2,
            "c" => TableElement.ColumnStripe1, "d" => TableElement.ColumnStripe2, "fh" => TableElement.FirstHeaderCell, "B" => TableElement.BlankRow, "P" => TableElement.PageLabel, "V" => TableElement.PageValue,
            ['C', var n] => TableElement.SubtotalColumn1 + (byte)(n - '1'), ['S', var n] => TableElement.SubtotalRow1 + (byte)(n - '1'), ['K', var n] => TableElement.ColumnSubheading1 + (byte)(n - '1'),
            ['R', var n] => TableElement.RowSubheading1 + (byte)(n - '1'), _ => throw new InvalidOperationException(text),
        };
        var style = new DiffStyle();
        CellBorder? border = null;
        foreach (var w in words.AsSpan(1))
        {
            if (w == "b") style = style with { Bold = true };
            else if (w[0] == 'c') style = style with { FontColor = Color(w.AsSpan(1)) };
            else if (w[0] == 'f') style = style with { Fill = new CellFill { Pattern = FillPattern.Solid, Foreground = Color(w.AsSpan(1)), Background = Color(w.AsSpan(1)) } };
            else
            {
                var line = w[1] == '0' ? BorderLine.NoLine : new BorderLine(w[1] switch { '1' => LineKind.Thin, '2' => LineKind.Medium, '3' => LineKind.Thick, _ => LineKind.Double }, Color(w.AsSpan(2)));
                border ??= new CellBorder();
                border = w[0] switch
                {
                    'L' => border with { Left = line }, 'R' => border with { Right = line }, 'T' => border with { Top = line }, 'B' => border with { Bottom = line }, 'H' => border with { Horizontal = line }, _ => border with { Vertical = line },
                };
            }
        }
        return new TableStylePart(part, border is null ? style : style with { Border = border });

        SheetColor Color(ReadOnlySpan<char> s)
        {
            var sign = s.IndexOfAny('+', '-');
            var theme = s[0] == 'A' ? accent : int.Parse(sign < 0 ? s : s[..sign]);
            if (sign < 0) return SheetColor.Theme(theme);
            // files count tints in 32767ths, cut off
            var tint = Math.Floor(int.Parse(s[(sign + 1)..]) / 100.0 * 32767 + 1e-9) / 32767;
            return SheetColor.Theme(theme, s[sign] == '-' ? -tint : tint);
        }
    }
}

/// <summary>The 60 table styles every Excel has ("TableStyleLight1" … "TableStyleDark11").</summary>
public static class BuiltInTableStyles
{
    /// <summary>All names in the order of Excel's gallery.</summary>
    public static IReadOnlyList<string> Names { get; } =
        [.. Enumerable.Range(1, 21).Select(i => $"TableStyleLight{i}"), .. Enumerable.Range(1, 28).Select(i => $"TableStyleMedium{i}"), .. Enumerable.Range(1, 11).Select(i => $"TableStyleDark{i}")];

    public static TableStyle? Get(string name) => name.StartsWith("Table", StringComparison.OrdinalIgnoreCase) ? BuiltInStyleData.Get(name) : null;
}

/// <summary>The 84 pivot table styles every Excel has ("PivotStyleLight1" … "PivotStyleDark28").</summary>
public static class BuiltInPivotStyles
{
    public static TableStyle? Get(string name) => name.StartsWith("Pivot", StringComparison.OrdinalIgnoreCase) ? BuiltInStyleData.Get(name) : null;
}
