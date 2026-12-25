namespace BetterNotepad.Sheet.Pivots;

/// <summary>How values of a field read as labels.</summary>
internal static class PivotTexts
{
    /// <summary>A value as text; numbers and dates with the format of their field when there is one.</summary>
    public static string Of(in PivotValue v, PivotCulture region, string? format = null) => v.Kind switch
    {
        PivotValueKind.Blank => region.Words.Blank,
        PivotValueKind.Text => v.Text,
        PivotValueKind.Date => NumberFormats.Get(format is null or "General" ? region.Culture.ShortDate : format).Format(v.Number, region.Culture, region.Date1904).Text,
        PivotValueKind.Number when format is not (null or "General") => NumberFormats.Get(format).Format(v.Number, region.Culture, region.Date1904).Text,
        _ => NumberFormats.Get("General").Format(v.Cell, region.Culture, region.Date1904).Text,
    };
}
