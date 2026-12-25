namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>How wide digits are: Excel counts column widths in them. Known for the usual fonts, a guess for others.</summary>
internal static class OdsDigits
{
    private static readonly Dictionary<string, double> Widths = new(StringComparer.OrdinalIgnoreCase)
    {
        ["Calibri"] = 0.507, ["Carlito"] = 0.507, ["Aptos"] = 0.561, ["Aptos Narrow"] = 0.496, ["Arial"] = 0.556, ["Liberation Sans"] = 0.556, ["Helvetica"] = 0.556, ["Times New Roman"] = 0.5, ["Liberation Serif"] = 0.5,
        ["Cambria"] = 0.554, ["Caladea"] = 0.554, ["Verdana"] = 0.636, ["DejaVu Sans"] = 0.636, ["Tahoma"] = 0.546, ["Segoe UI"] = 0.539, ["Courier New"] = 0.6, ["Liberation Mono"] = 0.6, ["Consolas"] = 0.55, ["Georgia"] = 0.614,
        ["Trebuchet MS"] = 0.524, ["Century Gothic"] = 0.554, ["Garamond"] = 0.469, ["Open Sans"] = 0.572, ["Noto Sans"] = 0.572, ["Roboto"] = 0.562, ["Arial Narrow"] = 0.456, ["Liberation Sans Narrow"] = 0.456,
    };

    public static int Of(string font, double size) => Math.Max(1, (int)Math.Round(Widths.GetValueOrDefault(font, 0.55) * size * 96 / 72));
}
