using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formats;

namespace BetterNotepad.Office.Tests.Sheet;

/// <summary>Number formats with English settings (the test workbooks cover the Polish ones cell by cell) and the changes of format codes.</summary>
public class NumberFormatTests
{
    private static string Text(double v, string code, SheetCulture? c = null) => NumberFormats.Get(code).Format(v, c ?? SheetCulture.English).Text;

    [Theory]
    [InlineData(1234.5678, "#,##0.00", "1,234.57")]
    [InlineData(1.005, "0.00", "1.01")]
    [InlineData(-1234.5, "#,##0.00_);(#,##0.00)", "(1,234.50)")]
    [InlineData(1234.5, "#,##0.00_);(#,##0.00)", "1,234.50 ")]
    [InlineData(0.256, "0.0%", "25.6%")]
    [InlineData(1234567, "#,##0,", "1,235")]
    [InlineData(1234567, "0.0,,\"M\"", "1.2M")]
    [InlineData(5551234567, "(000) 000-0000", "(555) 123-4567")]
    [InlineData(0.000012345, "0.00E+00", "1.23E-05")]
    [InlineData(12345, "##0.0E+0", "12.3E+3")]
    [InlineData(2.75, "# ?/?", "2 3/4")]
    [InlineData(0.3, "?/?", "2/7")]
    [InlineData(3.14159265, "# ???/???", "3  16/113")]
    [InlineData(5.5, "# ?/8", "5 4/8")]
    [InlineData(45322.75, "yyyy-mm-dd hh:mm", "2024-01-31 18:00")]
    [InlineData(45322.75, "d mmm yy, h:mm AM/PM", "31 Jan 24, 6:00 PM")]
    [InlineData(45322, "dddd", "Wednesday")]
    [InlineData(1.5, "[h]:mm", "36:00")]
    [InlineData(0.000347222, "mm:ss.0", "00:30.0")]
    [InlineData(60, "d/m/yyyy", "29/2/1900")]
    [InlineData(-5, "[Red]0;[Blue]-0", "-5")]
    [InlineData(150, "[>=100]\"big\";\"small\"", "big")]
    [InlineData(15, "[>=100]\"big\";\"small\"", "small")]
    [InlineData(5, "0;-0;;@", "5")]
    [InlineData(0, "0;-0;;@", "")]
    [InlineData(12, "\"No. \"0", "No. 12")]
    [InlineData(45322, "[$-409]mmmm d, yyyy;@", "January 31, 2024")]
    [InlineData(45322, "[$-415]d mmmm yyyy", "31 styczeń 2024")]
    [InlineData(1234.5, "[$€-2] #,##0.00", "€ 1,234.50")]
    [InlineData(1e21, "General", "1E+21")]
    [InlineData(0.1 + 0.2, "General", "0.3")]
    [InlineData(1.0 / 3, "General", "0.333333333")]
    [InlineData(12345678901.5, "General", "12345678902")]
    [InlineData(123456789012, "General", "1.23457E+11")]
    [InlineData(-0.00001, "General", "-0.00001")]
    public void English_formats(double value, string code, string expected) => Assert.Equal(expected, Text(value, code));

    [Theory]
    [InlineData(1234.56789, 8, "1234.568")]
    [InlineData(1234.56789, 4, "1235")]
    [InlineData(123456, 5, "1E+05")]
    [InlineData(-1234.5, 4, "-1235")]
    [InlineData(0.000123, 6, "0.0001")]
    public void General_numbers_fit_the_room(double value, int width, string expected) => Assert.Equal(expected, NumberFormats.Get("General").Format(value, SheetCulture.English, false, width).Text);

    [Fact]
    public void Texts_colors_gaps_and_fills()
    {
        var f = NumberFormats.Get("[Red]0;[Color 10]-0;;\"<\"@\">\"");
        Assert.Equal("<abc>", f.Format(CellValue.Of("abc"), SheetCulture.English).Text);
        Assert.Equal(0xFFFF0000, f.Format(1, SheetCulture.English).Color.Resolve(new Palette(BetterNotepad.Office.Drawing.Theme.Default))!.Value.Value);
        Assert.Equal(0xFF008000, f.Format(-1, SheetCulture.English).Color.Resolve(new Palette(BetterNotepad.Office.Drawing.Theme.Default))!.Value.Value);
        var a = NumberFormats.Get(NumberFormats.BuiltIn(44, SheetCulture.English)).Format(1234.5, SheetCulture.English);
        Assert.Equal((" $1,234.50 ", 2, ' '), (a.Text, a.FillAt, a.FillChar));
        Assert.Equal([new FormatGap(0, '('), new FormatGap(10, ')')], a.Gaps!);
        Assert.True(NumberFormats.Get("yyyy").Format(-1, SheetCulture.English).Overflow);
        Assert.Equal("TRUE", NumberFormats.Get("0.00").Format(CellValue.True, SheetCulture.English).Text);
    }

    [Theory]
    [InlineData("0", 1, "0.0")]
    [InlineData("#,##0.00", -1, "#,##0.0")]
    [InlineData("#,##0.0", -1, "#,##0")]
    [InlineData("0.00%", 1, "0.000%")]
    [InlineData("#,##0.00\\ \"zł\";[Red]\\-#,##0.00\\ \"zł\"", -1, "#,##0.0\\ \"zł\";[Red]\\-#,##0.0\\ \"zł\"")]
    [InlineData("0.00E+00", 1, "0.000E+00")]
    public void Decimals_are_added_and_taken(string code, int by, string expected) => Assert.Equal(expected, FormatCodes.WithDecimals(code, by));

    [Theory]
    [InlineData("yyyy\\-mm\\-dd", "rrrr\\-mm\\-dd")]
    [InlineData("#,##0.00", "# ##0,00")]
    [InlineData("[Red]General", "[Czerwony]Standardowy")]
    [InlineData("h:mm \"rh\"", "g:mm \"rh\"")]
    public void Codes_are_shown_as_in_Polish_Excel_and_read_back(string file, string shown)
    {
        Assert.Equal(shown, FormatCodes.ToLocal(file, SheetCulture.Polish));
        Assert.Equal(file, FormatCodes.ToFile(shown, SheetCulture.Polish));
    }
}
