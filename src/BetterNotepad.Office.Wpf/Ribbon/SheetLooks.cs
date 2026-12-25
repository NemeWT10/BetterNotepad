using System.Globalization;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Office.Wpf.Ribbon;

/// <summary>Excel's built-in table and cell styles as choices for the galleries, in the colors of the workbook's theme. The values are the names Excel stores in the file.</summary>
public static class SheetLooks
{
    /// <summary>"TableStyleLight1" … "TableStyleDark11" for "sheet.table.style" and "sheet.table.format.set".</summary>
    public static IReadOnlyList<RibbonChoice> TableStyles(Theme theme, RibbonLabels labels)
    {
        var list = new List<RibbonChoice>(60);
        for (var i = 1; i <= 21; i++) Add("Light", i, Light(i));
        for (var i = 1; i <= 28; i++) Add("Medium", i, Medium(i));
        for (var i = 1; i <= 11; i++) Add("Dark", i, Dark(i));
        return list;

        void Add(string kind, int number, TableLook look) =>
            list.Add(new RibbonChoice("TableStyle" + kind + number.ToString(CultureInfo.InvariantCulture), labels["tablestyle." + kind.ToLowerInvariant()] + " " + number.ToString(CultureInfo.InvariantCulture), look) { Heading = labels["tablestyle.heading." + kind.ToLowerInvariant()] });

        // seven to a row: first the text color, then the six accents
        Rgba Base(int i) => (i - 1) % 7 is 0 ? theme.Color("dk1") ?? Rgba.Black : theme.Color("accent" + (i - 1) % 7) ?? Rgba.Black;

        Rgba Tint(int i, double t) => (i - 1) % 7 == 0 ? ColorMath.ExcelTint(theme.Color("lt1") ?? Rgba.White, t > 0.7 ? -0.15 : t > 0.5 ? -0.35 : -0.5) : ColorMath.ExcelTint(Base(i), t);

        TableLook Light(int i) => i switch
        {
            <= 7 => new TableLook(null, Tint(i, 0.8), null, Base(i), Deep(i)),
            <= 14 => new TableLook(Base(i), null, null, Base(i), Rgba.Black) { HeaderInk = Rgba.White },
            _ => new TableLook(null, Tint(i, 0.8), null, Base(i), Rgba.Black) { Grid = true },
        };

        TableLook Medium(int i) => i switch
        {
            <= 7 => new TableLook(Base(i), Tint(i, 0.8), null, Tint(i, 0.4), Rgba.Black) { HeaderInk = Rgba.White },
            <= 14 => new TableLook(Base(i), Tint(i, 0.6), Tint(i, 0.8), Rgba.White, Rgba.Black) { HeaderInk = Rgba.White, Grid = true },
            <= 21 => new TableLook(Base(i), new Rgba(0xFFD9D9D9), null, Rgba.Black, Rgba.Black) { HeaderInk = Rgba.White },
            _ => new TableLook(Tint(i, 0.8), Tint(i, 0.6), Tint(i, 0.8), Tint(i, 0.4), Rgba.Black) { Grid = true },
        };

        TableLook Dark(int i) => i <= 7
            ? new TableLook(Rgba.Black, ColorMath.ExcelTint(Dim(i), -0.25), Dim(i), null, Rgba.White)
            : new TableLook(i == 8 ? Rgba.Black : theme.Color("accent" + ((i - 9) * 2 + 2)), Tint(i == 8 ? 1 : (i - 9) * 2 + 2, 0.6), Tint(i == 8 ? 1 : (i - 9) * 2 + 2, 0.8), null, Rgba.Black) { HeaderInk = Rgba.White };

        Rgba Dim(int i) => (i - 1) % 7 == 0 ? new Rgba(0xFF737373) : Base(i);

        Rgba Deep(int i) => (i - 1) % 7 == 0 ? Rgba.Black : ColorMath.ExcelTint(Base(i), -0.25);
    }

    /// <summary>The cell styles every workbook has, under Excel's headings, for "sheet.style".</summary>
    public static IReadOnlyList<RibbonChoice> CellStyles(Theme theme, RibbonLabels labels)
    {
        var list = new List<RibbonChoice>(48);
        var ink = theme.Color("dk2") ?? Rgba.Black;
        var accent = theme.Color("accent1") ?? Rgba.Black;
        Group("good", ("Normal", "normal", new TextLook(Fill: Rgba.White, Color: Rgba.Black)), ("Bad", "bad", Filled(0xFFC7CE, 0x9C0006)), ("Good", "good", Filled(0xC6EFCE, 0x006100)), ("Neutral", "neutral", Filled(0xFFEB9C, 0x9C5700)));
        Group("data",
            ("Calculation", "calculation", Filled(0xF2F2F2, 0xFA7D00) with { Bold = true, Border = C(0x7F7F7F) }), ("Check Cell", "check", Filled(0xA5A5A5, 0xFFFFFF) with { Bold = true, Border = C(0x3F3F3F) }), ("Explanatory Text", "explanatory", new TextLook(Italic: true, Color: C(0x7F7F7F), Fill: Rgba.White)),
            ("Input", "input", Filled(0xFFCC99, 0x3F3F76) with { Border = C(0x7F7F7F) }), ("Linked Cell", "linked", Filled(0xFFFFFF, 0xFA7D00)), ("Note", "note", Filled(0xFFFFCC, 0x000000) with { Border = C(0xB2B2B2) }),
            ("Output", "output", Filled(0xF2F2F2, 0x3F3F3F) with { Bold = true, Border = C(0x3F3F3F) }), ("Warning Text", "warning", Filled(0xFFFFFF, 0xFF0000)));
        Group("titles",
            ("Heading 1", "heading1", new TextLook(Size: 14, Bold: true, Color: ink, Fill: Rgba.White)), ("Heading 2", "heading2", new TextLook(Size: 13, Bold: true, Color: ink, Fill: Rgba.White)), ("Heading 3", "heading3", new TextLook(Bold: true, Color: ink, Fill: Rgba.White)),
            ("Heading 4", "heading4", new TextLook(Bold: true, Color: ink, Fill: Rgba.White)), ("Title", "title", new TextLook(theme.MajorLatin, 16, Color: ink, Fill: Rgba.White)), ("Total", "total", new TextLook(Bold: true, Color: Rgba.Black, Fill: Rgba.White, Border: accent)));
        foreach (var (percent, tint) in new[] { (20, 0.8), (40, 0.6), (60, 0.4), (0, 0.0) })
            for (var a = 1; a <= 6; a++)
            {
                var color = theme.Color("accent" + a) ?? Rgba.Black;
                var name = (percent == 0 ? "" : percent.ToString(CultureInfo.InvariantCulture) + "% - ") + "Accent" + a;
                var fill = ColorMath.ExcelTint(color, tint);
                Add("themed", name, (percent == 0 ? "" : percent.ToString(CultureInfo.InvariantCulture) + "% — ") + labels["color.accent" + a], new TextLook(Fill: fill, Color: percent is 20 or 40 ? Rgba.Black : Rgba.White));
            }
        Group("numbers", ("Comma", "comma", Paper()), ("Comma [0]", "comma0", Paper()), ("Currency", "currency", Paper()), ("Currency [0]", "currency0", Paper()), ("Percent", "percent", Paper()));
        return list;

        static Rgba C(uint rgb) => new(rgb | 0xFF000000);
        static TextLook Filled(uint fill, uint text) => new(Fill: C(fill), Color: C(text));
        static TextLook Paper() => new(Fill: Rgba.White, Color: Rgba.Black);

        void Group(string heading, params (string Name, string Key, TextLook Look)[] styles)
        {
            foreach (var (name, key, look) in styles) Add(heading, name, labels["cellstyle." + key], look);
        }

        void Add(string heading, string name, string label, TextLook look) => list.Add(new RibbonChoice(name, label, look) { Heading = labels["cellstyle.heading." + heading] });
    }
}
