using System.Text;
using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;

namespace BetterNotepad.Office.Tests.Sheet;

/// <summary>
/// The built-in styles of tables and pivot tables against what Excel shows. Without the folder BN_STYLES (files written here, looked at
/// by Excel, see the script that belongs to it) nothing is compared.
/// </summary>
public class StyleTruthTests
{
    private static readonly string? Folder = Environment.GetEnvironmentVariable("BN_STYLES") is { Length: > 0 } f ? f : null;

    /// <summary>Tables of 7 × 5 cells below each other; the second sheet has bands in columns and marked outer columns.</summary>
    [Fact]
    public void Write_a_workbook_with_all_table_styles()
    {
        if (Folder is null || File.Exists(Path.Combine(Folder, "tables.xlsx"))) return;
        using var w = Workbook.New(SheetCulture.English);
        w.Editor.AddSheet(1);
        for (var k = 0; k < 2; k++)
        {
            var s = w.Sheets[k];
            for (var i = 0; i < BuiltInTableStyles.Names.Count; i++)
            {
                var top = 1 + i * 9;
                for (var r = 0; r < 6; r++)
                    for (var c = 0; c < 5; c++) w.Editor.SetValue(s, top + r, 1 + c, r == 0 ? CellValue.Of("H" + c) : CellValue.Of(r * c));
                w.Editor.CreateTable(s, new CellRange(top, 1, top + 5, 5), hasHeader: true, BuiltInTableStyles.Names[i]);
                w.Editor.SetTotalsRow(s, s.Tables[i], true);
                w.Editor.SetTableLook(s, s.Tables[i], BuiltInTableStyles.Names[i], rowStripes: k == 0, columnStripes: k == 1, firstColumn: k == 1, lastColumn: k == 1);
            }
        }
        File.WriteAllBytes(Path.Combine(Folder, "tables.xlsx"), w.ToBytes());
    }

    /// <summary>Excel wrote every built-in style as a copy with all its definitions.</summary>
    [Fact]
    public void Definitions_are_those_of_Excel()
    {
        if (Folder is null || !File.Exists(Path.Combine(Folder, "definitions.xlsx"))) return;
        using var w = Workbook.Open(OfficePackage.Open(Path.Combine(Folder, "definitions.xlsx")), SheetCulture.English);
        var report = new StringBuilder();
        var wrong = new List<string>();
        foreach (var truth in w.Styles.TableStyles)
        {
            var name = truth.Name.Replace(" copy", "");
            var ours = (name.StartsWith("Table", StringComparison.Ordinal) ? BuiltInTableStyles.Get(name) : BuiltInPivotStyles.Get(name))!;
            var parts = new List<string>();
            foreach (var part in ((IEnumerable<TableStylePart>)truth.Parts).Select(x => x.Part).Union(((IEnumerable<TableStylePart>)ours.Parts).Select(x => x.Part)))
                if (truth[part] is var a && ours[part] is var b && (a?.Style != b?.Style || a?.Size != b?.Size)) parts.Add($"{part}\n   Excel {a?.Style}\n   ours  {b?.Style}");
            if (parts.Count == 0) continue;
            wrong.Add(name);
            report.Append($"{name}: {string.Join("\n  ", parts)}\n");
        }
        File.WriteAllText(Path.Combine(Folder, "definitions-report.txt"), $"{w.Styles.TableStyles.Count} styles, {wrong.Count} differ: {string.Join(", ", wrong)}\n{report}");
        Assert.True(w.Styles.TableStyles.Count == 144 && wrong.Count == 0, $"{wrong.Count} of {w.Styles.TableStyles.Count} styles");
    }

    /// <summary>One line per cell: file, sheet, style, cell, fill, font color, bold, then left, right, top and bottom line as style:weight:color.</summary>
    [Theory]
    [InlineData("tables")]
    [InlineData("pivots")]
    [InlineData("variants")]
    public void Cells_look_as_in_Excel(string name)
    {
        if (Folder is null || !File.Exists(Path.Combine(Folder, name + ".txt"))) return;
        using var w = Workbook.Open(OfficePackage.Open(Path.Combine(Folder, (name == "variants" ? "pivots" : name) + ".xlsx")), SheetCulture.English);
        foreach (var s in w.Sheets) s.EnsureLoaded();
        var report = new StringBuilder();
        var wrong = new Dictionary<string, int>();
        var cells = 0;
        foreach (var line in File.ReadLines(Path.Combine(Folder, name + ".txt")))
        {
            var p = line.Split('\t');
            var s = w.Sheet(p[0])!;
            var at = CellRef.Parse(p[2])!.Value;
            if (name != "tables")
            {
                // the style and what it applies to are set on the fly: 1 bands in rows, 2 in columns, 4 without marked labels, 8 without marked headings
                var (look, how) = (s.Pivots[0].Layout!, int.Parse(p[3], System.Globalization.CultureInfo.InvariantCulture));
                bool rows = (how & 1) != 0, columns = (how & 2) != 0, labels = (how & 4) == 0, headings = (how & 8) == 0;
                if (look.StyleName != p[1] || look.RowStripes != rows || look.ColumnStripes != columns || look.RowHeaders != labels || look.ColumnHeaders != headings)
                    s.Pivots = Seq<PivotArea>.Of([s.Pivots[0] with { Layout = look.With(p[1], rows, columns, labels, headings) }]);
            }
            cells++;
            string ours = Shown(w, s, at), truth = string.Join(' ', p[4..]);
            if (ours == truth) continue;
            wrong[p[1]] = wrong.GetValueOrDefault(p[1]) + 1;
            report.Append($"{p[1]} {p[0]} {p[2]} {p[3]}\n   Excel {truth}\n   ours  {ours}\n");
        }
        File.WriteAllText(Path.Combine(Folder, name + "-report.txt"), $"{cells} cells, {wrong.Values.Sum()} differ in {wrong.Count} styles: {string.Join(", ", wrong.Select(x => $"{x.Key} {x.Value}"))}\n{report}");
        Assert.True(wrong.Count == 0, $"{wrong.Values.Sum()} of {cells} cells in {wrong.Count} styles");
    }

    /// <summary>
    /// A few of the cells Excel was asked about, for every run: a pivot table at B4 with two columns of labels, two rows of names above
    /// the values, and subtotals and totals both ways. Fill, font color, bold, and the lines left, right, top, bottom.
    /// </summary>
    private static readonly (string Style, string Cell, string Look)[] Known =
    [
        ("PivotStyleLight9", "B4", "- 000000 1 Medium:156082 - Medium:156082 Thin:FFFFFF"),
        ("PivotStyleLight9", "C5", "- 000000 1 - Thin:156082 Thin:FFFFFF Thin:FFFFFF"),
        ("PivotStyleLight9", "B6", "- 000000 1 Medium:156082 - Thin:FFFFFF Medium:156082"),
        ("PivotStyleLight9", "D5", "- 000000 1 Thin:156082 - Thin:FFFFFF Thin:C0E6F5"),
        ("PivotStyleLight9", "H6", "- 000000 1 - - Thin:C0E6F5 Medium:156082"),
        ("PivotStyleLight9", "AA5", "- 000000 1 - - Thin:FFFFFF Thin:FFFFFF"),
        ("PivotStyleLight9", "AB6", "- 000000 1 - Medium:156082 Thin:FFFFFF Medium:156082"),
        ("PivotStyleLight9", "B7", "C0E6F5 000000 1 - - Medium:156082 Thin:C0E6F5"),
        ("PivotStyleLight9", "B8", "C0E6F5 000000 1 - - Thin:C0E6F5 Thin:C0E6F5"),
        ("PivotStyleLight9", "C8", "- 104861 0 - Thin:156082 Thin:C0E6F5 Thin:C0E6F5"),
        ("PivotStyleLight9", "D8", "- 104861 0 Thin:156082 - Thin:C0E6F5 Thin:C0E6F5"),
        ("PivotStyleLight9", "AA8", "- 104861 0 - - Thin:C0E6F5 Thin:C0E6F5"),
        ("PivotStyleLight9", "B10", "C0E6F5 000000 1 - - Thin:83CCEB Thin:83CCEB"),
        ("PivotStyleLight9", "AB10", "C0E6F5 000000 1 - - Thin:83CCEB Thin:83CCEB"),
        ("PivotStyleLight9", "B23", "- 000000 1 Medium:156082 - Medium:156082 Medium:156082"),
        ("PivotStyleLight9", "AB23", "- 000000 1 - Medium:156082 Medium:156082 Medium:156082"),
        ("PivotStyleMedium2", "B4", "104861 FFFFFF 1 - - - Thin:104861"),
        ("PivotStyleMedium2", "C5", "104861 FFFFFF 1 - - Thin:104861 Thin:104861"),
        ("PivotStyleMedium2", "B6", "104861 FFFFFF 0 - - Thin:104861 Thin:C0E6F5"),
        ("PivotStyleMedium2", "D5", "104861 FFFFFF 0 - - Thin:104861 Thin:104861"),
        ("PivotStyleMedium2", "H6", "104861 FFFFFF 0 - - Thin:104861 Thin:C0E6F5"),
        ("PivotStyleMedium2", "AA5", "104861 FFFFFF 0 - - Thin:104861 Thin:104861"),
        ("PivotStyleMedium2", "AB6", "104861 FFFFFF 0 - - Thin:104861 Thin:C0E6F5"),
        ("PivotStyleMedium2", "B7", "44B3E1 FFFFFF 0 - - Thin:C0E6F5 Thin:44B3E1"),
        ("PivotStyleMedium2", "B8", "44B3E1 FFFFFF 0 - - Thin:44B3E1 Thin:44B3E1"),
        ("PivotStyleMedium2", "C8", "- 000000 0 - - Thin:C0E6F5 Thin:C0E6F5"),
        ("PivotStyleMedium2", "D8", "- 000000 0 - - Thin:C0E6F5 Thin:C0E6F5"),
        ("PivotStyleMedium2", "AA8", "- 000000 0 - - Thin:C0E6F5 Thin:C0E6F5"),
        ("PivotStyleMedium2", "B10", "44B3E1 FFFFFF 1 - - Thin:C0E6F5 Thin:C0E6F5"),
        ("PivotStyleMedium2", "AB10", "44B3E1 FFFFFF 1 - - Thin:C0E6F5 Thin:C0E6F5"),
        ("PivotStyleMedium2", "B23", "- 000000 1 - - Double:104861 -"),
        ("PivotStyleMedium2", "AB23", "- 000000 1 - - Double:104861 -"),
        ("PivotStyleDark16", "B4", "000000 FFFFFF 1 - - - -"),
        ("PivotStyleDark16", "C5", "000000 FFFFFF 1 - - - -"),
        ("PivotStyleDark16", "B6", "000000 FFFFFF 1 - - - -"),
        ("PivotStyleDark16", "D5", "000000 FFFFFF 1 - - - Thin:44B3E1"),
        ("PivotStyleDark16", "H6", "000000 FFFFFF 1 - Thin:44B3E1 Thin:44B3E1 -"),
        ("PivotStyleDark16", "AA5", "104861 FFFFFF 1 Thin:44B3E1 Thin:44B3E1 Thin:44B3E1 Thin:44B3E1"),
        ("PivotStyleDark16", "AB6", "000000 FFFFFF 1 Thin:44B3E1 - - -"),
        ("PivotStyleDark16", "B7", "104861 FFFFFF 1 - - - -"),
        ("PivotStyleDark16", "B8", "104861 FFFFFF 1 - - - -"),
        ("PivotStyleDark16", "C8", "156082 C0E6F5 0 - - - -"),
        ("PivotStyleDark16", "D8", "156082 C0E6F5 0 - - - -"),
        ("PivotStyleDark16", "AA8", "104861 C0E6F5 0 Thin:44B3E1 Thin:44B3E1 - -"),
        ("PivotStyleDark16", "B10", "156082 FFFFFF 1 - - - -"),
        ("PivotStyleDark16", "AB10", "156082 FFFFFF 1 Thin:44B3E1 - - -"),
        ("PivotStyleDark16", "B23", "000000 FFFFFF 1 - - - -"),
        ("PivotStyleDark16", "AB23", "000000 FFFFFF 1 Thin:44B3E1 - - -"),
    ];

    [Fact]
    public void Parts_of_a_pivot_table_look_as_in_Excel()
    {
        using var w = Workbook.New(SheetCulture.English);
        w.Active.EnsureLoaded(); // or loading would take away what is put in below
        // the colors of the workbook Excel was asked with
        var colors = string.Concat("dk1 000000 lt1 FFFFFF dk2 0E2841 lt2 E8E8E8 accent1 156082 accent2 E97132 accent3 196B24 accent4 0F9ED5 accent5 A02B93 accent6 4EA72E".Split(' ').Chunk(2).Select(c => $"<a:{c[0]}><a:srgbClr val=\"{c[1]}\"/></a:{c[0]}>"));
        w.Palette = new Palette(BetterNotepad.Office.Drawing.Theme.Parse(BetterNotepad.Office.Xml.XmlParser.Parse($"<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:themeElements><a:clrScheme name=\"x\">{colors}</a:clrScheme></a:themeElements></a:theme>")));
        PivotLookLine Data(int level) => new(PivotLookKind.Data, level);
        PivotLookLine[] Groups(int count) => [.. Enumerable.Range(0, 4).SelectMany(_ => (PivotLookLine[])[Data(0), .. Enumerable.Repeat(Data(1), count - 1), new PivotLookLine(PivotLookKind.Subtotal, 0)]), new PivotLookLine(PivotLookKind.Grand, 0)];
        var layout = new PivotLayout { RowHeaders = true, ColumnHeaders = true, LastColumn = true, HeaderRows = 3, FirstHeaderRow = 1, LabelColumns = 2, Rows = Groups(3), Columns = Groups(5) };
        foreach (var (style, cell, look) in Known)
        {
            w.Active.Pivots = Seq<PivotArea>.Of([new PivotArea("p", CellRange.Parse("B4:AB23")!.Value) { Layout = layout.With(style, false, false, true, true) }]);
            Assert.Equal((style, cell, look), (style, cell, Shown(w, w.Active, CellRef.Parse(cell)!.Value)));
        }
    }

    private static string Shown(Workbook w, Worksheet s, CellRef at)
    {
        var x = s.Look(at.Row, at.Column).Style;
        CellStyle? Next(int row, int column) => at.Row + row >= 0 && at.Column + column >= 0 ? s.Look(at.Row + row, at.Column + column).Style : null;
        return $"{(x.Fill.IsNone ? "-" : Color(x.Fill.Foreground))} {(x.Font.Color.IsSet ? Color(x.Font.Color) : "000000")} {(x.Font.Bold ? 1 : 0)} "
            + $"{Line(x.Border.Left, Next(0, -1)?.Border.Right)} {Line(x.Border.Right, Next(0, 1)?.Border.Left)} {Line(x.Border.Top, Next(-1, 0)?.Border.Bottom)} {Line(x.Border.Bottom, Next(1, 0)?.Border.Top)}";

        string Color(SheetColor c) => w.Palette.Resolve(c) is { } v ? $"{v.R:X2}{v.G:X2}{v.B:X2}" : "000000";

        string Line(BorderLine own, BorderLine? other)
        {
            var o = other ?? default;
            var l = CellBorder.Stronger(own.Kind, w.Palette.Resolve(own.Color) ?? default, o.Kind, w.Palette.Resolve(o.Color) ?? default) ? own : o;
            return l.IsSet ? $"{l.Kind}:{Color(l.Color)}" : "-";
        }
    }
}
