using System.Text;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Tests.Sheet;
using BetterNotepad.OpenDocument;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;

namespace BetterNotepad.Office.Tests.OpenDocument;

/// <summary>Workbooks written as OpenDocument and read again.</summary>
public class SheetWritingTests
{
    private static ForeignResult Write(byte[] xlsx, ForeignFormat format = ForeignFormat.Ods, string? password = null) => new OpenDocumentConverter().Write(format, xlsx, new ForeignOptions { Password = password, Polish = true });

    private static IEnumerable<string> Workbooks => SheetCorpus.Files.Concat(SheetCorpus.Root is { } root && Directory.Exists(Path.Combine(root, "xlsb")) ? Directory.GetFiles(Path.Combine(root, "xlsb"), "x*.xlsx") : []);

    [Fact]
    public void Workbooks_come_back_with_their_cells()
    {
        if (SheetCorpus.Root is null) return;
        var report = new StringBuilder();
        int cells = 0, different = 0, formulas = 0, changed = 0, looks = 0, otherLooks = 0;
        var folder = Directory.CreateDirectory(Path.Combine(SheetCorpus.Root, "odf-ours-sheets")).FullName;
        foreach (var file in Workbooks)
        {
            var name = Path.GetFileNameWithoutExtension(file);
            var written = Write(File.ReadAllBytes(file));
            File.WriteAllBytes(Path.Combine(folder, name + ".ods"), written.Bytes);
            report.Append($"{name}: {written.Bytes.Length} bytes; not kept: {string.Join(", ", written.Losses.Select(static l => $"{l.Kind} {l.Count}"))}\n");
            using var before = SheetCorpus.Open(file);
            using var after = SheetCorpus.Open(OfficePackage.Open(new OpenDocumentConverter().Read(ForeignFormat.Ods, written.Bytes, new ForeignOptions { Polish = true }).Bytes));
            Assert.Equal(before.Sheets.Select(static s => (s.Name, s.Visibility != SheetVisibility.Visible)), after.Sheets.Select(static s => (s.Name, s.Visibility != SheetVisibility.Visible)));
            foreach (var (a, b) in before.Sheets.Zip(after.Sheets))
            {
                a.EnsureLoaded();
                b.EnsureLoaded();
                var left = 40;
                void Differ(CellRef at, string what)
                {
                    if (left-- > 0) report.Append($"  {a.Name} {at} {what}\n");
                }
                if (a.FormattedRange is not { } used) continue;
                a.ForEachCell(used, (in SheetCell c) =>
                {
                    cells++;
                    CellValue x = a.Value(c.Row, c.Column), y = b.Value(c.Row, c.Column);
                    if (x != y && !(x.Kind == ValueKind.Number && y.Kind == ValueKind.Number && Math.Abs(x.Number - y.Number) <= 1e-9 * Math.Max(1, Math.Abs(x.Number))) && !(x.IsEmpty && y is { Kind: ValueKind.Text, Text: "" }))
                    {
                        different++;
                        Differ(new CellRef(c.Row, c.Column), $"value {x} → {y}");
                    }
                    if (a.Formula(c.Row, c.Column) is var f && f != b.Formula(c.Row, c.Column))
                    {
                        changed++;
                        Differ(new CellRef(c.Row, c.Column), $"formula {f} → {b.Formula(c.Row, c.Column)}");
                    }
                    if (f is not null) formulas++;
                    looks++;
                    if (Look(before, a, c) is var one && Look(after, b, c) is var two && one != two)
                    {
                        otherLooks++;
                        Differ(new CellRef(c.Row, c.Column), $"look {one}\n      → {two}");
                    }
                });
                foreach (var (what, x, y) in new (string, object, object)[]
                {
                    ("merged", string.Join(' ', ((IEnumerable<CellRange>)a.Merges).OrderBy(static m => m.TopLeft)), string.Join(' ', ((IEnumerable<CellRange>)b.Merges).OrderBy(static m => m.TopLeft))), ("notes", a.Notes.Count, b.Notes.Count), ("drawings", ((IEnumerable<SheetDrawing>)a.Drawings).Count(static d => d.Kind is not (DrawingKind.Slicer or DrawingKind.Timeline)), b.Drawings.Count),
                    ("rules", a.Rules.Count, b.Rules.Count), ("checks", a.Validations.Count, b.Validations.Count), ("tables", a.Tables.Count, b.Tables.Count), ("filter", a.Filter?.Range.ToString() ?? "", b.Filter?.Range.ToString() ?? ""), ("sparklines", ((IEnumerable<SparklineGroup>)a.Sparklines).Sum(static g => g.Items.Count), ((IEnumerable<SparklineGroup>)b.Sparklines).Sum(static g => g.Items.Count)),
                    ("links", a.Hyperlinks.Count, b.Hyperlinks.Count), ("pane", a.View.Pane?.ToString() ?? "", b.View.Pane?.ToString() ?? ""), ("zoom", a.View.Zoom, b.View.Zoom), ("print area", string.Join(' ', (IEnumerable<CellRange>)a.PrintArea), string.Join(' ', (IEnumerable<CellRange>)b.PrintArea)),
                    ("title rows", a.PrintTitleRows?.ToString() ?? "", b.PrintTitleRows?.ToString() ?? ""), ("breaks", string.Join(' ', (IEnumerable<int>)a.Page.RowBreaks), string.Join(' ', (IEnumerable<int>)b.Page.RowBreaks)), ("header", a.Page.OddHeader ?? "", b.Page.OddHeader ?? ""), ("footer", a.Page.OddFooter ?? "", b.Page.OddFooter ?? ""),
                    ("page", (a.Page.Landscape, a.Page.FitToPage, Math.Round(a.Page.Left, 3), Math.Round(a.Page.Top, 3), Math.Round(a.Page.Bottom, 3), a.Page.Scale), (b.Page.Landscape, b.Page.FitToPage, Math.Round(b.Page.Left, 3), Math.Round(b.Page.Top, 3), Math.Round(b.Page.Bottom, 3), b.Page.Scale)),
                    ("widths", string.Join(' ', Enumerable.Range(0, 30).Select(a.ColumnPixels)), string.Join(' ', Enumerable.Range(0, 30).Select(b.ColumnPixels))), ("heights", string.Join(' ', Enumerable.Range(0, 60).Select(a.RowPixels)), string.Join(' ', Enumerable.Range(0, 60).Select(b.RowPixels))),
                    ("outline", string.Join(' ', Enumerable.Range(0, 60).Select(a.RowOutline)), string.Join(' ', Enumerable.Range(0, 60).Select(b.RowOutline))),
                })
                    if (!x.Equals(y)) report.Append($"  {a.Name} {what}: {x}\n      → {y}\n");
            }
            string Names(Workbook w) => string.Join("; ", ((IEnumerable<DefinedName>)w.Names).Where(static n => !n.IsBuiltIn).Select(static n => $"{n.Name}={n.Formula}").Order(StringComparer.Ordinal));
            if (Names(before) != Names(after)) report.Append($"  names {Names(before)}\n      → {Names(after)}\n");
        }
        report.Insert(0, $"{cells} cells: {different} other values, {otherLooks} other looks; {formulas} formulas: {changed} changed\n\n");
        File.WriteAllText(SheetCorpus.Output("ods-round.txt"), report.ToString());
        Assert.True(different <= cells / 1000, report.ToString()[..Math.Min(report.Length, 3000)]);
    }

    private static string Look(Workbook w, Worksheet s, in SheetCell c)
    {
        var x = w.Styles[s.StyleId(c.Row, c.Column)];
        string Color(SheetColor k) => w.Palette.Resolve(k) is { } r && r.Hex != "000000" ? r.Hex : "-";
        string Line(BorderLine l) => l.IsSet ? $"{l.Kind} {Color(l.Color)}" : "";
        var a = x.Alignment;
        return $"{x.Font.Name} {x.Font.Size} {(x.Font.Bold ? "b" : "")}{(x.Font.Italic ? "i" : "")}{(x.Font.Strike ? "s" : "")} {x.Font.Underline} {x.Font.Script} {Color(x.Font.Color)} | {(x.Fill.IsNone ? "" : Color(x.Fill.Foreground))} | {Line(x.Border.Left)},{Line(x.Border.Right)},{Line(x.Border.Top)},{Line(x.Border.Bottom)},{Line(x.Border.Diagonal)}"
            + $" | {a.Horizontal} {a.Vertical} {a.Rotation} {a.Indent} {(a.Wrap ? "wrap" : "")}{(a.ShrinkToFit ? "shrink" : "")} | {(x.Locked ? "" : "open")}{(x.FormulaHidden ? "hidden" : "")} | {s.Text(c.Row, c.Column).Text}";
    }

    /// <summary>Read, written and read again: the second workbook has to be the first.</summary>
    [Fact]
    public void Files_of_LibreOffice_come_back_the_same()
    {
        var report = new StringBuilder();
        foreach (var (name, make) in LibreSheets.All)
        {
            // a pivot table is made anew each time, by the program itself
            if (name == "lo-14-pivot") continue;
            var once = SheetCorpusTests.Convert(make().ToBytes()).Bytes;
            using OfficePackage a = OfficePackage.Open(once), b = OfficePackage.Open(SheetCorpusTests.Convert(Write(once).Bytes).Bytes);
            foreach (var part in a.PartNames.Where(static p => p.StartsWith("xl/worksheets/sheet", StringComparison.Ordinal) || p.StartsWith("xl/drawings/drawing", StringComparison.Ordinal) || p == "xl/workbook.xml" || p.StartsWith("xl/tables", StringComparison.Ordinal)))
            {
                string x = Plain(a.ReadText(part)), y = b.Exists(part) ? Plain(b.ReadText(part)) : "";
                if (x == y) continue;
                var at = x.Zip(y).TakeWhile(static p => p.First == p.Second).Count();
                report.Append($"{name} {part}\n  {x[Math.Max(0, at - 80)..Math.Min(x.Length, at + 260)]}\n  {y[Math.Max(0, at - 80)..Math.Min(y.Length, at + 260)]}\n");
            }
        }
        Assert.True(report.Length == 0, report.ToString());

        // ids are made anew; places above the cells are whole pixels in a workbook; a thousandth of a point is lost in margins; letters of shapes are said in full
        static string Plain(string xml)
        {
            xml = Regex.Replace(xml, @"\{[0-9A-F-]{36}\}| r:id=""rId\d+""", "");
            xml = Regex.Replace(xml, @"<xdr:(row|col)Off>\d+|<a:(off|ext) [^>]*>|<pivotCaches>.*</pivotCaches>|<a:rPr .*?</a:rPr>", "");
            return Regex.Replace(xml, @"\d+\.\d{4,}", static m => Math.Round(double.Parse(m.Value, System.Globalization.CultureInfo.InvariantCulture), 4).ToString(System.Globalization.CultureInfo.InvariantCulture));
        }
    }

    // ───────────── the words of the file ─────────────

    private static string Content(Action<WorkbookEditor, Worksheet> make, out IReadOnlyList<ForeignLoss> losses)
    {
        using var w = Workbook.New(SheetCulture.Polish);
        make(w.Editor, w.Sheets[0]);
        using var to = new MemoryStream();
        w.SaveTo(to);
        var r = Write(to.ToArray(), ForeignFormat.Fods);
        losses = r.Losses;
        return Encoding.UTF8.GetString(r.Bytes);
    }

    [Fact]
    public void Formulas_values_and_empty_rows_are_written_as_OpenDocument_says_them()
    {
        var xml = Content(static (e, s) =>
        {
            e.SetInput(s, 0, 0, "Zażółć  dwa");
            e.SetInput(s, 0, 1, "12,5");
            e.SetFormula(s, 0, 2, "SUM(A1:B2,$C$5)");
            e.SetFormula(s, 1, 0, "IF(A1<>\"\",{1,2;3,4},_xlfn.BETA.DIST(0.5,2,3,TRUE))");
            e.SetFormula(s, 1, 1, "SUM((A1,B1),A1:B2 B1:C2)");
            e.SetFormula(s, 1, 2, "SUM(A:A)+_xlfn.XLOOKUP(1,2:2,3:3)");
            e.SetInput(s, 1, 3, "2026-03-14");
            e.SetFormula(s, 1, 4, "1/0");
            e.Merge(s, new CellRange(3, 0, 4, 1));
            e.SetNote(s, new CellRef(5, 5), "uwaga\ndruga", "Jan");
        }, out var losses);
        Assert.Empty(losses);
        foreach (var part in new[]
                 {
                     "calcext:value-type=\"string\"><text:p>Zażółć <text:s/>dwa</text:p>", "office:value-type=\"float\" office:value=\"12.5\" calcext:value-type=\"float\"><text:p>12,5</text:p>", "table:formula=\"of:=SUM([.A1:.B2];[.$C$5])\"",
                     "table:formula=\"of:=IF([.A1]&lt;&gt;&quot;&quot;;{1;2|3;4};BETADIST(0.5;2;3;0;1;TRUE))\"", "of:=SUM(([.A1]~[.B1]);[.A1:.B2]![.B1:.C2])", "of:=SUM([.A$1:.A$1048576])+COM.MICROSOFT.XLOOKUP(1;[.$A2:.$XFD2];[.$A3:.$XFD3])", "office:date-value=\"2026-03-14\"",
                     "office:value-type=\"string\" office:string-value=\"\" calcext:value-type=\"error\"><text:p>#DIV/0!</text:p>", "<table:table-cell table:number-columns-spanned=\"2\" table:number-rows-spanned=\"2\"/><table:covered-table-cell/>",
                     "<dc:creator>Jan</dc:creator><text:p><text:span text:style-name=\"T1\">uwaga</text:span></text:p><text:p><text:span text:style-name=\"T1\">druga</text:span></text:p></office:annotation>", "table:number-rows-repeated=\"1048570\"><table:table-cell table:number-columns-repeated=\"16384\"/></table:table-row></table:table>",
                 }) Assert.Contains(part, xml);
        // every row is there exactly once
        var rows = OdfXml.Parse(xml).Root.Descendant("table:table")!.ChildrenNamed("table:table-row").Sum(static r => r.Int("table:number-rows-repeated") ?? 1);
        Assert.Equal(1048576, rows);
    }

    /// <summary>For slicers Excel keeps a box with words for its older versions: that is no shape of the user.</summary>
    [Fact]
    public void Boxes_that_stand_for_slicers_are_not_written()
    {
        var xlsx = OfficePackage.Open(SheetCorpusTests.Convert(LibreSheets.Shapes().ToBytes()).Bytes);
        var part = xlsx.PartNames.First(static p => p.StartsWith("xl/drawings/drawing", StringComparison.Ordinal));
        var xml = xlsx.ReadText(part);
        var shape = Regex.Match(xml, "<xdr:sp .*?</xdr:sp>", RegexOptions.Singleline).Value;
        var frame = "<xdr:graphicFrame macro=\"\"><a:graphic><a:graphicData uri=\"x\"><sle:slicer xmlns:sle=\"http://schemas.microsoft.com/office/drawing/2010/slicer\" name=\"A\"/></a:graphicData></a:graphic></xdr:graphicFrame>";
        xlsx.SetText(part, xml.Replace(shape, $"<mc:AlternateContent xmlns:mc=\"{Office.Xml.Namespaces.Mc}\" xmlns:sle15=\"http://schemas.microsoft.com/office/drawing/2012/slicer\"><mc:Choice Requires=\"sle15\">{frame}</mc:Choice><mc:Fallback>{shape}</mc:Fallback></mc:AlternateContent>"));
        var written = Encoding.UTF8.GetString(Write(xlsx.ToBytes(), ForeignFormat.Fods).Bytes);
        Assert.DoesNotContain("Tekst w środku", written);
        Assert.Contains("Obraz 1", written);
    }

    [Fact]
    public void Protected_files_and_templates()
    {
        using var w = Workbook.New(SheetCulture.Polish);
        w.Editor.SetInput(w.Sheets[0], 0, 0, "tajne");
        using var to = new MemoryStream();
        w.SaveTo(to);
        var file = Write(to.ToArray(), ForeignFormat.Ods, "hasło").Bytes;
        Assert.Equal(ForeignProblem.Encrypted, Assert.Throws<ForeignException>(() => SheetCorpusTests.Convert(file)).Problem);
        using var again = SheetCorpus.Open(OfficePackage.Open(SheetCorpusTests.Convert(file, password: "hasło").Bytes));
        again.Sheets[0].EnsureLoaded();
        Assert.Equal("tajne", again.Sheets[0].Value(0, 0).Text);
        Assert.True(OdfPackage.Open(Write(to.ToArray(), ForeignFormat.Ots).Bytes).IsTemplate);
    }

    [Fact]
    public void Pivot_tables_come_back_with_their_groups()
    {
        using var w = Workbook.New(SheetCulture.Polish);
        var (s, e) = (w.Sheets[0], w.Editor);
        string[] heads = ["Data", "Towar", "Sztuk", "Cena"];
        for (var c = 0; c < 4; c++) e.SetValue(s, 0, c, CellValue.Of(heads[c]));
        for (var r = 1; r <= 40; r++)
        {
            e.SetInput(s, r, 0, new DateTime(2025, 1, 5).AddDays(r * 17).ToString("yyyy-MM-dd"));
            e.SetValue(s, r, 1, CellValue.Of(r % 3 == 0 ? "Nit" : r % 3 == 1 ? "Śruba" : "Kołek"));
            e.SetValue(s, r, 2, CellValue.Of(r));
            e.SetValue(s, r, 3, CellValue.Of(r * 2.5));
        }
        e.AddSheet(1);
        var source = new PivotRangeSource(s.Name, new CellRange(0, 0, 40, 3));
        var t = e.CreatePivot(source, w.Sheets[1], new CellRef(3, 1), static x => x.Place(0, PivotAxis.Row).AddValue(2).AddValue(3, -1, PivotFunction.Average, "Średnio").Place(1, PivotAxis.Page), "Raport");
        e.GroupPivotDates(t, 0, new PivotDateGrouping(0, PivotDateUnits.Quarters | PivotDateUnits.Years, 0, 0));
        t = w.Pivot(t.Key)!.Table;
        e.SetPivot(t.SelectPage(1, 0).SetForm(PivotForm.Tabular));
        using var to = new MemoryStream();
        w.SaveTo(to);
        var r1 = Write(to.ToArray());
        Assert.Empty(r1.Losses);
        using var again = SheetCorpus.Open(OfficePackage.Open(new OpenDocumentConverter().Read(ForeignFormat.Ods, r1.Bytes, new ForeignOptions { Polish = true }).Bytes));
        again.Sheets[1].EnsureLoaded();
        Assert.Equal(w.Sheets[1].ToCsv(';'), again.Sheets[1].ToCsv(';'));
        var back = Assert.Single(again.PivotTables).Table;
        Assert.Equal("Raport", back.Name);
        Assert.Equal(2, ((IEnumerable<PivotCacheField>)back.Cache.Fields).Count(static f => f.Group is PivotDateGrouping));
        Assert.Equal(["Suma z Sztuk", "Średnio"], ((IEnumerable<PivotValueField>)back.ValueFields).Select(static v => v.Name));
    }

    /// <summary>Excel opens no .ods with a key at all: a protected sheet yes, one with a password no.</summary>
    [Fact]
    public void Passwords_of_sheets_stay_with_the_files_they_come_from()
    {
        var own = Write(SheetCorpusTests.Convert(LibreSheets.Protected().ToBytes()).Bytes, ForeignFormat.Fods);
        Assert.Empty(own.Losses);
        Assert.Contains("table:protection-key=\"W6ph5Mm5Pz8GgiULbPgzG37mj9g=\"", Encoding.UTF8.GetString(own.Bytes));
        var xml = Content(static (e, s) => e.SetProtection(s, new SheetProtection { Enabled = true }.WithPassword("hasło")), out var losses);
        Assert.Equal([LossKind.ProtectionPassword], losses.Select(static l => l.Kind));
        Assert.Contains("table:protected=\"true\"", xml);
        Assert.DoesNotContain("protection-key", xml);
    }

    [Fact]
    public void Names_in_a_hostile_package_stay_where_they_are()
    {
        // a picture whose part is named to break out of an attribute and of the folder
        var once = OfficePackage.Open(SheetCorpusTests.Convert(LibreSheets.Shapes().ToBytes()).Bytes);
        var picture = once.PartNames.First(static p => p.StartsWith("xl/media/", StringComparison.Ordinal));
        var drawing = once.PartNames.First(static p => p.StartsWith("xl/drawings/drawing", StringComparison.Ordinal));
        once.SetPart("xl/media/x.p\"><evil", once.ReadBytes(picture), "image/png");
        var id = once.AddRel(drawing, "image", "xl/media/x.p\"><evil");
        once.SetText(drawing, Regex.Replace(once.ReadText(drawing), "r:embed=\"[^\"]*\"", $"r:embed=\"{id}\""));
        var written = OdfPackage.Open(Write(once.ToBytes()).Bytes);
        Assert.All(written.PartNames, static n => Assert.Matches("^[A-Za-z0-9 ._/-]+$", n));
        Assert.DoesNotContain("evil", Encoding.UTF8.GetString(written.Read("content.xml")));
    }

    [Fact]
    public void Large_sheets_are_quick()
    {
        if (SheetCorpus.Files.FirstOrDefault(static f => f.EndsWith("13-big.xlsx", StringComparison.Ordinal)) is not { } file) return;
        var bytes = File.ReadAllBytes(file);
        var report = new StringBuilder();
        for (var i = 0; i < 4; i++)
        {
            var time = System.Diagnostics.Stopwatch.StartNew();
            var ods = Write(bytes).Bytes;
            var written = time.ElapsedMilliseconds;
            time.Restart();
            SheetCorpusTests.Convert(ods);
            report.Append($"written in {written} ms, read in {time.ElapsedMilliseconds} ms\n");
        }
        File.WriteAllText(SheetCorpus.Output("ods-speed.txt"), report.ToString());
    }
}
