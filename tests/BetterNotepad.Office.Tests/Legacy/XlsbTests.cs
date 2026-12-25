using System.Diagnostics;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Legacy;
using BetterNotepad.Office.Legacy.ExcelBinary;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Protection;
using BetterNotepad.Office.Tests.Sheet;
using BetterNotepad.Sheet;

namespace BetterNotepad.Office.Tests.Legacy;

/// <summary>Binary workbooks (.xlsb): small ones made here, and those Excel wrote next to an .xlsx of the same workbook.</summary>
public class XlsbTests
{
    private static readonly string? Files = SheetCorpus.Root is { } root && Directory.Exists(Path.Combine(root, "xlsb")) ? Path.Combine(root, "xlsb") : null;

    static XlsbTests() => FormatConverter.RegisterOwn();

    private static ForeignResult Convert(byte[] file, string? password = null) => FormatConverter.ConvertHere(new WorkerRequest(false, ForeignFormat.Xlsb, file, new ForeignOptions { Password = password }));

    private static Workbook Open(byte[] file, string? password = null) => SheetCorpus.Open(OfficePackage.Open(Convert(file, password).Bytes));

    private static Worksheet First(Workbook w)
    {
        var s = w.Sheet("Dane")!;
        s.EnsureLoaded();
        return s;
    }

    [Fact]
    public void Cells_and_formats_are_read()
    {
        using var w = Open(MicroXlsb.Build());
        var s = First(w);
        Assert.Equal("Zażółć gęślą jaźń", s.Value(0, 0).Text);
        Assert.Equal("raz dwa", s.Value(0, 1).Text);
        Assert.Equal(" wpisany <tekst> ", s.Value(0, 2).Text);
        Assert.Equal(12.34, s.Value(0, 3).Number);
        Assert.Equal("PRAWDA", s.Text(0, 4).Text);
        Assert.Equal("#N/D", s.Text(0, 5).Text);
        Assert.Equal("1 234,50 zł", s.Text(1, 0).Text.Replace('\u00A0', ' '));
        Assert.Equal(-7, s.Value(1, 1).Number);
        Assert.True(s.Style(1, 0).Font.Bold);
        Assert.Equal(1, s.Merges.Count);
    }

    [Fact]
    public void Formulas_are_written_as_Excel_shows_them()
    {
        using var package = OfficePackage.Open(Convert(MicroXlsb.Build()).Bytes);
        var xml = package.ReadText("xl/worksheets/sheet1.xml");
        foreach (var expected in new[]
                 {
                     "<f>SUM(A2:B2)</f>", "<f ca=\"1\">'Drugi arkusz''s'!$B$2*Stawka</f>", "<f>_xlfn.TEXTJOIN(\"-\",TRUE,{\"a\",\"b\";1.5,#N/A})</f>", "<f>Tabela[[#Headers],[Ile '[szt.']]]</f>",
                     "<f t=\"shared\" ref=\"A3:A5\" si=\"0\">A2+$A$1</f>", "<f t=\"shared\" si=\"0\"/>", "<f t=\"array\" ref=\"C3:C5\">A3:A5*2</f>",
                     // over the upper edge: every cell has its own
                     "<f>B1048576</f>", "<f>B1</f>", "<f>B2</f>",
                 }) Assert.Contains(expected, xml);
        Assert.Contains("<definedName name=\"Stawka\">'Drugi arkusz''s'!$B$2</definedName>", package.ReadText("xl/workbook.xml"));
        Assert.DoesNotContain("<definedName name=\"_xlfn", package.ReadText("xl/workbook.xml"));
        Assert.Contains("state=\"hidden\"", package.ReadText("xl/workbook.xml"));
    }

    [Fact]
    public void Rules_checks_and_links_are_written_for_their_cells()
    {
        using var package = OfficePackage.Open(Convert(MicroXlsb.Build()).Bytes);
        var xml = package.ReadText("xl/worksheets/sheet1.xml");
        Assert.Contains("<conditionalFormatting sqref=\"B2:B6\"><cfRule type=\"cellIs\" operator=\"greaterThan\" dxfId=\"0\" priority=\"1\" stopIfTrue=\"1\"><formula>A2</formula></cfRule></conditionalFormatting>", xml);
        Assert.Contains("<dataValidation type=\"list\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" errorTitle=\"Zły\" prompt=\"Wybierz\" sqref=\"A9:A10\"><formula1>'Drugi arkusz''s'!$A$2:$A$3</formula1>", xml);
        Assert.Contains("<hyperlink ref=\"A1\" location=\"Dane!B2\" display=\"tam\"/>", xml);
        Assert.Contains("<dxf><font><b/></font><fill><patternFill><bgColor rgb=\"FFFFFF00\"/></patternFill></fill></dxf>", package.ReadText("xl/styles.xml"));
        var table = package.ReadText("xl/tables/table1.xml");
        Assert.Contains("displayName=\"Tabela\" ref=\"A1:B2\"", table);
        Assert.Contains("<tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts>", package.ReadText("xl/worksheets/sheet2.xml"));
    }

    [Fact]
    public void Macros_stay_behind_and_are_named()
    {
        Assert.Empty(Convert(MicroXlsb.Build()).Losses);
        var r = Convert(MicroXlsb.Build(macros: true));
        Assert.Equal([new ForeignLoss(LossKind.Macros)], r.Losses);
        using var package = OfficePackage.Open(r.Bytes);
        Assert.DoesNotContain(package.PartNames, p => p.EndsWith(".bin", StringComparison.OrdinalIgnoreCase));
        foreach (var part in package.PartNames) Assert.DoesNotContain("EVIL", Encoding.Latin1.GetString(package.ReadBytes(part)));
        Assert.DoesNotContain("macroEnabled", package.ReadText("[Content_Types].xml"));
    }

    [Fact]
    public void Protected_files_ask_for_their_password()
    {
        var file = OfficeCrypto.Encrypt(MicroXlsb.Build(), "zażółć");
        Assert.Equal(ForeignProblem.Encrypted, Assert.Throws<ForeignException>(() => Convert(file)).Problem);
        Assert.Equal(ForeignProblem.WrongPassword, Assert.Throws<ForeignException>(() => Convert(file, "zazolc")).Problem);
        using var w = Open(file, "zażółć");
        Assert.Equal(12.34, First(w).Value(0, 3).Number);
        // files Excel protects by itself open without a question
        using var own = Open(OfficeCrypto.Encrypt(MicroXlsb.Build(), OfficeCrypto.ExcelDefaultPassword));
        Assert.Equal(12.34, First(own).Value(0, 3).Number);
    }

    [Fact]
    public async Task The_converter_process_reads_them_too()
    {
        FormatConverter.WorkerProgram = Path.Combine(AppContext.BaseDirectory, "BetterNotepad.Office.LegacyHost.exe");
        var r = await FormatConverter.ReadAsync(ForeignFormat.Xlsb, MicroXlsb.Build(macros: true), new ForeignOptions());
        Assert.Equal(LossKind.Macros, Assert.Single(r.Losses).Kind);
        using var package = OfficePackage.Open(r.Bytes);
        Assert.True(package.Exists("xl/worksheets/sheet1.xml"));
    }

    [Fact]
    public void Other_files_are_refused()
    {
        Assert.Equal(ForeignProblem.Unsupported, Assert.Throws<ForeignException>(() => Convert("plain text"u8.ToArray())).Problem);
        var xlsx = OfficePackage.CreateEmpty();
        xlsx.SetText("xl/workbook.xml", "<workbook/>", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml");
        xlsx.AddRel("", "officeDocument", "xl/workbook.xml");
        Assert.Equal(ForeignProblem.Unsupported, Assert.Throws<ForeignException>(() => Convert(xlsx.ToBytes())).Problem);
        Assert.Equal(ForeignProblem.Damaged, Assert.Throws<ForeignException>(() => Convert(MicroXlsb.Build()[..700])).Problem);
    }

    [Fact]
    public void Damaged_parts_end_in_the_one_exception_and_soon()
    {
        var random = new Random(5);
        var files = new List<byte[]> { MicroXlsb.Build() };
        if (Files is not null)
            foreach (var name in new[] { "x1-formulas", "x2-rules", "x3-pivots", "06-filter-table", "07-conditional", "17-sparklines", "08-validation-comments", "03-styles" })
                if (Path.Combine(Files, name + ".xlsb") is var path && File.Exists(path)) files.Add(File.ReadAllBytes(path));
        int converted = 0, refused = 0;
        foreach (var file in files)
        {
            using var good = OfficePackage.Open(file);
            var parts = good.PartNames.Where(p => p.EndsWith(".bin", StringComparison.OrdinalIgnoreCase) && !p.Contains("binaryIndex")).ToArray();
            for (var run = 0; run < 60; run++)
            {
                using var bad = OfficePackage.Open(file);
                for (var n = random.Next(1, 4); n > 0; n--)
                {
                    var part = parts[random.Next(parts.Length)];
                    var data = bad.ReadBytes(part).ToArray();
                    if (data.Length == 0) continue;
                    if (random.Next(8) == 0) data = data[..random.Next(data.Length)];
                    for (var i = random.Next(1, 8); i > 0 && data.Length > 0; i--)
                        data[random.Next(data.Length)] = random.Next(4) switch { 0 => 0xFF, 1 => 0x7F, 2 => 0, _ => (byte)random.Next(256) };
                    bad.SetPart(part, data);
                }
                var time = Stopwatch.StartNew();
                try
                {
                    // what is accepted must be a workbook the reader takes, too
                    using var w = SheetCorpus.Open(OfficePackage.Open(Convert(bad.ToBytes()).Bytes));
                    foreach (var s in w.Sheets) (s as Worksheet)?.EnsureLoaded();
                    converted++;
                }
                catch (ForeignException e)
                {
                    Assert.Equal(ForeignProblem.Damaged, e.Problem);
                    refused++;
                }
                Assert.True(time.Elapsed.TotalSeconds < 20, $"took {time.Elapsed}");
            }
        }
        Assert.True(converted > 0 && refused > 0);
    }

    [Fact]
    public void Counts_no_file_can_keep_are_not_believed()
    {
        // half a billion areas, sheets, items
        foreach (var part in new[] { "xl/workbook.bin", "xl/worksheets/sheet1.bin" })
        {
            var r = new MicroXlsb.Records();
            r.Add(Brt.ExternSheet, MicroXlsb.I(500_000_000));
            r.Add(Brt.BeginConditionalFormatting, MicroXlsb.I(1), MicroXlsb.I(0), MicroXlsb.I(500_000_000));
            var file = MicroXlsb.Build(p => p[part] = [.. p[part], .. r.ToArray()]);
            Assert.Equal(ForeignProblem.Damaged, Assert.Throws<ForeignException>(() => Convert(file)).Problem);
        }
    }

    // ───────────── files of Excel ─────────────

    [Fact]
    public void Workbooks_of_Excel_show_what_Excel_shows()
    {
        if (Files is null) return;
        var report = new StringBuilder();
        int all = 0, same = 0;
        foreach (var file in Directory.GetFiles(Files, "*.xlsb").Order())
        {
            var name = Path.GetFileNameWithoutExtension(file);
            var truth = Path.Combine(SheetCorpus.Root!, "ref", name + "-xlsb", "cells.json");
            if (!File.Exists(truth)) continue;
            using var w = Open(File.ReadAllBytes(file));
            var (a, s, log) = CorpusTests.Compare(w, truth, Path.Combine(SheetCorpus.Root!, "ref", name, "cells.json") is var first && File.Exists(first) ? first : "");
            (all, same) = (all + a, same + s);
            report.Append($"{name}: {s} of {a}\n").Append(log);
        }
        report.Insert(0, $"{same} of {all} shown texts, widths and heights are equal\n\n");
        File.WriteAllText(SheetCorpus.Output("xlsb-cells.txt"), report.ToString());
        Assert.True(same >= all * 0.999, $"{same} of {all}");
    }

    /// <summary>Excel saved each workbook in both formats: values, formulas and formats must be the same.</summary>
    [Fact]
    public void The_same_workbook_in_both_formats_reads_the_same()
    {
        if (Files is null) return;
        var log = new StringBuilder();
        long cells = 0;
        var different = 0;
        foreach (var file in Directory.GetFiles(Files, "*.xlsb").Order())
        {
            var twin = Path.ChangeExtension(file, ".xlsx");
            if (!File.Exists(twin)) continue;
            using var mine = Open(File.ReadAllBytes(file));
            using var theirs = SheetCorpus.Open(twin);
            Assert.Equal(theirs.Sheets.Select(s => s.Name), mine.Sheets.Select(s => s.Name));
            foreach (var other in theirs.Sheets.OfType<Worksheet>())
            {
                var s = mine.Sheet(other.Name)!;
                s.EnsureLoaded();
                other.EnsureLoaded();
                Assert.Equal(other.UsedRange, s.UsedRange);
                if (other.UsedRange is not { } used) continue;
                for (var row = used.Top; row <= used.Bottom; row++)
                    for (var column = used.Left; column <= used.Right; column++)
                    {
                        cells++;
                        if (s.Value(row, column).ToString() == other.Value(row, column).ToString() && s.Formula(row, column) == other.Formula(row, column) && s.ArrayAt(row, column) == other.ArrayAt(row, column) && s.StyleId(row, column) == other.StyleId(row, column)) continue;
                        if (++different < 60) log.Append($"{Path.GetFileName(file)} {s.Name} {new CellRef(row, column)}: {s.Value(row, column)} {s.Formula(row, column)}, .xlsx {other.Value(row, column)} {other.Formula(row, column)}\n");
                    }
            }
        }
        File.WriteAllText(SheetCorpus.Output("xlsb-twins.txt"), $"{cells} cells, {different} different\n{log}");
        // Excel marks functions of the user that have the name of one of its own (_xludf.SUM); here they are that function
        Assert.True(different <= 1, log.ToString());
    }

    [Fact]
    public void A_protected_workbook_of_Excel_opens()
    {
        if (Files is null || !File.Exists(Path.Combine(Files, "protected-xlsb.xlsb"))) return;
        var file = File.ReadAllBytes(Path.Combine(Files, "protected-xlsb.xlsb"));
        Assert.Equal(ForeignProblem.Encrypted, Assert.Throws<ForeignException>(() => Convert(file)).Problem);
        using var w = Open(file, "test1234");
        Assert.NotNull(w.Sheets.OfType<Worksheet>().First());
    }
}
