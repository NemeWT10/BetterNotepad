using System.Diagnostics;
using System.Globalization;
using System.Text;
using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;

namespace BetterNotepad.Office.Tests.Sheet;

/// <summary>Opening a big sheet: correctness always, times into tests\output\sheet\speed.txt (they mean something only in Release on a quiet machine).</summary>
public class SpeedTests
{
    internal static byte[] BigFile(int rows, int columns, bool sharedFormulas = true)
    {
        var strings = new StringBuilder("<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"1\" uniqueCount=\"5000\">");
        for (var i = 0; i < 5000; i++) strings.Append(CultureInfo.InvariantCulture, $"<si><t>Customer number {i} &amp; sons</t></si>");
        strings.Append("</sst>");
        var sheet = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetViews><sheetView workbookViewId=\"0\"/></sheetViews><sheetFormatPr defaultRowHeight=\"15\"/><sheetData>");
        for (var r = 1; r <= rows; r++)
        {
            sheet.Append(CultureInfo.InvariantCulture, $"<row r=\"{r}\" spans=\"1:{columns}\">");
            for (var c = 0; c < columns; c++)
            {
                var at = CellRef.ColumnName(c) + r.ToString(CultureInfo.InvariantCulture);
                switch (c % 4)
                {
                    case 0: sheet.Append(CultureInfo.InvariantCulture, $"<c r=\"{at}\" t=\"s\"><v>{(r * 7 + c) % 5000}</v></c>"); break;
                    case 1: sheet.Append(CultureInfo.InvariantCulture, $"<c r=\"{at}\"><v>{r * 13 + c}</v></c>"); break;
                    case 2: sheet.Append(CultureInfo.InvariantCulture, $"<c r=\"{at}\"><v>{(r * 1.37 + c).ToString("R", CultureInfo.InvariantCulture)}</v></c>"); break;
                    default:
                        if (!sharedFormulas || c != 3) sheet.Append(CultureInfo.InvariantCulture, $"<c r=\"{at}\"><v>{r + 0.25}</v></c>");
                        else if (r == 1) sheet.Append(CultureInfo.InvariantCulture, $"<c r=\"{at}\"><f t=\"shared\" ref=\"D1:D{rows}\" si=\"0\">B1*C1</f><v>1</v></c>");
                        else sheet.Append(CultureInfo.InvariantCulture, $"<c r=\"{at}\"><f t=\"shared\" si=\"0\"/><v>{r}</v></c>");
                        break;
                }
            }
            sheet.Append("</row>");
        }
        sheet.Append("</sheetData><mergeCells count=\"1\"><mergeCell ref=\"N1:O2\"/></mergeCells></worksheet>");
        var p = OfficePackage.CreateEmpty();
        const string main = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
        p.SetText("xl/workbook.xml", "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets><sheet name=\"Big\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>", main + "sheet.main+xml");
        p.SetText("xl/worksheets/sheet1.xml", sheet.ToString(), main + "worksheet+xml");
        p.SetText("xl/sharedStrings.xml", strings.ToString(), main + "sharedStrings+xml");
        p.AddRel("", "officeDocument", "xl/workbook.xml");
        p.AddRel("xl/workbook.xml", "worksheet", "xl/worksheets/sheet1.xml");
        p.AddRel("xl/workbook.xml", "sharedStrings", "xl/sharedStrings.xml");
        return p.ToBytes();
    }

    [Fact]
    public async Task Big_sheet_opens_fast_and_small()
    {
        var full = Environment.GetEnvironmentVariable("BN_SPEED") is { Length: > 0 };
        int rows = full ? 100_000 : 5_000, columns = 12;
        var bytes = BigFile(rows, columns);
        var log = new StringBuilder($"{rows} rows x {columns} columns, file {bytes.Length / 1024} KB\n");
        for (var round = 0; round < (full ? 6 : 1); round++)
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            var before = GC.GetTotalMemory(true);
            var t = Stopwatch.StartNew();
            using var w = Workbook.Open(OfficePackage.Open(bytes), SheetCulture.English);
            var opened = t.Elapsed.TotalMilliseconds;
            double firstRows = 0;
            await w.LoadAsync(w.Active, p =>
            {
                if (firstRows == 0) firstRows = t.Elapsed.TotalMilliseconds;
            });
            var done = t.Elapsed.TotalMilliseconds;
            var s = w.Active;
            log.Append(CultureInfo.InvariantCulture, $"structure {opened:0.0} ms, first rows {firstRows:0.0} ms, all {done:0.0} ms, {(GC.GetTotalMemory(true) - before) / (double)(rows * columns):0.0} bytes per cell (cells and rows alone {s.Store.Bytes / (double)(rows * columns):0.0})\n");
            Assert.Equal("Customer number 7 & sons", s.Text(0, 0).Text);
            Assert.Equal(rows * 13 + 1, s.Value(rows - 1, 1).Number);
            Assert.Equal($"B{rows}*C{rows}", s.Formula(rows - 1, 3));
            Assert.Equal((rows * 1.37 + 2), s.Value(rows - 1, 2).Number);
            Assert.Equal(new CellRange(0, 0, rows - 1, columns - 1), s.UsedRange);
            Assert.Equal(1, s.Merges.Count);
            GC.KeepAlive(w);
        }
        await File.WriteAllTextAsync(SheetCorpus.Output("speed.txt"), log.ToString());
    }
}

/// <summary>Times of edits and saving in a big sheet (only with BN_SPEED; Release).</summary>
public class EditSpeedTests
{
    /// <summary>What a grid asks for on every drawing: the look of a screen full of cells in a table with bands and lines.</summary>
    [Fact]
    public void Look_of_a_screen_in_a_table()
    {
        if (Environment.GetEnvironmentVariable("BN_SPEED") is null) return;
        using var w = Workbook.New(SheetCulture.English);
        var s = w.Active;
        w.Editor.SetValue(s, 0, 0, CellValue.Of("A"));
        w.Editor.CreateTable(s, new CellRange(0, 0, 60, 29), hasHeader: true, "TableStyleMedium2");
        var best = double.MaxValue;
        for (var n = 0; n < 40; n++)
        {
            var t = System.Diagnostics.Stopwatch.StartNew();
            for (var r = 0; r < 60; r++)
                for (var c = 0; c < 30; c++) s.Look(r, c);
            best = Math.Min(best, t.Elapsed.TotalMilliseconds);
        }
        File.WriteAllText(SheetCorpus.Output("speed-look.txt"), FormattableString.Invariant($"1800 cells {best:0.00} ms"));
    }

    [Fact]
    public void Edits_in_a_big_sheet_are_quick()
    {
        if (Environment.GetEnvironmentVariable("BN_SPEED") is not { Length: > 0 }) return;
        var log = new StringBuilder("100000 rows x 12 columns, one of them formulas\n");
        using var w = Workbook.Open(OfficePackage.Open(SpeedTests.BigFile(100_000, 12)), SheetCulture.English);
        var (e, s) = (w.Editor, w.Active);
        s.EnsureLoaded();
        Time("nothing changed, save", () => w.ToBytes());
        Time("type a number (first edit reads the dependencies)", () => e.SetInput(s, 10, 1, "5"));
        Time("type a number", () => e.SetInput(s, 11, 1, "5"));
        Time("insert a row at the top (first: templates)", () => e.InsertRows(s, 5, 1));
        Time("insert a row at the top", () => e.InsertRows(s, 5, 1));
        Time("undo it", e.Undo);
        Time("type a number after that", () => e.SetInput(s, 11, 1, "7"));
        Time("delete a column", () => e.DeleteColumns(s, 8, 1));
        Time("bold for a column", () => e.ToggleBold(s, [new CellRange(0, 2, CellRef.MaxRows - 1, 2)], default));
        Time("sort by a column", () => e.Sort(s, new CellRange(0, 0, 100_000, 10), [new BetterNotepad.Sheet.SortKey(1, true)], hasHeader: false));
        Time("undo it", e.Undo);
        Time("filter", () =>
        {
            e.ToggleFilter(s, new CellRange(0, 0, 100_000, 10));
            e.SetFilterCriteria(s, null, 1, new CustomFilter(CompareOp.Greater, "500000"));
        });
        Time("save", () => w.UpdateParts());
        Time("write the package", () => w.WritePackage(Stream.Null));
        Time("type and save again", () =>
        {
            e.SetInput(s, 12, 1, "8");
            w.UpdateParts();
        });
        File.WriteAllText(SheetCorpus.Output("speed-edits.txt"), log.ToString());

        void Time(string what, Action run)
        {
            var before = GC.GetTotalMemory(false);
            var t = Stopwatch.StartNew();
            run();
            log.Append(CultureInfo.InvariantCulture, $"{t.Elapsed.TotalMilliseconds,8:0.0} ms  {(GC.GetTotalMemory(false) - before) / 1048576.0,7:0.0} MB  {what}\n");
        }
    }
}
