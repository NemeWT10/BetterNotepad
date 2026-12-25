using System.Text;
using BetterNotepad.Office.Legacy.ExcelBinary;
using BetterNotepad.Office.Package;

namespace BetterNotepad.Office.Tests.Legacy;

/// <summary>A small binary workbook built record by record: two sheets, a table, texts, formulas of every kind, rules, a macro project.</summary>
internal static class MicroXlsb
{
    private const string Type = "application/vnd.ms-excel.", Rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

    public static byte[] Build(Action<Dictionary<string, byte[]>>? change = null, bool macros = false)
    {
        var parts = new Dictionary<string, byte[]>
        {
            ["xl/workbook.bin"] = Workbook(), ["xl/worksheets/sheet1.bin"] = Sheet(), ["xl/worksheets/sheet2.bin"] = Second(), ["xl/styles.bin"] = Styles(),
            ["xl/sharedStrings.bin"] = Texts(), ["xl/tables/table1.bin"] = Table(),
        };
        change?.Invoke(parts);
        var p = OfficePackage.CreateEmpty();
        p.AddRel("", "officeDocument", "xl/workbook.bin");
        string[] types = ["sheet.binary.macroEnabled.main", "worksheet", "worksheet", "styles", "sharedStrings", "table"];
        foreach (var ((name, data), type) in parts.Zip(types)) p.SetPart(name, data, Type + type);
        p.AddRel("xl/workbook.bin", "worksheet", "xl/worksheets/sheet1.bin", id: "rId1");
        p.AddRel("xl/workbook.bin", "worksheet", "xl/worksheets/sheet2.bin", id: "rId2");
        p.AddRel("xl/workbook.bin", "styles", "xl/styles.bin", id: "rId3");
        p.AddRel("xl/workbook.bin", "sharedStrings", "xl/sharedStrings.bin", id: "rId4");
        p.AddRel("xl/worksheets/sheet2.bin", "table", "xl/tables/table1.bin", id: "rId1");
        if (macros)
        {
            p.SetPart("xl/vbaProject.bin", "EVILMACRO"u8.ToArray(), Type + "vbaProject");
            p.AddRel("xl/workbook.bin", "http://schemas.microsoft.com/office/2006/relationships/vbaProject", "xl/vbaProject.bin");
        }
        return p.ToBytes();
    }

    public static byte[] Workbook()
    {
        var r = new Records();
        r.Add(Brt.WbProp, I(0x10020), I(0), Text(""));
        r.Add(Brt.BundleSh, I(0), I(1), Text("rId1"), Text("Dane"));
        r.Add(Brt.BundleSh, I(1), I(2), Text("rId2"), Text("Drugi arkusz's"));
        r.Add(Brt.BeginExternals);
        r.Add(Brt.SupSelf);
        r.Add(Brt.ExternSheet, I(3), I(0, 1, 1), I(0, 0, 1), I(0, -1, -1));
        r.Add(Brt.EndExternals);
        r.Add(Brt.Name, I(0), [0], I(-1), Text("Stawka"), Formula([0x3A, .. S(0), .. I(1), .. S(1)]), I(-1));
        r.Add(Brt.Name, I(0x2000B), [0], I(-1), Text("_xlfn.TEXTJOIN"), Formula([0x1C, 0x1D]), I(-1), I(-1), I(-1), I(-1), I(-1));
        r.Add(Brt.CalcProp, I(191029), I(1), I(100), D(0.001), I(8), S(0x6A));
        return r.ToArray();
    }

    /// <summary>The cells of the first sheet: what the tests read back.</summary>
    public static byte[] Sheet()
    {
        var r = new Records();
        r.Add(Brt.WsDim, I(0, 5, 0, 5));
        r.Add(Brt.BeginSheetData);
        Row(r, 0);
        r.Add(Brt.CellIsst, Cell(0), I(0));
        r.Add(Brt.CellIsst, Cell(1), I(1));
        r.Add(Brt.CellSt, Cell(2), Text(" wpisany <tekst> "));
        r.Add(Brt.ShortRk, Look(0), I(1234 << 2 | 3)); // D1: hundredths
        r.Add(Brt.ShortBool, Look(0), [1]);
        r.Add(Brt.CellError, Cell(5), [0x2A]);
        Row(r, 1);
        r.Add(Brt.CellReal, Cell(0, 1), D(1234.5));
        r.Add(Brt.CellRk, Cell(1), I(-7 << 2 | 2));
        // SUM(A2:B2) with a space the author typed in front of B
        r.Add(Brt.FmlaNum, Cell(2), D(1227.5), S(0), Formula([0x25, .. I(1), .. I(1), .. S(0xC000), .. S(0xC001), 0x19, 0x10, 0, 0]));
        // 'Drugi arkusz''s'!$B$2*Stawka
        r.Add(Brt.FmlaNum, Cell(3), D(4), S(2), Formula([0x5A, .. S(0), .. I(1), .. S(1), 0x43, .. I(1), 0x05]));
        // TEXTJOIN("-",TRUE,{"a","b";1.5,#N/A})
        r.Add(Brt.FmlaString, Cell(4), Text("a-b"), S(0), Formula([0x23, .. I(2), 0x17, .. S(1), .. "-\0"u8, 0x1D, 1, 0x60, .. new byte[14], 0x42, 4, .. S(255)],
            [.. I(2), .. I(2), 1, .. S(1), .. "a\0"u8, 1, .. S(1), .. "b\0"u8, 0, .. D(1.5), 4, .. I(0x2A)]));
        // Tabela[[#Headers],[Ile '[szt.']]]
        r.Add(Brt.FmlaString, Cell(5), Text("x"), S(0), Formula([0x18, 0x19, .. S(0), .. S(1 | 2 << 2), .. I(7), .. S(1), .. S(1)]));
        // three cells with one formula: A2+$A$1, and one that reaches over the edge of the sheet
        for (var row = 2; row < 5; row++)
        {
            Row(r, row);
            r.Add(Brt.FmlaNum, Cell(0), D(row), S(0), Formula([1, .. I(2)], I(0)));
            if (row == 2) r.Add(Brt.ShrFmla, I(2, 4, 0, 0), Formula([0x4C, .. I(0xFFFFF), .. S(0xC000), 0x44, .. I(0), .. S(0), 0x03]));
            r.Add(Brt.FmlaNum, Cell(1), D(row), S(0), Formula([1, .. I(2)], I(1)));
            if (row == 2) r.Add(Brt.ShrFmla, I(2, 4, 1, 1), Formula([0x4C, .. I(0xFFFFD), .. S(0xC000)]));
            r.Add(Brt.FmlaNum, Cell(2), D(row), S(0), Formula([1, .. I(2)], I(2)));
            if (row == 2) r.Add(Brt.ArrFmla, I(2, 4, 2, 2), [0], Formula([0x65, .. I(2), .. I(4), .. S(0xC000), .. S(0xC000), 0x1E, 2, 0, 0x05]));
        }
        r.Add(Brt.EndSheetData);
        r.Add(Brt.MergeCell, I(6, 7, 0, 1));
        // cell value greater than the cell to its left
        r.Add(Brt.BeginConditionalFormatting, I(1), I(0), I(1), I(1, 5, 1, 1));
        r.Add(Brt.BeginCfRule, I(1), I(0), I(0), I(1), I(5), I(0), I(0), S(2), I(15), I(0), I(0), I(-1), Formula([0x4C, .. I(0), .. S(0xFFFF)]));
        r.Add(Brt.EndCfRule);
        r.Add(Brt.EndConditionalFormatting);
        r.Add(Brt.DVal, I(3 | 1 << 8 | 1 << 18 | 1 << 19), I(1), I(8, 9, 0, 0), Text("Zły"), I(-1), I(-1), Text("Wybierz"), Formula([0x3B, .. S(0), .. I(1), .. I(2), .. S(0), .. S(0)]), Formula([]));
        r.Add(Brt.HLink, I(0, 0, 0, 0), I(-1), Text("Dane!B2"), I(-1), Text("tam"));
        r.Add(Brt.Margins, D(0.5), D(0.5), D(1), D(1), D(0.3), D(0.3));
        return r.ToArray();
    }

    private static byte[] Second()
    {
        var r = new Records();
        r.Add(Brt.BeginSheetData);
        Row(r, 0);
        r.Add(Brt.CellSt, Cell(0), Text("Nazwa"));
        r.Add(Brt.CellSt, Cell(1), Text("Ile [szt.]"));
        Row(r, 1);
        r.Add(Brt.CellSt, Cell(0), Text("a"));
        r.Add(Brt.CellRk, Cell(1), I(2 << 2 | 2));
        r.Add(Brt.EndSheetData);
        r.Add(Brt.ListPart, Text("rId1"));
        return r.ToArray();
    }

    private static byte[] Table()
    {
        var r = new Records();
        r.Add(Brt.BeginList, I(0, 1, 0, 1), I(0), I(7), I(1), I(0), I(0), I(-1, -1, -1, -1, -1, -1), I(0), Text("Tabela"), Text("Tabela"), I(-1, -1, -1, -1));
        r.Add(Brt.BeginAFilter, I(0, 1, 0, 1));
        r.Add(Brt.EndAFilter);
        foreach (var (id, name) in new[] { (1, "Nazwa"), (2, "Ile [szt.]") })
        {
            r.Add(Brt.BeginListCol, I(id), I(0), I(-1, -1, -1), I(0), I(-1), Text(name), I(-1, -1, -1, -1));
            r.Add(Brt.EndListCol);
        }
        r.Add(Brt.TableStyleClient, S(4), Text("TableStyleMedium2"));
        r.Add(Brt.EndList);
        return r.ToArray();
    }

    private static byte[] Styles()
    {
        var r = new Records();
        r.Add(Brt.Fmt, S(164), Text("#,##0.00 \"zł\""));
        r.Add(Brt.Font, S(220), S(0), S(400), S(0), [0, 2, 238, 0], Color(7, 1), [0], Text("Calibri"));
        r.Add(Brt.Font, S(220), S(2), S(700), S(0), [1, 2, 238, 0], [5, 0xFF, 0, 0, 0xC0, 0, 0, 0xFF], [0], Text("Calibri"));
        r.Add(Brt.Fill, I(0), Color(3, 64), Color(3, 65), I(0), new byte[40], I(0));
        r.Add(Brt.Border, [0], new byte[50]);
        r.Add(Brt.BeginCellStyleXfs);
        r.Add(Brt.Xf, S(0xFFFF), S(0), S(0), S(0), S(0), [0, 0], S(0x1010), S(0));
        r.Add(Brt.EndCellStyleXfs);
        r.Add(Brt.Xf, S(0), S(0), S(0), S(0), S(0), [0, 0], S(0x1010), S(0));
        r.Add(Brt.Xf, S(0), S(164), S(1), S(0), S(0), [0, 0], S(0x1012), S(7));
        r.Add(Brt.Style, I(0), S(1), [0, 0], Text("Normal"));
        // bold, solid yellow
        r.Add(Brt.Dxf, S(0x8000), S(0), S(2), S(2), S(12), [5, 0xFF, 0, 0, 0xFF, 0xFF, 0, 0xFF], S(25), S(6), S(700));
        return r.ToArray();

        static byte[] Color(byte kind, byte index) => [kind, index, 0, 0, 0, 0, 0, 0xFF];
    }

    private static byte[] Texts()
    {
        var r = new Records();
        r.Add(Brt.SstItem, [0], Text("Zażółć gęślą jaźń"));
        r.Add(Brt.SstItem, [1], Text("raz dwa"), I(1), S(4), S(1));
        return r.ToArray();
    }

    public static void Row(Records r, int row) => r.Add(Brt.RowHdr, I(row), I(0), S(300), [0, 0, 0], I(1), I(0), I(5));

    public static byte[] Cell(int column, int look = 0) => [.. I(column), .. Look(look)];

    private static byte[] Look(int look) => [(byte)look, 0, 0, 0];

    public static byte[] Formula(byte[] tokens, byte[]? extra = null) => [.. I(tokens.Length), .. tokens, .. I(extra?.Length ?? 0), .. extra ?? []];

    public static byte[] I(params int[] values) => values.SelectMany(BitConverter.GetBytes).ToArray();

    public static byte[] S(int value) => BitConverter.GetBytes((ushort)value);

    public static byte[] D(double value) => BitConverter.GetBytes(value);

    public static byte[] Text(string s) => [.. I(s.Length), .. Encoding.Unicode.GetBytes(s)];

    /// <summary>Numbers and lengths of records take one byte or two, or up to four.</summary>
    public sealed class Records
    {
        private readonly MemoryStream _to = new();

        public void Add(int type, params byte[][] body)
        {
            if (type < 128) _to.WriteByte((byte)type);
            else _to.Write([(byte)(type & 0x7F | 0x80), (byte)(type >> 7)]);
            var length = body.Sum(b => b.Length);
            for (var left = length;; left >>= 7)
            {
                _to.WriteByte((byte)(left > 127 ? left & 0x7F | 0x80 : left));
                if (left <= 127) break;
            }
            foreach (var b in body) _to.Write(b);
        }

        public byte[] ToArray() => _to.ToArray();
    }
}
