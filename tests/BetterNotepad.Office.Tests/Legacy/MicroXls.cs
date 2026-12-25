using System.Text;
using BetterNotepad.Office.Protection;

namespace BetterNotepad.Office.Tests.Legacy;

/// <summary>A tiny Excel 97 workbook built record by record: one sheet with texts, numbers, a date format and formulas.</summary>
internal static class MicroXls
{
    public static byte[] Build()
    {
        var w = new CompoundWriter();
        w.Add("Workbook", Workbook());
        return w.ToArray();
    }

    public static byte[] Workbook()
    {
        var globals = new Records();
        globals.Add(0x0809, Bof(0x0005));
        globals.Add(0x0042, U16(1200));
        globals.Add(0x003D, U16(0, 0, 0x4000, 0x2000, 0x0038, 0, 0, 1, 600));
        for (var i = 0; i < 5; i++) globals.Add(0x0031, [.. U16(200, 0, 0x7FFF, i == 4 ? 700 : 400, 0), 0, 0, 0, 0, .. Short("Arial")]);
        globals.Add(0x041E, [.. U16(164), .. Long("#,##0.00 \"zł\"")]);
        for (var i = 0; i < 15; i++) globals.Add(0x00E0, Xf(0, 0, true));
        globals.Add(0x00E0, Xf(0, 0, false));   // 15: plain
        globals.Add(0x00E0, Xf(0, 14, false));  // 16: date
        globals.Add(0x00E0, Xf(5, 164, false)); // 17: bold money
        globals.Add(0x0293, [0x00, 0x80, 0x00, 0xFF]);
        var boundAt = globals.Length + 4;
        globals.Add(0x0085, [.. new byte[4], 0, 0, .. Short("Dane")]);
        globals.Add(0x00FC, [.. U32(2, 2), .. Long("Nazwa"), .. Long("Zażółć gęślą jaźń")]);
        globals.Add(0x000A, []);

        var sheet = new Records();
        sheet.Add(0x0809, Bof(0x0010));
        sheet.Add(0x0200, [.. U32(0, 3), .. U16(0, 3, 0)]);
        sheet.Add(0x00FD, [.. U16(0, 0, 15), .. U32(0)]);
        sheet.Add(0x00FD, [.. U16(0, 1, 15), .. U32(1)]);
        sheet.Add(0x0203, [.. U16(1, 0, 17), .. BitConverter.GetBytes(1234.5)]);
        sheet.Add(0x0203, [.. U16(1, 1, 16), .. BitConverter.GetBytes(45000.0)]);
        // A2+A2, SUM(A2:B2)
        sheet.Add(0x0006, Formula(2, 0, 2469, [0x44, 1, 0, 0, 0xC0, 0x44, 1, 0, 0, 0xC0, 0x03]));
        sheet.Add(0x0006, Formula(2, 1, 46234.5, [0x25, 1, 0, 1, 0, 0, 0xC0, 1, 0xC0, 0x22, 1, 4, 0]));
        sheet.Add(0x023E, U16(0x06B6, 0, 0, 64, 0, 0, 0, 0, 0));
        sheet.Add(0x000A, []);

        var result = (byte[])[.. globals.ToArray(), .. sheet.ToArray()];
        BitConverter.GetBytes(globals.Length).CopyTo(result, boundAt);
        return result;
    }

    /// <summary>The same workbook with a sheet as long as an old one can be, full of numbers.</summary>
    public static byte[] Full(int columns)
    {
        var small = Workbook();
        var end = small.Length - 4 - (4 + 18); // the view and the end of the sheet
        var cells = new Records();
        for (var row = 10; row < 65536; row++)
            for (var column = 0; column < columns; column++) cells.Add(0x0203, [.. U16(row, column, 15), .. BitConverter.GetBytes(row * 1.25 + column)]);
        var w = new CompoundWriter();
        w.Add("Workbook", [.. small[..end], .. cells.ToArray(), .. small[end..]]);
        return w.ToArray();
    }

    /// <summary>The same workbook, protected, with rectangles on its sheet as programs before 2007 write them.</summary>
    /// <param name="shapes">For each its angle as it is stored, the flags that mirror it (0x40, 0x80) and whether it is locked.</param>
    public static byte[] WithShapes(params (int Angle, int Mirrored, bool Locked)[] shapes)
    {
        var records = new Records();
        records.Add(0x0012, U16(1));
        records.Add(0x0063, U16(1));
        byte[] drawn = MicroPpt.Record(15, 0, 0xF004, [.. MicroPpt.Record(1, 0, 0xF009, new byte[16]), .. MicroPpt.Record(2, 0, 0xF00A, MicroPpt.Ints(1024, 5))]);
        for (var i = 0; i < shapes.Length; i++)
            drawn = [.. drawn, .. MicroPpt.Record(15, 0, 0xF004, [.. MicroPpt.Record(2, 1, 0xF00A, MicroPpt.Ints(1025 + i, 0xA00 | shapes[i].Mirrored)), .. MicroPpt.Options([(4, shapes[i].Angle << 16)]),
                .. MicroPpt.Record(0, 0, 0xF010, U16(0, 1, 0, 2 + 5 * i, 0, 3, 0, 4 + 5 * i, 0)), .. MicroPpt.Record(0, 0, 0xF011, [])])];
        records.Add(0x00EC, MicroPpt.Record(15, 0, 0xF002, [.. MicroPpt.Record(0, 1, 0xF008, MicroPpt.Ints(shapes.Length + 1, 1024 + shapes.Length)), .. MicroPpt.Record(15, 0, 0xF003, drawn)]));
        for (var i = 0; i < shapes.Length; i++) records.Add(0x005D, [.. U16(0x15, 0x12, 2, i + 1, shapes[i].Locked ? 0x6011 : 0x6010), .. new byte[12], 0, 0, 0, 0]);
        var small = Workbook();
        var end = small.Length - 4 - (4 + 18); // the view and the end of the sheet
        var w = new CompoundWriter();
        w.Add("Workbook", [.. small[..end], .. records.ToArray(), .. small[end..]]);
        return w.ToArray();
    }

    private static byte[] Bof(int type) => U16(0x0600, type, 0x0DBB, 0x07CC, 0, 0, 6, 0);

    private static byte[] Xf(int font, int format, bool style) =>
        [.. U16(font, format, style ? 0xFFF5 : 0x0001, 0x0020, style ? 0xF400 : 0, 0, 0), .. U32(0), .. U16(0x20C0)];

    private static byte[] Formula(int row, int column, double value, byte[] tokens) =>
        [.. U16(row, column, 15), .. BitConverter.GetBytes(value), .. U16(0), .. U32(0), .. U16(tokens.Length), .. tokens];

    private static byte[] U16(params int[] values) => values.SelectMany(v => BitConverter.GetBytes((ushort)v)).ToArray();

    private static byte[] U32(params int[] values) => values.SelectMany(BitConverter.GetBytes).ToArray();

    private static byte[] Short(string s) => [(byte)s.Length, 1, .. Encoding.Unicode.GetBytes(s)];

    private static byte[] Long(string s) => [.. U16(s.Length), 1, .. Encoding.Unicode.GetBytes(s)];

    private sealed class Records
    {
        private readonly MemoryStream _to = new();

        public int Length => (int)_to.Length;

        public void Add(int type, byte[] body)
        {
            _to.Write(U16(type, body.Length));
            _to.Write(body);
        }

        public byte[] ToArray() => _to.ToArray();
    }
}
