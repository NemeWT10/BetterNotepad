using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Legacy;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Protection;

namespace BetterNotepad.Office.Tests.Legacy;

public class LegacyConverterTests
{
    private static byte[] Xlsx(byte[] xls) => LegacyConverter.ConvertHere(ForeignFormat.Excel, xls);

    private static ForeignProblem Problem(byte[] file, bool word = false, string? password = null) =>
        Assert.Throws<ForeignException>(() => LegacyConverter.ConvertHere(word ? ForeignFormat.Word : ForeignFormat.Excel, file, password)).Problem;

    private static byte[] Compound(string name, byte[] data)
    {
        var w = new CompoundWriter();
        w.Add(name, data);
        return w.ToArray();
    }

    [Fact]
    public void A_workbook_keeps_texts_numbers_formats_and_formulas()
    {
        using var package = OfficePackage.Open(Xlsx(MicroXls.Build()));
        Assert.Contains("Zażółć gęślą jaźń", package.ReadText("xl/sharedStrings.xml"));
        var sheet = package.ReadText("xl/worksheets/sheet1.xml");
        Assert.Contains("<f>SUM(A2:B2)</f>", sheet);
        Assert.Contains("<v>1234.5</v>", sheet);
        Assert.Contains("#,##0.00", package.ReadText("xl/styles.xml"));
        Assert.Contains("name=\"Dane\"", package.ReadText("xl/workbook.xml"));
    }

    [Fact]
    public void Mirrored_shapes_turn_the_right_way_and_locks_stay()
    {
        // Excel writes a shape turned by 30 degrees and mirrored once with an angle of -30
        using var package = OfficePackage.Open(Xlsx(MicroXls.WithShapes((30, 0, true), (-30, 0x40, false), (-30, 0x80, true), (30, 0xC0, true), (-45, 0x40, true))));
        var xml = package.ReadText("xl/drawings/drawing1.xml");
        Assert.Equal(["<a:xfrm rot=\"1800000\">", "<a:xfrm rot=\"1800000\" flipH=\"1\">", "<a:xfrm rot=\"1800000\" flipV=\"1\">", "<a:xfrm rot=\"1800000\" flipH=\"1\" flipV=\"1\">", "<a:xfrm rot=\"2700000\" flipH=\"1\">"],
            System.Text.RegularExpressions.Regex.Matches(xml, "<a:xfrm[^>]*>").Select(static m => m.Value));
        Assert.Equal(["<xdr:clientData/>", "<xdr:clientData fLocksWithSheet=\"0\"/>", "<xdr:clientData/>", "<xdr:clientData/>", "<xdr:clientData/>"], System.Text.RegularExpressions.Regex.Matches(xml, "<xdr:clientData[^>]*>").Select(static m => m.Value));
        Assert.Contains("objects=\"1\"", package.ReadText("xl/worksheets/sheet1.xml"));
        // which way the box lies is decided by the stored angle: the last one stands upright as it was drawn
        var last = System.Text.RegularExpressions.Regex.Matches(xml, "<a:ext cx=\"(\\d+)\" cy=\"(\\d+)\"/>")[4];
        Assert.True(long.Parse(last.Groups[1].Value) > long.Parse(last.Groups[2].Value));
    }

    [Fact]
    public void Files_that_cannot_be_converted_say_why()
    {
        Assert.Equal(ForeignProblem.Unsupported, Problem("plain text"u8.ToArray()));
        Assert.Equal(ForeignProblem.Unsupported, Problem(Compound("Book", new byte[100])));
        Assert.Equal(ForeignProblem.Unsupported, Problem(Compound("Workbook", new byte[100]), word: true));
        // a workbook protected by XOR
        Assert.Equal(ForeignProblem.Unsupported, Problem(Compound("Workbook", [0x09, 0x08, 4, 0, 0, 6, 5, 0, 0x2F, 0, 6, 0, 0, 0, 1, 2, 3, 4])));
        var head = new byte[512];
        (head[0], head[1], head[2]) = (0xEC, 0xA5, 0xC1);
        head[2] = 0x65; // Word 6
        Assert.Equal(ForeignProblem.Unsupported, Problem(Compound("WordDocument", head), word: true));
        Assert.Equal(ForeignProblem.Damaged, Problem(MicroXls.Build()[..1000]));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(40)]
    [InlineData(128)]
    public void Protected_workbooks_open_with_their_password(int bits)
    {
        byte[] Protected(string password) => Compound("Workbook", (bits == 0 ? OldProtection.Old(password) : OldProtection.New(password, bits)).Workbook(MicroXls.Workbook()));

        var file = Protected("zażółć");
        using (var package = OfficePackage.Open(LegacyConverter.ConvertHere(ForeignFormat.Excel, file, "zażółć")))
        {
            Assert.Contains("Zażółć gęślą jaźń", package.ReadText("xl/sharedStrings.xml"));
            Assert.Contains("<f>SUM(A2:B2)</f>", package.ReadText("xl/worksheets/sheet1.xml"));
        }
        Assert.Equal(ForeignProblem.Encrypted, Problem(file));
        Assert.Equal(ForeignProblem.WrongPassword, Problem(file, password: "zazolc"));
        // what Excel writes when only the structure is protected: no question asked
        using (var package = OfficePackage.Open(Xlsx(Protected(OfficeCrypto.ExcelDefaultPassword))))
            Assert.Contains("name=\"Dane\"", package.ReadText("xl/workbook.xml"));
    }

    [Fact]
    public void Macros_never_reach_the_new_workbook()
    {
        var w = new CompoundWriter();
        w.Add("Workbook", MicroXls.Workbook());
        w.Add("_VBA_PROJECT_CUR/VBA/dir", "EVILMACRO"u8.ToArray());
        w.Add("_VBA_PROJECT_CUR/PROJECT", "EVILMACRO"u8.ToArray());
        w.Add("MBD0001/\u0001Ole10Native", "EVILPROGRAM"u8.ToArray());
        using var package = OfficePackage.Open(Xlsx(w.ToArray()));
        Assert.DoesNotContain(package.PartNames, p => p.Contains("vba", StringComparison.OrdinalIgnoreCase) || p.Contains("macro", StringComparison.OrdinalIgnoreCase) || p.EndsWith(".bin", StringComparison.OrdinalIgnoreCase));
        foreach (var part in package.PartNames) Assert.DoesNotContain("EVIL", System.Text.Encoding.Latin1.GetString(package.ReadBytes(part)));
        Assert.DoesNotContain("macroEnabled", package.ReadText("[Content_Types].xml"));
    }

    [Fact]
    public void Broken_shared_strings_are_refused_before_conversion()
    {
        var file = MicroXls.Build();
        // the flags of the first shared string: it claims parts that are not there
        var at = file.AsSpan().IndexOf<byte>([0xFC, 0x00]) + 4 + 8 + 2;
        file[at] = 0xFF;
        Assert.Equal(ForeignProblem.Damaged, Problem(file));
    }

    [Fact]
    public void Damaged_workbooks_end_in_a_legacy_exception()
    {
        var good = MicroXls.Build();
        var random = new Random(11);
        for (var run = 0; run < 400; run++)
        {
            var bytes = run % 5 == 0 ? good[..random.Next(good.Length)] : (byte[])good.Clone();
            for (var i = 0; i < 1 + run % 6 && bytes.Length > 512; i++) bytes[random.Next(512, bytes.Length)] = (byte)random.Next(256);
            try
            {
                Xlsx(bytes);
            }
            catch (ForeignException)
            {
            }
        }
    }
}
