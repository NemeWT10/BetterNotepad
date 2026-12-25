using System.IO.Compression;
using BetterNotepad.Office.Package;

namespace BetterNotepad.Office.Tests.LargeParts;

/// <summary>Large parts are compressed on several processors: every reader must see one ordinary stream.</summary>
public class LargePartTests
{
    [Theory]
    [InlineData(8 << 20)]
    [InlineData((8 << 20) + 1)]
    [InlineData(21_000_003)]
    public void A_large_part_comes_back_as_it_was(int length)
    {
        var data = new byte[length];
        var random = new Random(3);
        for (var i = 0; i < data.Length; i++) data[i] = (byte)(i % 97 < 80 ? 'a' + i / 1000 % 26 : random.Next(256));
        var p = OfficePackage.CreateEmpty();
        p.SetPart("xl/big.xml", data);
        var file = p.ToBytes();
        Assert.True(file.Length < length / 2);
        using (var again = OfficePackage.Open(file)) Assert.True(again.ReadBytes("xl/big.xml").AsSpan().SequenceEqual(data));
        using var zip = new ZipArchive(new MemoryStream(file));
        using var s = zip.GetEntry("xl/big.xml")!.Open();
        var copy = new MemoryStream();
        s.CopyTo(copy);
        Assert.True(copy.ToArray().AsSpan().SequenceEqual(data));
    }
}
