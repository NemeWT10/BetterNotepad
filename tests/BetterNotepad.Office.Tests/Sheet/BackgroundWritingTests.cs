using System.Globalization;
using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;

namespace BetterNotepad.Office.Tests.Sheet;

/// <summary>The working copy is written while the user goes on: every copy holds exactly what was there when it was asked for.</summary>
public class BackgroundWritingTests
{
    private static Workbook Big(int rows)
    {
        var w = Workbook.New(SheetCulture.English);
        w.LoadAllAsync().GetAwaiter().GetResult();
        using (w.Editor.Group("Edit.Typing"))
            for (var r = 0; r < rows; r++)
            {
                w.Editor.SetInput(w.Active, r, 0, r.ToString(CultureInfo.InvariantCulture));
                w.Editor.SetInput(w.Active, r, 1, "text number " + r.ToString(CultureInfo.InvariantCulture));
            }
        return w;
    }

    private static Workbook Reopen(OfficePackage package)
    {
        var w = Workbook.Open(OfficePackage.Open(package.ToBytes()), SheetCulture.English);
        w.LoadAllAsync().GetAwaiter().GetResult();
        return w;
    }

    [Fact]
    public async Task A_copy_holds_the_moment_it_was_asked_for()
    {
        using var w = Big(12_000);
        var copies = new List<(int Value, Task<OfficePackage> Copy)>();
        for (var i = 0; i < 6; i++)
        {
            w.Editor.SetInput(w.Active, 5, 0, (1000 + i).ToString(CultureInfo.InvariantCulture));
            copies.Add((1000 + i, w.ForkUpdatedAsync()));
            w.Editor.SetInput(w.Active, 11_000 + i, 2, "later"); // waits for the copy, and is not in it
        }
        for (var i = 0; i < copies.Count; i++)
        {
            using var back = Reopen(await copies[i].Copy);
            Assert.Equal(copies[i].Value, back.Active.Value(5, 0).Number);
            Assert.Equal("text number 11999", back.Active.Value(11_999, 1).Text);
            Assert.Equal(i > 0, back.Active.HasContentAt(11_000 + i - 1, 2));
            Assert.False(back.Active.HasContentAt(11_000 + i, 2));
        }
    }

    [Fact]
    public async Task Undo_right_after_a_copy_is_asked_for_does_not_reach_into_it()
    {
        using var w = Big(3000);
        w.Editor.SetInput(w.Active, 0, 0, "changed");
        var copy = w.ForkUpdatedAsync();
        w.Editor.Undo();
        using var back = Reopen(await copy);
        Assert.Equal("changed", back.Active.Value(0, 0).Text);
        using var now = Reopen(await w.ForkUpdatedAsync());
        Assert.Equal(0, now.Active.Value(0, 0).Number);
    }

    [Fact]
    public void A_large_part_reads_the_same_before_and_after_it_was_packed()
    {
        var data = new byte[3 << 20];
        new Random(4).NextBytes(data.AsSpan(0, 1 << 20)); // the rest are zeros: it can be packed
        using var p = OfficePackage.Open(Workbook.New(SheetCulture.English).ToBytes());
        p.SetPart("xl/large.bin", data, "application/octet-stream");
        var first = p.ToBytes();
        Assert.Equal(data, p.ReadBytes("xl/large.bin"));
        Assert.Equal(data.Length, p.SizeOf("xl/large.bin"));
        using (var s = p.OpenRead("xl/large.bin"))
        {
            var read = new MemoryStream();
            s.CopyTo(read);
            Assert.Equal(data, read.ToArray());
        }
        using var again = OfficePackage.Open(p.ToBytes());
        Assert.Equal(data, again.ReadBytes("xl/large.bin"));
        using var copy = OfficePackage.Open(first);
        Assert.Equal(data, copy.ReadBytes("xl/large.bin"));
        using var zip = new System.IO.Compression.ZipArchive(new MemoryStream(p.ToBytes())); // its reader checks the sums
        using var entry = zip.GetEntry("xl/large.bin")!.Open();
        var all = new MemoryStream();
        entry.CopyTo(all);
        Assert.Equal(data, all.ToArray());
    }
}

file static class SheetExtensions
{
    public static bool HasContentAt(this Worksheet s, int row, int column) => s.Value(row, column) is { IsEmpty: false };
}
