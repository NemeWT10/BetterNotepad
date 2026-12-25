using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf.Geometry;

namespace BetterNotepad.Office.Tests.Grid;

public sealed class AxisMapTests
{
    private static AxisMap Rows(double scale = 1, params AxisRun[] runs) => new(CellRef.MaxRows, 20, runs, scale);

    [Fact]
    public void AMillionDefaultRowsNeedNoRuns()
    {
        var m = Rows();
        Assert.Equal(20L * CellRef.MaxRows, m.Total);
        Assert.Equal(20L * 777_777, m.Offset(777_777));
        Assert.Equal(777_777, m.IndexAt(20L * 777_777 + 19));
        Assert.Equal(CellRef.MaxRows - 1, m.IndexAt(long.MaxValue));
        Assert.Equal(0, m.IndexAt(-5));
    }

    [Fact]
    public void HiddenRowsTakeNoRoomAndAreSkipped()
    {
        var m = Rows(1, new AxisRun(5, 9, 0), new AxisRun(12, 12, 50));
        Assert.True(m.IsHidden(7));
        Assert.Equal(100, m.Offset(5));
        Assert.Equal(100, m.Offset(10));
        Assert.Equal(10, m.IndexAt(100));
        Assert.Equal(4, m.IndexAt(99));
        Assert.Equal(10, m.Next(4));
        Assert.Equal(4, m.Previous(10));
        Assert.Equal(12, m.IndexAt(140));
        Assert.Equal(13, m.IndexAt(190));
        Assert.Equal(8, m.VisibleCount(0, 12));
        Assert.Equal(10, m.NearestVisible(6));
    }

    [Fact]
    public void HiddenByDefaultShowsOnlyTheRunsNamed()
    {
        var m = new AxisMap(1000, 0, [new AxisRun(3, 5, 20), new AxisRun(500, 500, 30)], 1);
        Assert.Equal(90, m.Total);
        Assert.Equal(3, m.First());
        Assert.Equal(500, m.Last());
        Assert.Equal(500, m.Next(5));
        Assert.Equal(5, m.Previous(500));
        Assert.Equal(-1, m.Next(500));
        Assert.Equal(-1, m.Previous(3));
        Assert.Equal(500, m.IndexAt(60));
    }

    [Theory]
    [InlineData(1.0)]
    [InlineData(1.1)]
    [InlineData(0.37)]
    [InlineData(2.75)]
    public void AgreesWithPlainAddingUp(double scale)
    {
        var random = new Random(7);
        for (var round = 0; round < 40; round++)
        {
            const int n = 300;
            var sizes = new double[n];
            var fallback = random.Next(4) == 0 ? 0 : random.Next(1, 40);
            Array.Fill(sizes, fallback);
            List<AxisRun> runs = [];
            for (var at = random.Next(20); at < n;)
            {
                var last = Math.Min(n - 1, at + random.Next(12));
                double size = random.Next(3) == 0 ? 0 : random.Next(1, 90);
                runs.Add(new AxisRun(at, last, size));
                Array.Fill(sizes, size, at, last - at + 1);
                at = last + 1 + random.Next(15);
            }
            var m = new AxisMap(n, fallback, runs, scale);
            long sum = 0;
            for (var i = 0; i < n; i++)
            {
                var px = sizes[i] <= 0 ? 0 : Math.Max(1, (int)Math.Round(sizes[i] * scale, MidpointRounding.AwayFromZero));
                Assert.Equal(sum, m.Offset(i));
                Assert.Equal(px, m.Size(i));
                if (px > 0)
                {
                    Assert.Equal(i, m.IndexAt(sum));
                    Assert.Equal(i, m.IndexAt(sum + px - 1));
                }
                var next = Enumerable.Range(i + 1, n - i - 1).FirstOrDefault(k => sizes[k] > 0, -1);
                Assert.Equal(next, m.Next(i));
                var before = Enumerable.Range(0, i).LastOrDefault(k => sizes[k] > 0, -1);
                Assert.Equal(before, m.Previous(i));
                sum += px;
            }
            Assert.Equal(sum, m.Total);
            int a = random.Next(n), b = random.Next(a, n);
            Assert.Equal(sizes[a..(b + 1)].Count(s => s > 0), m.VisibleCount(a, b));
        }
    }

    [Fact]
    public void ZoomKeepsWholePixels()
    {
        var m = Rows(1.25, new AxisRun(1, 1, 17));
        Assert.Equal(25, m.Size(0));
        Assert.Equal(21, m.Size(1));
        m.Rescale(0.1);
        Assert.Equal(2, m.Size(0));
        Assert.Equal(1, new AxisMap(10, 1, [], 0.1).Size(0));
    }
}
