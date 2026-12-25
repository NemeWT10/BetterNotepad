using BetterNotepad.Markdown;

namespace BetterNotepad.Tests;

/// <summary>Columns of Markdown tables: every one gets a share of the room, whatever the text and the window.</summary>
public class TableWidthsTests
{
    private const double Tight = 2 * 5 + 2; // padding of the tightest look

    [Fact]
    public void ManyColumnsAllFitAndTheLastIsNotStarved()
    {
        // ten columns; the first ones would gladly take all the room
        double[] word = [20, 90, 62, 52, 55, 75, 80, 88, 60, 230];
        double[] line = [20, 145, 105, 52, 78, 104, 107, 88, 60, 300];
        var (widths, step) = TableWidths.Of(word, line, 834, 834);
        Assert.True(widths.Sum() <= 834.01);
        var (scale, side) = TableWidths.Steps[step];
        for (var i = 0; i < word.Length; i++) Assert.True(widths[i] >= word[i] * scale + 2 * side, $"column {i} breaks its words");
    }

    [Fact]
    public void SmallTableKeepsItsTextWidthAndGivesWayInANarrowPreview()
    {
        double[] word = [55, 50, 65];
        double[] line = [110, 50, 70];
        var (roomy, step) = TableWidths.Of(word, line, 834, 834);
        Assert.Equal(0, step);
        Assert.Equal([138, 78, 98], roomy);
        var (narrow, _) = TableWidths.Of(word, line, 290, 290);
        Assert.True(narrow.Sum() <= 290.01);
        Assert.True(narrow[1] >= 76 && narrow[2] >= 91);
    }

    [Fact]
    public void WideTableUsesTheFreeMarginsBeforeItShrinks()
    {
        var word = Enumerable.Repeat(90.0, 9).ToArray();
        var (widths, step) = TableWidths.Of(word, word, 834, 1300);
        Assert.Equal(0, step);
        Assert.InRange(widths.Sum(), 834, 1300);
        Assert.All(widths, x => Assert.True(x >= 90 + 26));
    }

    [Fact]
    public void BigTableFillsTheColumn()
    {
        var (widths, _) = TableWidths.Of([50, 60, 80], [200, 150, 250], 834, 1300);
        Assert.Equal(834, widths.Sum(), 3);
    }

    [Fact]
    public void OneVeryLongWordDoesNotSqueezeTheOthers()
    {
        var (widths, step) = TableWidths.Of([40, 60, 3000], [40, 60, 3000], 500, 500);
        Assert.Equal(0, step);
        Assert.True(widths[0] >= 66 && widths[1] >= 86);
        Assert.Equal(500, widths.Sum(), 1);
    }

    [Fact]
    public void EmptyColumnsHaveAWidth() => Assert.All(TableWidths.Of([0, 0, 0], [0, 0, 0], 300, 300).Widths, x => Assert.Equal(64, x));

    [Fact]
    public void AnyTableStaysInsideItsRoomAndShowsEveryColumn()
    {
        var random = new Random(81);
        for (var round = 0; round < 5000; round++)
        {
            var n = random.Next(1, 25);
            var word = Enumerable.Range(0, n).Select(_ => random.NextDouble() < 0.1 ? 0 : Math.Pow(random.NextDouble(), 3) * 600).ToArray();
            var line = word.Select(x => x + Math.Pow(random.NextDouble(), 3) * 3000).ToArray();
            var room = 120 + random.NextDouble() * 900;
            var wide = room + (random.Next(2) == 0 ? 0 : random.NextDouble() * 800);
            var (widths, step) = TableWidths.Of(word, line, room, wide);
            Assert.Equal(n, widths.Length);
            Assert.InRange(step, 0, TableWidths.Steps.Length - 1);
            Assert.True(widths.Sum() <= wide + 0.01, $"round {round}: {widths.Sum()} of {wide}");
            // nobody gets less than an equal part of the room, unless the text itself is shorter
            for (var i = 0; i < n; i++) Assert.True(widths[i] >= Math.Min(Tight + word[i] * 0.76, wide / n) - 0.01 || widths[i] >= Math.Max(110, wide * 0.4), $"round {round}: column {i} of {n} has {widths[i]}");
        }
    }
}
