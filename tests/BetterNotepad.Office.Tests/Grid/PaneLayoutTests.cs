using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf.Geometry;

namespace BetterNotepad.Office.Tests.Grid;

public sealed class PaneLayoutTests
{
    private static PaneLayout Make(PaneSpec spec = default, params AxisRun[] columns)
    {
        var p = new PaneLayout(new AxisMap(CellRef.MaxRows, 20, [], 1), new AxisMap(CellRef.MaxColumns, 64, columns, 1));
        p.SetHeadings(30, 20, 0, 0);
        p.Arrange(800, 600);
        p.SetPanes(spec);
        return p;
    }

    [Fact]
    public void OnePaneFillsTheViewBehindTheHeadings()
    {
        var p = Make();
        Assert.Equal((30, 770), (p.MainColumns.Start, p.MainColumns.Length));
        Assert.Equal((20, 580), (p.MainRows.Start, p.MainRows.Length));
        Assert.Equal(new Hit(Zone.Cell, 0, 0), p.Hit(31, 21));
        Assert.Equal(new Hit(Zone.Cell, 1, 1), p.Hit(30 + 64, 40));
        Assert.Equal(Zone.Corner, p.Hit(5, 5).Zone);
        Assert.Equal(new Hit(Zone.ColumnHeading, -1, 1), p.Hit(130, 5));
        Assert.Equal(new Hit(Zone.ColumnEdge, -1, 0), p.Hit(93, 5));
        Assert.Equal(new Hit(Zone.ColumnEdge, -1, 0), p.Hit(95, 5));
        Assert.Equal(new Hit(Zone.RowEdge, 0, -1), p.Hit(5, 39));
        Assert.Equal(new Hit(Zone.RowHeading, 1, -1), p.Hit(5, 50));
    }

    [Fact]
    public void FrozenRowsAndColumnsStayWhileTheRestScrolls()
    {
        var p = Make(new PaneSpec(0, 0, 2, 1, 0, 0));
        Assert.Equal(2, p.RowTracks.Length);
        Assert.True(p.RowTracks[0].Fixed);
        Assert.Equal((20, 40), (p.RowTracks[0].Start, p.RowTracks[0].Length));
        Assert.Equal(60, p.MainRows.Start);
        Assert.Equal(2, p.MainRows.FirstVisible);
        p.MainRows.ScrollTo(1000);
        Assert.Equal(50, p.MainRows.FirstVisible);
        Assert.Equal(1, p.Hit(200, 45).Row);
        Assert.Equal(50, p.Hit(200, 61).Row);
        p.MainRows.ScrollTo(0);
        Assert.Equal(40, p.MainRows.Scroll); // never shows the frozen rows twice
        Assert.False(p.RowTracks[0].ScrollTo(500));
        Assert.Same(p.RowTracks[0], p.RowTrackOf(1));
        Assert.Same(p.RowTracks[1], p.RowTrackOf(2));
    }

    [Fact]
    public void SplitPanesScrollOnTheirOwn()
    {
        var p = Make(new PaneSpec(0, 0, 0, 0, 200, 0));
        Assert.Equal(2, p.ColumnTracks.Length);
        Assert.Equal(230 + PaneLayout.SplitBar, p.ColumnTracks[1].Start);
        Assert.Equal(Zone.SplitX, p.Hit(232, 100).Zone);
        p.ColumnTracks[0].ScrollTo(640);
        Assert.Equal(10, p.Hit(31, 100).Column);
        Assert.Equal(0, p.Hit(240, 100).Column);
    }

    [Fact]
    public void RevealMovesAsLittleAsPossible()
    {
        var t = Make().MainRows;
        Assert.Equal(0, t.Reveal(28)); // rows 0…28 fit into 580
        Assert.Equal(20, t.Reveal(29));
        t.ScrollTo(2000);
        Assert.Equal(1000, t.Reveal(50));
        Assert.Equal(2000, t.Reveal(100));
        // higher than the view: its beginning counts
        var tall = new Track(new AxisMap(100, 20, [new AxisRun(5, 5, 900)], 1)) { Length = 300 };
        Assert.Equal(100, tall.Reveal(5));
    }

    [Fact]
    public void AHiddenColumnCanBePulledOutAgain()
    {
        var p = Make(default, new AxisRun(1, 2, 0));
        Assert.Equal(new Hit(Zone.ColumnEdge, -1, 0), p.Hit(30 + 62, 5));
        Assert.Equal(new Hit(Zone.ColumnEdge, -1, 2), p.Hit(30 + 66, 5));
    }

    [Fact]
    public void ZoomKeepsTheTopLeftCell()
    {
        var p = Make();
        p.MainRows.ScrollTo(20 * 500 + 10);
        p.SetAxes(new AxisMap(CellRef.MaxRows, 20, [], 2), new AxisMap(CellRef.MaxColumns, 64, [], 2));
        Assert.Equal(500, p.MainRows.FirstVisible);
        Assert.Equal(40L * 500 + 20, p.MainRows.Scroll);
    }

    [Fact]
    public void TheEndOfTheSheetCanBeReached()
    {
        var p = Make();
        p.MainRows.ScrollTo(long.MaxValue);
        Assert.Equal(CellRef.MaxRows - 1, p.MainRows.FirstVisible);
        Assert.Equal(new Hit(Zone.Cell, CellRef.MaxRows - 1, 3), p.Hit(230, 25));
        Assert.Equal(Zone.None, p.Hit(230, 60).Zone);
    }
}
