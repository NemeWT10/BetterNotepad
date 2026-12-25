using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf.Geometry;
using BetterNotepad.Sheet.Wpf.Selecting;

namespace BetterNotepad.Office.Tests.Grid;

public sealed class SelectionTests
{
    /// <summary>A sheet given as text: every letter a filled cell, dots empty.</summary>
    private sealed class Cells(params string[] lines) : ICellProbe
    {
        public List<CellRange> Merges { get; } = [];

        public bool HasContent(int row, int column) => row < lines.Length && column < lines[row].Length && lines[row][column] != '.';

        public int NextInColumn(int row, int column, int step)
        {
            for (var r = Math.Min(row + step, lines.Length); r >= 0 && r < Math.Max(lines.Length, 1) + 1; r += step)
                if (HasContent(r, column)) return r;
                else if (step > 0 && r >= lines.Length) break;
            return -1;
        }

        public int NextInRow(int row, int column, int step)
        {
            for (var c = Math.Min(column + step, 100); c is >= 0 and <= 100; c += step)
                if (HasContent(row, c)) return c;
            return -1;
        }

        public CellRange? MergeAt(int row, int column) => Merges.Where(m => m.Contains(row, column)).Select(m => (CellRange?)m).FirstOrDefault();
        public IEnumerable<CellRange> MergesIn(CellRange range) => Merges.Where(m => m.Intersects(range));
        public CellRange? Used => new CellRange(0, 0, lines.Length - 1, lines.Max(l => l.Length) - 1);

        public CellRange Region(int row, int column)
        {
            var r = new CellRange(row, column, row, column);
            for (var grown = true; grown;)
            {
                grown = false;
                for (var y = Math.Max(0, r.Top - 1); y <= r.Bottom + 1; y++)
                    for (var x = Math.Max(0, r.Left - 1); x <= r.Right + 1; x++)
                        if (!r.Contains(y, x) && HasContent(y, x))
                        {
                            r = r.Union(new CellRange(y, x, y, x));
                            grown = true;
                        }
            }
            return r;
        }
    }

    private static (SelectionModel, Cells) Make(params string[] lines) => Make(lines, []);

    private static (SelectionModel, Cells) Make(string[] lines, AxisRun[] hiddenRows)
    {
        var cells = new Cells(lines);
        return (new SelectionModel(cells, new AxisMap(CellRef.MaxRows, 20, hiddenRows, 1), new AxisMap(CellRef.MaxColumns, 64, [], 1)), cells);
    }

    private static CellRange R(string s) => CellRange.Parse(s)!.Value;
    private static CellRef C(string s) => CellRef.Parse(s)!.Value;

    [Fact]
    public void ArrowsMoveAndStopAtTheEdge()
    {
        var (s, _) = Make("....");
        s.Move(-1, 0, false, false);
        Assert.Equal(C("A1"), s.Active);
        s.Move(1, 0, false, false);
        s.Move(0, 1, false, false);
        Assert.Equal(C("B2"), s.Active);
        Assert.Equal(R("B2"), s.Current);
    }

    [Fact]
    public void ShiftGrowsAndShrinksFromTheActiveCell()
    {
        var (s, _) = Make("....");
        s.Select(C("C3"));
        s.Move(1, 0, true, false);
        s.Move(0, 1, true, false);
        Assert.Equal(R("C3:D4"), s.Current);
        Assert.Equal(C("C3"), s.Active);
        s.Move(-1, 0, true, false);
        s.Move(-1, 0, true, false);
        Assert.Equal(R("C2:D3"), s.Current);
        Assert.Equal(C("C3"), s.Active);
    }

    [Fact]
    public void CtrlArrowsGoToTheEdgesOfData()
    {
        var (s, _) = Make(
            "aaa..a",
            "a.....",
            "a.....",
            "......",
            "a.....");
        s.Move(1, 0, false, true);
        Assert.Equal(C("A3"), s.Active);
        s.Move(1, 0, false, true);
        Assert.Equal(C("A5"), s.Active);
        s.Move(1, 0, false, true);
        Assert.Equal(CellRef.MaxRows - 1, s.Active.Row);
        s.Move(-1, 0, false, true);
        Assert.Equal(C("A5"), s.Active);
        s.Select(C("A1"));
        s.Move(0, 1, false, true);
        Assert.Equal(C("C1"), s.Active);
        s.Move(0, 1, false, true);
        Assert.Equal(C("F1"), s.Active);
        s.Move(0, 1, false, true);
        Assert.Equal(CellRef.MaxColumns - 1, s.Active.Column);
    }

    [Fact]
    public void HiddenRowsAreSkipped()
    {
        var (s, _) = Make(["a", "a", "a", "a", "a"], [new AxisRun(1, 3, 0)]);
        s.Move(1, 0, false, false);
        Assert.Equal(C("A5"), s.Active);
        s.Move(-1, 0, false, true);
        Assert.Equal(C("A1"), s.Active);
    }

    [Fact]
    public void MergedBlocksAreNeverCut()
    {
        var (s, cells) = Make("......");
        cells.Merges.Add(R("B2:C3"));
        s.Select(C("A2"));
        s.Move(0, 1, false, false);
        Assert.Equal(C("B2"), s.Active);
        Assert.Equal(R("B2:C3"), s.Current);
        Assert.True(s.IsSingleCell);
        s.Move(0, 1, false, false);
        Assert.Equal(C("D2"), s.Active);
        s.Select(C("C1"));
        s.Move(1, 0, true, false);
        Assert.Equal(R("B1:C3"), s.Current);
    }

    [Fact]
    public void ControlAddsRangesAndTakesCellsOut()
    {
        var (s, _) = Make("......");
        s.Select(R("A1:C3"));
        s.Add(R("E5"), toggle: true);
        Assert.Equal(2, s.Ranges.Count);
        Assert.Equal(C("E5"), s.Active);
        s.Add(R("B2"), toggle: true);
        Assert.False(s.Contains(1, 1));
        Assert.True(s.Contains(0, 1) && s.Contains(1, 0) && s.Contains(1, 2) && s.Contains(2, 1) && s.Contains(4, 4));
        s.Select(C("A1"));
        s.Add(R("A1"), toggle: true);
        Assert.Single(s.Ranges);
    }

    [Fact]
    public void EnterAndTabWalkThroughTheSelection()
    {
        var (s, _) = Make("......");
        s.Select(R("A1:B2"));
        List<CellRef> seen = [];
        for (var i = 0; i < 5; i++)
        {
            s.Cycle(byColumn: false, backwards: false);
            seen.Add(s.Active);
        }
        Assert.Equal([C("A2"), C("B1"), C("B2"), C("A1"), C("A2")], seen);
        Assert.Equal(R("A1:B2"), s.Current);
        s.Cycle(byColumn: true, backwards: true);
        Assert.Equal(C("B1"), s.Active);
        s.Add(R("D4:D5"), toggle: false);
        s.Cycle(false, backwards: false);
        s.Cycle(false, backwards: false);
        Assert.Equal(C("A1"), s.Active); // on to the first range again
    }

    [Fact]
    public void WholeRowsAndColumns()
    {
        var (s, _) = Make("......");
        s.Select(R("B2:C3"));
        s.SelectWhole(columns: true);
        Assert.True(SelectionModel.IsWholeColumns(s.Current));
        Assert.Equal(R("B:C"), s.Current);
        s.Move(0, 1, true, false);
        Assert.True(SelectionModel.IsWholeColumns(s.Current));
    }

    [Fact]
    public void SelectAllTakesTheRegionFirst()
    {
        var (s, _) = Make("ab.", "cd.", "...", "..x");
        s.Select(C("B2"));
        s.SelectRegionOrAll();
        Assert.Equal(R("A1:B2"), s.Current);
        Assert.Equal(C("B2"), s.Active);
        s.SelectRegionOrAll();
        Assert.Equal(CellRef.MaxRows, s.Current.Rows);
        Assert.Equal(C("B2"), s.Active);
    }

    [Fact]
    public void OverlappingRangesCountOnce()
    {
        var parts = SelectionModel.Disjoint([R("A1:C3"), R("B2:D4"), R("A1:D4")]);
        Assert.Equal(16, parts.Sum(p => p.Rows * p.Columns));
        for (var i = 0; i < parts.Count; i++)
            for (var j = i + 1; j < parts.Count; j++) Assert.False(parts[i].Intersects(parts[j]));
    }

    [Fact]
    public void CornersInTurn()
    {
        var (s, _) = Make("......");
        s.Select(R("A1:C3"));
        s.NextCorner();
        Assert.Equal(C("C1"), s.Active);
        s.Move(0, 1, true, false);
        Assert.Equal(R("B1:C3"), s.Current);
    }
}
