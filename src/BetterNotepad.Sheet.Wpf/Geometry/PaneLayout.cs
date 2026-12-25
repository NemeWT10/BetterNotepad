namespace BetterNotepad.Sheet.Wpf.Geometry;

/// <summary>How a sheet is divided: rows / columns frozen at the top left, or freely split at a distance.</summary>
public readonly record struct PaneSpec(int TopRow, int LeftColumn, int FrozenRows, int FrozenColumns, double SplitX, double SplitY)
{
    public bool IsFrozen => FrozenRows > 0 || FrozenColumns > 0;
    public bool IsSplit => !IsFrozen && (SplitX > 0 || SplitY > 0);
}

/// <summary>What a point of the view belongs to.</summary>
public enum Zone { None, Cell, Corner, ColumnHeading, RowHeading, ColumnEdge, RowEdge, ColumnOutline, RowOutline, SplitX, SplitY, SplitBoth }

/// <summary>The result of <see cref="PaneLayout.Hit"/>. Edges name the row / column whose size would change.</summary>
public readonly record struct Hit(Zone Zone, int Row, int Column);

/// <summary>
/// Arranges headings and up to four panes inside the view and translates between cells and the screen. All positions are device
/// pixels counted from the top left corner of the view (from the top right one in right-to-left sheets: the caller mirrors x).
/// </summary>
public sealed class PaneLayout
{
    /// <summary>Thickness of the bar between freely split panes.</summary>
    public const int SplitBar = 6;

    public PaneLayout(AxisMap rows, AxisMap columns)
    {
        RowTracks = [new Track(rows)];
        ColumnTracks = [new Track(columns)];
    }

    public AxisMap Rows => RowTracks[0].Axis;
    public AxisMap Columns => ColumnTracks[0].Axis;

    /// <summary>One or two strips; the last one is the one the scroll bars move.</summary>
    public Track[] RowTracks { get; private set; }

    public Track[] ColumnTracks { get; private set; }

    public Track MainRows => RowTracks[^1];
    public Track MainColumns => ColumnTracks[^1];

    public int Width { get; private set; }
    public int Height { get; private set; }

    /// <summary>Size of the row numbers (with outline buttons) and of the column letters; 0 = switched off.</summary>
    public int HeadingWidth { get; private set; }
    public int HeadingHeight { get; private set; }

    /// <summary>The part of the headings taken by outline buttons.</summary>
    public int RowOutline { get; private set; }
    public int ColumnOutline { get; private set; }

    public PaneSpec Spec { get; private set; }

    /// <summary>Takes new axes (sizes or zoom changed) and keeps the rows and columns that are at the top left.</summary>
    public void SetAxes(AxisMap rows, AxisMap columns)
    {
        foreach (var (tracks, axis) in new[] { (RowTracks, rows), (ColumnTracks, columns) })
            foreach (var t in tracks)
            {
                var first = t.FirstVisible;
                var into = t.Axis.Size(first) is var size and > 0 ? (double)(t.Scroll - t.Axis.Offset(first)) / size : 0;
                t.Axis = axis;
                t.ScrollTo(axis.Offset(first) + (long)(into * axis.Size(first)));
            }
    }

    public void SetHeadings(int width, int height, int rowOutline, int columnOutline)
    {
        (HeadingWidth, HeadingHeight, RowOutline, ColumnOutline) = (width, height, rowOutline, columnOutline);
        Arrange(Width, Height);
    }

    public void SetPanes(PaneSpec spec)
    {
        Spec = spec;
        RowTracks = Make(Rows, spec.IsFrozen ? spec.FrozenRows : 0, spec.TopRow, !spec.IsFrozen && spec.SplitY > 0, RowTracks);
        ColumnTracks = Make(Columns, spec.IsFrozen ? spec.FrozenColumns : 0, spec.LeftColumn, !spec.IsFrozen && spec.SplitX > 0, ColumnTracks);
        Arrange(Width, Height);
    }

    private static Track[] Make(AxisMap axis, int frozen, int first, bool split, Track[] old)
    {
        var scroll = old[^1].Scroll;
        if (frozen <= 0 && !split)
        {
            var one = new Track(axis);
            one.ScrollTo(scroll);
            return [one];
        }
        if (split)
        {
            Track a = new(axis), b = new(axis);
            a.ScrollTo(old[0].Scroll);
            b.ScrollTo(scroll);
            return [a, b];
        }
        first = Math.Clamp(first, 0, axis.Count - 2);
        var end = Math.Min(first + frozen, axis.Count - 1);
        Track still = new(axis) { Fixed = true, From = first, To = end - 1 }, moving = new(axis) { From = end };
        still.ScrollTo(0);
        moving.ScrollTo(scroll);
        return [still, moving];
    }

    public void Arrange(int width, int height)
    {
        (Width, Height) = (width, height);
        Place(ColumnTracks, HeadingWidth, width, Spec.SplitX * Columns.Scale);
        Place(RowTracks, HeadingHeight, height, Spec.SplitY * Rows.Scale);
    }

    private static void Place(Track[] tracks, int start, int end, double split)
    {
        var t = tracks[0];
        t.Start = start;
        t.Length = Math.Max(0, end - start);
        if (tracks.Length == 1) return;
        var bar = t.Fixed ? 0 : SplitBar;
        var first = t.Fixed ? t.Axis.Span(t.From, t.To) : (long)Math.Round(split);
        t.Length = (int)Math.Clamp(first, 0, Math.Max(0, end - start - bar));
        tracks[1].Start = start + t.Length + bar;
        tracks[1].Length = Math.Max(0, end - tracks[1].Start);
    }

    /// <summary>The strip that shows an index: the frozen one when it is in it, else the moving one.</summary>
    public Track RowTrackOf(int row) => RowTracks.Length == 2 && RowTracks[0].Fixed && row <= RowTracks[0].To ? RowTracks[0] : RowTracks[^1];

    public Track ColumnTrackOf(int column) => ColumnTracks.Length == 2 && ColumnTracks[0].Fixed && column <= ColumnTracks[0].To ? ColumnTracks[0] : ColumnTracks[^1];

    public Track RowTrackAt(double y) => RowTracks.Length == 2 && y < RowTracks[1].Start ? RowTracks[0] : RowTracks[^1];

    public Track ColumnTrackAt(double x) => ColumnTracks.Length == 2 && x < ColumnTracks[1].Start ? ColumnTracks[0] : ColumnTracks[^1];

    /// <summary>What lies under a point. <paramref name="grip"/>: how near to an edge of a heading still means the edge.</summary>
    public Hit Hit(double x, double y, double grip = 4)
    {
        if (x < 0 || y < 0 || x >= Width || y >= Height) return new(Zone.None, -1, -1);
        bool left = x < HeadingWidth, top = y < HeadingHeight;
        if (left && top) return new(x < RowOutline || y < ColumnOutline ? x < RowOutline ? Zone.RowOutline : Zone.ColumnOutline : Zone.Corner, -1, -1);
        bool splitX = !left && InBar(ColumnTracks, x), splitY = !top && InBar(RowTracks, y);
        if (splitX || splitY) return new(splitX && splitY ? Zone.SplitBoth : splitX ? Zone.SplitX : Zone.SplitY, -1, -1);
        if (top)
        {
            var t = ColumnTrackAt(x);
            if (y < ColumnOutline) return new(Zone.ColumnOutline, -1, t.IndexAt(x));
            var (column, edge) = Edge(t, x, grip);
            return new(edge ? Zone.ColumnEdge : Zone.ColumnHeading, -1, column);
        }
        if (left)
        {
            var t = RowTrackAt(y);
            if (x < RowOutline) return new(Zone.RowOutline, t.IndexAt(y), -1);
            var (row, edge) = Edge(t, y, grip);
            return new(edge ? Zone.RowEdge : Zone.RowHeading, row, -1);
        }
        Track r = RowTrackAt(y), c = ColumnTrackAt(x);
        return r.ToScreen(r.Axis.Total) <= y || c.ToScreen(c.Axis.Total) <= x ? new(Zone.None, -1, -1) : new(Zone.Cell, r.IndexAt(y), c.IndexAt(x));
    }

    private static bool InBar(Track[] t, double at) => t.Length == 2 && !t[0].Fixed && at >= t[0].End && at < t[1].Start;

    /// <summary>The heading under a point, or the edge near it. Just behind the edge of a hidden one the hidden one is meant, so it can be pulled out again.</summary>
    private static (int Index, bool Edge) Edge(Track t, double at, double grip)
    {
        var i = t.IndexAt(at);
        double start = t.ScreenOf(i), end = start + t.Axis.Size(i);
        grip = Math.Min(grip, Math.Max(1, (end - start) / 3));
        if (end - at <= grip) return (i, true);
        return at - start > grip || i == 0 ? (i, false) : (i - 1, true);
    }

    /// <summary>The place of a block of cells on the screen in one pane (not clipped, may lie outside).</summary>
    public (int X, int Y, int Width, int Height) Place(CellRange r, Track rows, Track columns)
    {
        int x = columns.ScreenOf(r.Left), y = rows.ScreenOf(r.Top);
        return (x, y, columns.ScreenOf(r.Right + 1) - x, rows.ScreenOf(r.Bottom + 1) - y);
    }
}
