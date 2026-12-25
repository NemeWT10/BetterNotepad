namespace BetterNotepad.Sheet.Formulas;

/// <summary>
/// Ranges with something attached, found by a cell or range they touch without looking at all of them. Every range lies in at most
/// four buckets of a grid that fits its size. An item is not taken out when it dies: it is dropped when a search meets it.
/// </summary>
internal sealed class RangeIndex<T>(Func<T, bool> alive) where T : class
{
    private static readonly int[] RowShifts = [4, 7, 10, 13, 16, 20];
    private static readonly int[] ColumnShifts = [0, 4, 14];

    private readonly record struct Entry(CellRange Range, T Item);

    /// <summary>Per sheet one grid for each pair of row and column size.</summary>
    private readonly Dictionary<int, Dictionary<long, List<Entry>>?[]> _sheets = [];

    public void Clear() => _sheets.Clear();

    public void Add(int sheet, CellRange range, T item)
    {
        if (!_sheets.TryGetValue(sheet, out var grids)) _sheets[sheet] = grids = new Dictionary<long, List<Entry>>?[RowShifts.Length * ColumnShifts.Length];
        int rl = Level(range.Rows, RowShifts), cl = Level(range.Columns, ColumnShifts);
        var grid = grids[rl * ColumnShifts.Length + cl] ??= [];
        int rs = RowShifts[rl], cs = ColumnShifts[cl];
        for (var r = range.Top >> rs; r <= range.Bottom >> rs; r++)
            for (var c = range.Left >> cs; c <= range.Right >> cs; c++)
            {
                var key = (long)r << 20 | (uint)c;
                if (!grid.TryGetValue(key, out var list)) grid[key] = list = new List<Entry>(1);
                list.Add(new Entry(range, item));
            }
    }

    /// <summary>Collects the living items whose range touches the given one, each once per range it was added with.</summary>
    public void Find(int sheet, CellRange range, List<T> found)
    {
        if (!_sheets.TryGetValue(sheet, out var grids)) return;
        for (var g = 0; g < grids.Length; g++)
        {
            if (grids[g] is not { } grid) continue;
            int rs = RowShifts[g / ColumnShifts.Length], cs = ColumnShifts[g % ColumnShifts.Length];
            int top = range.Top >> rs, bottom = range.Bottom >> rs, left = range.Left >> cs, right = range.Right >> cs;
            if ((long)(bottom - top + 1) * (right - left + 1) <= grid.Count)
            {
                for (var r = top; r <= bottom; r++)
                    for (var c = left; c <= right; c++)
                        if (grid.TryGetValue((long)r << 20 | (uint)c, out var list)) Look(list, r, c);
            }
            else
                foreach (var (key, list) in grid)
                {
                    int r = (int)(key >> 20), c = (int)(key & 0xFFFFF);
                    if (r >= top && r <= bottom && c >= left && c <= right) Look(list, r, c);
                }

            void Look(List<Entry> list, int r, int c)
            {
                var kept = 0;
                for (var i = 0; i < list.Count; i++)
                {
                    var e = list[i];
                    if (!alive(e.Item)) continue;
                    if (kept != i) list[kept] = e;
                    kept++;
                    // Reported only in the first bucket the two ranges share.
                    if (e.Range.Intersects(range) && r == Math.Max(e.Range.Top >> rs, top) && c == Math.Max(e.Range.Left >> cs, left)) found.Add(e.Item);
                }
                if (kept < list.Count) list.RemoveRange(kept, list.Count - kept);
            }
        }
    }

    private static int Level(int size, int[] shifts)
    {
        var i = 0;
        while (i < shifts.Length - 1 && size > 1 << shifts[i]) i++;
        return i;
    }
}
