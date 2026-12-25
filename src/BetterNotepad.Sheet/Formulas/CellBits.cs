using System.Numerics;

namespace BetterNotepad.Sheet.Formulas;

/// <summary>A set of cells that answers "which of them lie in this range" quickly: one bit per row, in blocks per column.</summary>
internal sealed class CellBits
{
    private const int BlockShift = 10, Words = 16;

    private sealed class Column
    {
        public ulong[]?[] Blocks = [];
        public int Count;
    }

    private readonly Dictionary<int, Dictionary<int, Column>> _sheets = [];

    public int Count { get; private set; }

    public void Clear()
    {
        _sheets.Clear();
        Count = 0;
    }

    public bool Add(int sheet, int row, int column)
    {
        if (!_sheets.TryGetValue(sheet, out var columns)) _sheets[sheet] = columns = [];
        if (!columns.TryGetValue(column, out var c)) columns[column] = c = new Column();
        var block = row >> BlockShift;
        if (block >= c.Blocks.Length) Array.Resize(ref c.Blocks, Math.Max(block + 1, Math.Min(c.Blocks.Length * 2, CellRef.MaxRows >> BlockShift)));
        var words = c.Blocks[block] ??= new ulong[Words];
        ref var word = ref words[row >> 6 & Words - 1];
        var bit = 1UL << (row & 63);
        if ((word & bit) != 0) return false;
        word |= bit;
        c.Count++;
        Count++;
        return true;
    }

    public bool Remove(int sheet, int row, int column)
    {
        if (!_sheets.TryGetValue(sheet, out var columns) || !columns.TryGetValue(column, out var c)) return false;
        var block = row >> BlockShift;
        if (block >= c.Blocks.Length || c.Blocks[block] is not { } words) return false;
        ref var word = ref words[row >> 6 & Words - 1];
        var bit = 1UL << (row & 63);
        if ((word & bit) == 0) return false;
        word &= ~bit;
        Count--;
        if (--c.Count == 0) columns.Remove(column);
        // An empty block is dropped, so that a range already done costs one look per 1024 rows.
        else if (word == 0 && words.AsSpan().IndexOfAnyExcept(0UL) < 0) c.Blocks[block] = null;
        return true;
    }

    public bool Any(int sheet, CellRange range)
    {
        var found = false;
        ForEach(sheet, range, (_, _) =>
        {
            found = true;
            return false;
        });
        return found;
    }

    /// <summary>Visits the cells inside the range, column by column, until the visitor gives false. The set must not change meanwhile.</summary>
    public void ForEach(int sheet, CellRange range, Func<int, int, bool> visit)
    {
        if (!_sheets.TryGetValue(sheet, out var columns)) return;
        if (range.Columns <= columns.Count)
        {
            for (var c = range.Left; c <= range.Right; c++)
                if (columns.TryGetValue(c, out var column) && !In(column, c)) return;
        }
        else
            foreach (var (c, column) in columns)
                if (c >= range.Left && c <= range.Right && !In(column, c)) return;

        bool In(Column column, int c)
        {
            var last = Math.Min(range.Bottom >> BlockShift, column.Blocks.Length - 1);
            for (var b = range.Top >> BlockShift; b <= last; b++)
            {
                if (column.Blocks[b] is not { } words) continue;
                var from = Math.Max(range.Top, b << BlockShift);
                var to = Math.Min(range.Bottom, (b + 1 << BlockShift) - 1);
                for (var w = from >> 6; w <= to >> 6; w++)
                {
                    var bits = words[w & Words - 1];
                    if (bits == 0) continue;
                    if (w == from >> 6) bits &= ulong.MaxValue << (from & 63);
                    if (w == to >> 6) bits &= ulong.MaxValue >> 63 - (to & 63);
                    for (; bits != 0; bits &= bits - 1)
                        if (!visit((w << 6) + BitOperations.TrailingZeroCount(bits), c)) return false;
                }
            }
            return true;
        }
    }
}
