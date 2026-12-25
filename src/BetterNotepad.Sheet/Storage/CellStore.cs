using System.Runtime.InteropServices;

namespace BetterNotepad.Sheet.Storage;

[Flags]
internal enum RowFlags : byte
{
    None = 0,
    Hidden = 1,
    /// <summary>The height was set by hand: it does not follow the content.</summary>
    CustomHeight = 2,
    Collapsed = 4,
    /// <summary>Something in the row differs from the file: it is written from the model.</summary>
    Dirty = 8,
    /// <summary>Hidden by the filter (only known for hidden rows inside a filter's range).</summary>
    Filtered = 16,
    /// <summary>The row has an entry of its own in the file or got properties here.</summary>
    Exists = 32,
}

/// <summary>A row: where its cells are inside the chunk, and its own properties.</summary>
internal struct RowData
{
    public int Offset;
    public ushort Count, Capacity;
    /// <summary>1-based row number in the file this row came from, 0 = made here.</summary>
    public int Source;
    /// <summary>Height in points, 0 = the default.</summary>
    public float Height;
    /// <summary>Style of the whole row + 1, 0 = none.</summary>
    public int StyleId;
    public RowFlags Flags;
    public byte Outline;

    public readonly bool Has(RowFlags f) => (Flags & f) != 0;

    /// <summary>The properties without the place of the cells.</summary>
    public readonly RowData Properties => this with { Offset = 0, Count = 0, Capacity = 0 };

    public readonly bool SameProperties(in RowData o) =>
        Height.Equals(o.Height) && StyleId == o.StyleId && Outline == o.Outline && (Flags & ~(RowFlags.Dirty | RowFlags.Exists)) == (o.Flags & ~(RowFlags.Dirty | RowFlags.Exists));
}

/// <summary>Up to 256 neighbouring rows with their cells in one array. A row that outgrows its place moves to the end of it.</summary>
internal sealed class Chunk
{
    public const int MaxRows = 256;

    public int Start;
    public int RowCount;
    public RowData[] Rows = [];
    public Cell[] Cells = [];
    public int Used, Garbage;

    public int End => Start + RowCount;

    public ReadOnlySpan<Cell> CellsOf(int i)
    {
        ref readonly var r = ref Rows[i];
        return Cells.AsSpan(r.Offset, r.Count);
    }

    /// <summary>Makes the chunk cover rows up to (not including) <paramref name="end"/>.</summary>
    public void ExtendTo(int end)
    {
        var n = end - Start;
        if (n <= RowCount) return;
        if (n > Rows.Length) Array.Resize(ref Rows, Math.Max(n, Math.Min(MaxRows, Rows.Length * 2)));
        RowCount = n;
    }

    /// <summary>Room for <paramref name="count"/> cells in row <paramref name="i"/>; its cells stay.</summary>
    public Span<Cell> Reserve(int i, int count)
    {
        ref var r = ref Rows[i];
        if (count <= r.Capacity) return Cells.AsSpan(r.Offset, r.Capacity);
        var cap = r.Count == 0 ? count : Math.Min(CellRef.MaxColumns, Math.Max(count, r.Count + r.Count / 2 + 2));
        if (r.Offset + r.Capacity == Used && r.Capacity > 0)
        {
            Grow(Used - r.Capacity + cap); // the last one grows in place
            Used += cap - r.Capacity;
            r.Capacity = (ushort)cap;
            return Cells.AsSpan(r.Offset, cap);
        }
        if (Garbage > 64 && Garbage > Used / 2) Compact();
        Grow(Used + cap);
        Cells.AsSpan(r.Offset, r.Count).CopyTo(Cells.AsSpan(Used));
        Garbage += r.Capacity;
        r.Offset = Used;
        r.Capacity = (ushort)cap;
        Used += cap;
        return Cells.AsSpan(r.Offset, cap);
    }

    private void Grow(int need)
    {
        if (need > Cells.Length) Array.Resize(ref Cells, Math.Max(need, Cells.Length + Cells.Length / 2 + 8));
    }

    /// <summary>Drops the holes left by moved rows and spare room.</summary>
    public void Compact()
    {
        var total = 0;
        for (var i = 0; i < RowCount; i++) total += Rows[i].Count;
        var to = total == 0 ? [] : new Cell[total];
        var at = 0;
        for (var i = 0; i < RowCount; i++)
        {
            ref var r = ref Rows[i];
            Cells.AsSpan(r.Offset, r.Count).CopyTo(to.AsSpan(at));
            r.Offset = at;
            r.Capacity = r.Count;
            at += r.Count;
        }
        Cells = to;
        Used = total;
        Garbage = 0;
    }

    /// <summary>Cuts the rows from <paramref name="row"/> on off into a new chunk.</summary>
    public Chunk SplitAt(int row)
    {
        var n = row - Start;
        var tail = new Chunk { Start = row, RowCount = RowCount - n, Rows = Rows[n..RowCount] };
        var total = 0;
        foreach (ref readonly var r in tail.Rows.AsSpan()) total += r.Count;
        tail.Cells = total == 0 ? [] : new Cell[total];
        foreach (ref var r in tail.Rows.AsSpan())
        {
            Cells.AsSpan(r.Offset, r.Count).CopyTo(tail.Cells.AsSpan(tail.Used));
            r.Offset = tail.Used;
            r.Capacity = r.Count;
            tail.Used += r.Count;
        }
        Array.Clear(Rows, n, RowCount - n);
        RowCount = n;
        Compact();
        return tail;
    }
}

/// <summary>
/// The cells and rows of a sheet: chunks sorted by row (rows without cells and properties need no chunk), found by binary search.
/// Inserting or deleting rows only splits a chunk and moves the start of the later ones, so it is quick in a sheet of any size.
/// While a sheet is being read, finished chunks are appended by one thread and may already be read by others.
/// </summary>
internal sealed class CellStore
{
    private Chunk[] _chunks = [];
    private int _count;
    private int _hint;

    public int ChunkCount => Volatile.Read(ref _count);

    public ReadOnlySpan<Chunk> Chunks
    {
        get
        {
            var n = Volatile.Read(ref _count);
            return Volatile.Read(ref _chunks).AsSpan(0, n);
        }
    }

    /// <summary>Adds a finished chunk behind the last one (reading a file).</summary>
    public void Append(Chunk c)
    {
        if (_count == _chunks.Length)
        {
            var bigger = new Chunk[Math.Max(8, _count * 2)];
            _chunks.AsSpan(0, _count).CopyTo(bigger);
            Volatile.Write(ref _chunks, bigger);
        }
        _chunks[_count] = c;
        Volatile.Write(ref _count, _count + 1);
    }

    /// <summary>Index of the chunk holding the row; the complement of the first later one when there is none.</summary>
    private int Find(int row)
    {
        var chunks = Chunks;
        var h = _hint;
        if ((uint)h < (uint)chunks.Length && row >= chunks[h].Start && row < chunks[h].End) return h;
        int lo = 0, hi = chunks.Length - 1;
        while (lo <= hi)
        {
            var mid = (lo + hi) >> 1;
            var c = chunks[mid];
            if (row < c.Start) hi = mid - 1;
            else if (row >= c.End) lo = mid + 1;
            else
            {
                _hint = mid;
                return mid;
            }
        }
        return ~lo;
    }

    // ───────────── reading ─────────────

    public bool TryGet(int row, int column, out Cell cell)
    {
        var i = Find(row);
        if (i >= 0)
        {
            var c = Chunks[i];
            var cells = c.CellsOf(row - c.Start);
            var at = IndexOf(cells, column);
            if (at >= 0)
            {
                cell = cells[at];
                return true;
            }
        }
        cell = default;
        return false;
    }

    /// <summary>The cells of a row, sorted by column.</summary>
    public ReadOnlySpan<Cell> Row(int row)
    {
        var i = Find(row);
        if (i < 0) return default;
        var c = Chunks[i];
        return c.CellsOf(row - c.Start);
    }

    public RowData Properties(int row)
    {
        var i = Find(row);
        if (i < 0) return default;
        var c = Chunks[i];
        return c.Rows[row - c.Start];
    }

    /// <summary>The first row at or after the given one that has cells or properties, -1 when there is none.</summary>
    public int NextRow(int row)
    {
        var chunks = Chunks;
        var i = Find(row);
        if (i < 0) i = ~i;
        for (; i < chunks.Length; i++)
        {
            var c = chunks[i];
            for (var r = Math.Max(0, row - c.Start); r < c.RowCount; r++)
                if (c.Rows[r].Count > 0 || c.Rows[r].Flags != 0 || c.Rows[r].StyleId != 0 || c.Rows[r].Height != 0 || c.Rows[r].Outline != 0) return c.Start + r;
        }
        return -1;
    }

    /// <summary>Place of a column in a row's cells, the complement of where it would go when missing.</summary>
    public static int IndexOf(ReadOnlySpan<Cell> cells, int column)
    {
        if (cells.Length == 0) return ~0;
        var guess = column - cells[0].Column; // rows are mostly without gaps
        if ((uint)guess < (uint)cells.Length && cells[guess].Column == column) return guess;
        int lo = 0, hi = cells.Length - 1;
        while (lo <= hi)
        {
            var mid = (lo + hi) >> 1;
            var c = cells[mid].Column;
            if (c == column) return mid;
            if (c < column) lo = mid + 1;
            else hi = mid - 1;
        }
        return ~lo;
    }

    /// <summary>First place in a row's cells with a column at or after the given one.</summary>
    public static int LowerBound(ReadOnlySpan<Cell> cells, int column) => IndexOf(cells, column) is var i && i < 0 ? ~i : i;

    /// <summary>The smallest range around all cells with a value or formula; null for an empty sheet. With <paramref name="formats"/> also cells that only have a format.</summary>
    public CellRange? Used(ExtraTable extras, bool formats = false)
    {
        int top = -1, bottom = -1, left = int.MaxValue, right = -1;
        foreach (var c in Chunks)
            for (var r = 0; r < c.RowCount; r++)
            {
                var cells = c.CellsOf(r);
                int a = 0, b = cells.Length - 1;
                if (!formats)
                {
                    while (a <= b && !Counts(cells[a])) a++;
                    while (b >= a && !Counts(cells[b])) b--;
                }
                if (a > b) continue;
                if (top < 0) top = c.Start + r;
                bottom = c.Start + r;
                left = Math.Min(left, cells[a].Column);
                right = Math.Max(right, cells[b].Column);
            }
        return top < 0 ? null : new CellRange(top, left, bottom, right);

        bool Counts(in Cell x) => x.Kind != CellKind.Blank || (x.Extra != 0 && extras[x.Extra].HasFormula);
    }

    // ───────────── changing ─────────────

    /// <summary>The row's entry, made when missing.</summary>
    public ref RowData RowRef(int row, out Chunk chunk)
    {
        var i = Find(row);
        if (i < 0) i = AddRow(row, ~i);
        chunk = _chunks[i];
        return ref chunk.Rows[row - chunk.Start];
    }

    private int AddRow(int row, int next)
    {
        // at the end of the chunk before, when that is near and has room
        if (next > 0)
        {
            var p = _chunks[next - 1];
            if (row - p.Start < Chunk.MaxRows && row - p.End < 32)
            {
                p.ExtendTo(row + 1);
                return next - 1;
            }
        }
        var c = new Chunk { Start = row, RowCount = 1, Rows = new RowData[8] };
        InsertChunk(next, c);
        return next;
    }

    private void InsertChunk(int at, Chunk c)
    {
        if (_count == _chunks.Length) Array.Resize(ref _chunks, Math.Max(8, _count * 2));
        Array.Copy(_chunks, at, _chunks, at + 1, _count - at);
        _chunks[at] = c;
        _count++;
    }

    /// <summary>Puts a cell (its own column says where) and marks the row as changed.</summary>
    public void Set(int row, in Cell cell)
    {
        ref var r = ref RowRef(row, out var c);
        r.Flags |= RowFlags.Dirty | RowFlags.Exists;
        var cells = c.Cells.AsSpan(r.Offset, r.Count);
        var at = r.Count > 0 && cells[^1].Column < cell.Column ? ~r.Count : IndexOf(cells, cell.Column);
        if (at >= 0)
        {
            cells[at] = cell;
            return;
        }
        at = ~at;
        var room = c.Reserve(row - c.Start, r.Count + 1);
        room[at..r.Count].CopyTo(room[(at + 1)..]);
        room[at] = cell;
        r.Count++;
    }

    public bool Remove(int row, int column)
    {
        var i = Find(row);
        if (i < 0) return false;
        var c = _chunks[i];
        ref var r = ref c.Rows[row - c.Start];
        var cells = c.Cells.AsSpan(r.Offset, r.Count);
        var at = IndexOf(cells, column);
        if (at < 0) return false;
        cells[(at + 1)..].CopyTo(cells[at..]);
        r.Count--;
        r.Flags |= RowFlags.Dirty;
        return true;
    }

    /// <summary>Replaces all cells of a row.</summary>
    public void SetRow(int row, ReadOnlySpan<Cell> cells)
    {
        if (cells.Length == 0 && Find(row) < 0) return;
        ref var r = ref RowRef(row, out var c);
        r.Flags |= RowFlags.Dirty | RowFlags.Exists;
        if (cells.Length > r.Capacity)
        {
            r.Count = 0; // nothing worth moving
            c.Reserve(row - c.Start, cells.Length);
        }
        cells.CopyTo(c.Cells.AsSpan(r.Offset, r.Capacity));
        r.Count = (ushort)cells.Length;
    }

    /// <summary>Cells of a row for changing in place (the order of columns must stay).</summary>
    public Span<Cell> RowForEdit(int row)
    {
        var i = Find(row);
        if (i < 0) return default;
        var c = _chunks[i];
        ref var r = ref c.Rows[row - c.Start];
        return c.Cells.AsSpan(r.Offset, r.Count);
    }

    public void MarkDirty(int row)
    {
        var i = Find(row);
        if (i >= 0) _chunks[i].Rows[row - _chunks[i].Start].Flags |= RowFlags.Dirty;
    }

    /// <summary>Opens a gap of empty rows, or puts back rows cut out by <see cref="DeleteRows"/>.</summary>
    public void InsertRows(int at, int count, IReadOnlyList<Chunk>? content = null)
    {
        var i = SplitBefore(at);
        for (var k = i; k < _count; k++) _chunks[k].Start += count;
        if (content is not null)
            for (var k = content.Count - 1; k >= 0; k--)
            {
                content[k].Start += at;
                InsertChunk(i, content[k]);
            }
        _hint = 0;
    }

    /// <summary>Cuts rows out and closes the gap; gives them (with starts relative to <paramref name="at"/>) for undo.</summary>
    public List<Chunk> DeleteRows(int at, int count)
    {
        int from = SplitBefore(at), to = SplitBefore(at + count);
        var cut = new List<Chunk>(to - from);
        for (var k = from; k < to; k++)
        {
            _chunks[k].Start -= at;
            cut.Add(_chunks[k]);
        }
        Array.Copy(_chunks, to, _chunks, from, _count - to);
        Array.Clear(_chunks, _count - (to - from), to - from);
        _count -= to - from;
        for (var k = from; k < _count; k++) _chunks[k].Start -= count;
        _hint = 0;
        return cut;
    }

    /// <summary>Makes a chunk border at the row; gives the index of the first chunk at or behind it.</summary>
    private int SplitBefore(int row)
    {
        var i = Find(row);
        if (i < 0) return ~i;
        var c = _chunks[i];
        if (c.Start == row) return i;
        InsertChunk(i + 1, c.SplitAt(row));
        return i + 1;
    }

    /// <summary>Drops spare room (after reading, or when a tab is hidden).</summary>
    public void Trim()
    {
        foreach (var c in Chunks)
        {
            if (c.Cells.Length > c.Used + 16 || c.Garbage > 16) c.Compact();
            if (c.Rows.Length > c.RowCount + 8) Array.Resize(ref c.Rows, c.RowCount);
        }
    }

    /// <summary>Bytes held by cells and rows (for measurements).</summary>
    public long Bytes
    {
        get
        {
            long n = _chunks.Length * 8L;
            foreach (var c in Chunks) n += 64 + 24 + 24 + c.Cells.Length * 16L + c.Rows.Length * (long)Marshal.SizeOf<RowData>();
            return n;
        }
    }
}
