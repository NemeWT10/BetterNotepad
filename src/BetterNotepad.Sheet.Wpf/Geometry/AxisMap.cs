namespace BetterNotepad.Sheet.Wpf.Geometry;

/// <summary>Rows or columns next to each other with the same size; 0 = hidden.</summary>
public readonly record struct AxisRun(int First, int Last, double Size);

/// <summary>
/// Where the rows (or columns) of a sheet lie. Only sizes that differ from the default are kept, so a million rows cost nothing;
/// every question is answered in O(log runs). Sizes come in Excel's pixels (96 per inch at 100 %), positions go out in device
/// pixels: each row takes a whole number of them, as in Excel, so equal rows look equal at every zoom.
/// </summary>
public sealed class AxisMap
{
    private readonly int[] _first, _last;
    private readonly double[] _base;
    private int[] _size = [];
    private long[] _start = [];
    private int _default;

    /// <param name="count">How many rows / columns the sheet can have.</param>
    /// <param name="defaultSize">Size of everything the runs do not name; 0 = hidden.</param>
    /// <param name="runs">Sorted, not overlapping.</param>
    /// <param name="scale">Device pixels per Excel pixel: zoom × display scale.</param>
    public AxisMap(int count, double defaultSize, IEnumerable<AxisRun> runs, double scale)
    {
        Count = count;
        DefaultBase = defaultSize;
        List<int> first = [], last = [];
        List<double> size = [];
        foreach (var r in runs)
        {
            int a = Math.Max(0, r.First), b = Math.Min(count - 1, r.Last);
            if (b < a || r.Size == defaultSize) continue;
            if (last.Count > 0 && last[^1] == a - 1 && size[^1] == r.Size)
            {
                last[^1] = b;
                continue;
            }
            first.Add(a);
            last.Add(b);
            size.Add(r.Size);
        }
        _first = [.. first];
        _last = [.. last];
        _base = [.. size];
        Rescale(scale);
    }

    /// <summary>The same rows / columns with other sizes (hidden ones stay hidden).</summary>
    /// <param name="size">From a size in Excel's pixels to the new one, in the same unit.</param>
    public AxisMap Resized(Func<double, double> size, double scale)
    {
        double Of(double s) => s <= 0 ? 0 : size(s);
        return new AxisMap(Count, Of(DefaultBase), _base.Select((s, i) => new AxisRun(_first[i], _last[i], Of(s))), scale);
    }

    /// <summary>The same rows / columns, some with a size of their own (0 = left out).</summary>
    /// <param name="own">Sorted, not overlapping.</param>
    public AxisMap With(IReadOnlyList<AxisRun> own)
    {
        if (own.Count == 0) return this;
        return new AxisMap(Count, DefaultBase, Runs(), Scale);

        IEnumerable<AxisRun> Runs()
        {
            var at = 0;
            foreach (var o in own)
            {
                foreach (var r in Between(at, o.First - 1)) yield return r;
                yield return o;
                at = o.Last + 1;
            }
            foreach (var r in Between(at, Count - 1)) yield return r;
        }

        IEnumerable<AxisRun> Between(int first, int last)
        {
            for (var i = Math.Max(0, RunAt(first)); i < _first.Length && _first[i] <= last; i++)
                if (_last[i] >= first) yield return new AxisRun(Math.Max(first, _first[i]), Math.Min(last, _last[i]), _base[i]);
        }
    }

    public int Count { get; }

    public double Scale { get; private set; }

    /// <summary>In Excel's pixels.</summary>
    public double DefaultBase { get; }

    /// <summary>Everything together, in device pixels.</summary>
    public long Total { get; private set; }

    public void Rescale(double scale)
    {
        Scale = scale;
        _default = ToDevice(DefaultBase);
        _size = new int[_base.Length];
        _start = new long[_base.Length];
        long at = 0;
        var next = 0;
        for (var i = 0; i < _base.Length; i++)
        {
            at += (long)(_first[i] - next) * _default;
            _start[i] = at;
            _size[i] = ToDevice(_base[i]);
            at += (long)(_last[i] - _first[i] + 1) * _size[i];
            next = _last[i] + 1;
        }
        Total = at + (long)(Count - next) * _default;
    }

    private int ToDevice(double size) => size <= 0 ? 0 : Math.Max(1, (int)Math.Round(size * Scale, MidpointRounding.AwayFromZero));

    /// <summary>The run holding the index or the last one before it, -1 = none.</summary>
    private int RunAt(int index)
    {
        var i = Array.BinarySearch(_first, index);
        return i >= 0 ? i : ~i - 1;
    }

    /// <summary>Device pixels; 0 = hidden.</summary>
    public int Size(int index)
    {
        var r = RunAt(index);
        return r >= 0 && index <= _last[r] ? _size[r] : _default;
    }

    /// <summary>In Excel's pixels at 100 %; 0 = hidden.</summary>
    public double BaseSize(int index)
    {
        var r = RunAt(index);
        return r >= 0 && index <= _last[r] ? _base[r] : DefaultBase;
    }

    public bool IsHidden(int index) => Size(index) == 0;

    /// <summary>Distance from the first row / column to the start of this one. <see cref="Count"/> gives <see cref="Total"/>.</summary>
    public long Offset(int index)
    {
        if (index >= Count) return Total;
        var r = RunAt(index);
        if (r < 0) return (long)index * _default;
        return index <= _last[r] ? _start[r] + (long)(index - _first[r]) * _size[r]
            : _start[r] + (long)(_last[r] - _first[r] + 1) * _size[r] + (long)(index - _last[r] - 1) * _default;
    }

    /// <summary>Device pixels from the start of one to the end of another (both included).</summary>
    public long Span(int first, int last) => Offset(last + 1) - Offset(first);

    /// <summary>The visible row / column at a distance from the start (clamped to the first and last visible one).</summary>
    public int IndexAt(long position)
    {
        if (position < 0) position = 0;
        if (position >= Total) return Last();
        int lo = 0, hi = _start.Length; // the first run starting behind the position
        while (lo < hi)
        {
            var mid = (lo + hi) >>> 1;
            if (_start[mid] <= position) lo = mid + 1;
            else hi = mid;
        }
        // runs of size 0 share their start with what follows: step back to the one that really covers it
        var r = lo - 1;
        if (r < 0) return (int)(position / _default);
        var end = _start[r] + (long)(_last[r] - _first[r] + 1) * _size[r];
        return position < end ? _first[r] + (int)((position - _start[r]) / _size[r]) : _last[r] + 1 + (int)((position - end) / _default);
    }

    /// <summary>The next visible one after an index, -1 = none.</summary>
    public int Next(int index)
    {
        for (var i = index + 1; i < Count;)
        {
            var r = RunAt(i);
            if (r >= 0 && i <= _last[r])
            {
                if (_size[r] > 0) return i;
                i = _last[r] + 1;
                continue;
            }
            if (_default > 0) return i;
            if (r + 1 >= _first.Length) return -1;
            i = _first[r + 1];
        }
        return -1;
    }

    /// <summary>The visible one before an index, -1 = none.</summary>
    public int Previous(int index)
    {
        for (var i = Math.Min(index, Count) - 1; i >= 0;)
        {
            var r = RunAt(i);
            if (r >= 0 && i <= _last[r])
            {
                if (_size[r] > 0) return i;
                i = _first[r] - 1;
                continue;
            }
            if (_default > 0) return i;
            if (r < 0) return -1;
            i = _last[r];
        }
        return -1;
    }

    public int First() => Next(-1);

    public int Last() => Math.Max(0, Previous(Count));

    /// <summary>The index itself when it can be seen, else the nearest one after it (or before it).</summary>
    public int NearestVisible(int index)
    {
        if (!IsHidden(index)) return index;
        var n = Next(index);
        return n >= 0 ? n : Math.Max(0, Previous(index));
    }

    /// <summary>How many of them can be seen between two (both included).</summary>
    public int VisibleCount(int first, int last)
    {
        long n = 0;
        var at = first;
        for (var r = Math.Max(0, RunAt(first)); r < _first.Length && _first[r] <= last; r++)
        {
            if (_last[r] < at) continue;
            if (_first[r] > at)
            {
                if (_default > 0) n += _first[r] - at;
                at = _first[r];
            }
            var end = Math.Min(last, _last[r]);
            if (_size[r] > 0) n += end - at + 1;
            at = end + 1;
        }
        if (at <= last && _default > 0) n += last - at + 1;
        return (int)n;
    }
}
