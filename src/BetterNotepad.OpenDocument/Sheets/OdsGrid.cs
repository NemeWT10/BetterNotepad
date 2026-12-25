using System.Globalization;

namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>One run of equal columns.</summary>
internal sealed record OdsColumn(int First, int Last)
{
    /// <summary>Points; null = the file does not say.</summary>
    public double? Width { get; init; }
    public int Style { get; init; }
    public string? StyleName { get; init; }
    public bool Hidden { get; init; }
    public int Outline { get; init; }
    public bool Collapsed { get; init; }
    public bool Break { get; init; }
}

/// <summary>Where columns and rows lie, for what floats above the cells.</summary>
internal sealed class OdsGrid(int digit)
{
    private const int Pixel = 9525;

    private readonly List<(int First, int Last, int Pixels)> _columns = [];
    private readonly List<(int First, int Last, double Points)> _rows = [];

    /// <summary>Height of the rows nobody described.</summary>
    public double RowHeight { get; set; } = 15;

    public double ColumnWidth { get; set; } = 64 * 0.75;

    public void AddColumns(int first, int last, double points) => _columns.Add((first, last, Pixels(points)));

    public void AddRows(int first, int last, double points)
    {
        if (_rows.Count > 0 && _rows[^1] is var r && r.Last == first - 1 && r.Points == points) _rows[^1] = r with { Last = last };
        else _rows.Add((first, last, points));
    }

    public static int Pixels(double points) => (int)Math.Round(Math.Clamp(points, 0, 100000) * 96 / 72);

    /// <summary>A width as Excel counts it: in digits of the normal font.</summary>
    public string Characters(double points) => Math.Min(255, Math.Floor((double)Pixels(points) / digit * 256) / 256).ToString("0.########", CultureInfo.InvariantCulture);

    private IEnumerable<(int First, int Last, long Size)> Runs(bool rows)
    {
        var next = 0;
        long usual = rows ? (long)(RowHeight * 12700) : Pixels(ColumnWidth) * (long)Pixel;
        foreach (var (first, last, size) in rows ? _rows.Select(static r => (r.First, r.Last, (long)(r.Points * 12700))) : _columns.Select(static c => (c.First, c.Last, c.Pixels * (long)Pixel)))
        {
            if (first > next) yield return (next, first - 1, usual);
            yield return (first, last, size);
            next = last + 1;
        }
        yield return (next, int.MaxValue, usual);
    }

    /// <summary>Distance of a cell's upper or left edge from that of the sheet.</summary>
    public long Start(bool rows, int index)
    {
        long at = 0;
        foreach (var (first, last, size) in Runs(rows))
        {
            if (index <= last) return at + (index - first) * size;
            at += (last - first + 1L) * size;
        }
        return at;
    }

    /// <summary>The cell a place lies in, and how far inside of it.</summary>
    public (int Index, long Offset) Find(bool rows, long at)
    {
        if (at <= 0) return (0, 0);
        long from = 0;
        var limit = rows ? OdsReference.Rows - 1 : OdsReference.Columns - 1;
        foreach (var (first, last, size) in Runs(rows))
        {
            if (size > 0)
            {
                var index = first + (at - from) / size;
                if (index <= last) return index > limit ? (limit, 0) : ((int)index, (at - from) % size);
            }
            if (last == int.MaxValue) break;
            from += (last - first + 1L) * size;
        }
        return (limit, 0);
    }
}
