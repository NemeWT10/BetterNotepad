using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Sheet;

/// <summary>Sizes and places of rows and columns, in whole pixels at 100 % (96 per inch) as Excel rounds them; hidden ones are 0.</summary>
public sealed partial class Worksheet
{
    private int[]? _columnPixels; // of the columns up to the last with properties
    private int[]? _columnLefts;
    private double[]? _chunkTops;
    private Seq<ColumnInfo> _columnsOf;
    private (int Digit, SheetDefaults Defaults) _geometryOf;

    /// <summary>Forgets computed places (after rows or columns changed).</summary>
    internal void ResetGeometry()
    {
        _columnPixels = null;
        _chunkTops = null;
    }

    /// <summary>The span of columns with properties holding this one, null when it has none.</summary>
    public ColumnInfo? Column(int column)
    {
        var cols = Columns.Span;
        int lo = 0, hi = cols.Length - 1;
        while (lo <= hi)
        {
            var mid = (lo + hi) >> 1;
            if (column < cols[mid].First) hi = mid - 1;
            else if (column > cols[mid].Last) lo = mid + 1;
            else return cols[mid];
        }
        return null;
    }

    internal int ColumnStyle(int column) => Column(column)?.Style ?? 0;

    /// <summary>Width of a column nobody sized.</summary>
    public int DefaultColumnPixels
    {
        get
        {
            var digit = Workbook.DigitWidth;
            return Defaults.ColumnWidth is { } w ? ColumnWidths.ToPixels(w, digit) : ColumnWidths.DefaultPixels(Defaults.BaseColumnWidth, digit);
        }
    }

    public bool IsColumnHidden(int column) => Column(column) is { Hidden: true };

    public int ColumnPixels(int column)
    {
        var px = ColumnTable();
        return column < px.Length ? px[column] : DefaultColumnPixels;
    }

    private int[] ColumnTable()
    {
        var key = (Workbook.DigitWidth, Defaults);
        if (_columnPixels is { } t && _columnsOf == Columns && _geometryOf == key) return t;
        var cols = Columns;
        var normal = DefaultColumnPixels;
        var count = 0;
        for (var i = cols.Count - 1; i >= 0; i--)
            if (cols[i].Hidden || cols[i].Width is not null)
            {
                count = cols[i].Last + 1;
                break;
            }
        var px = new int[count];
        Array.Fill(px, normal);
        foreach (var c in cols)
            for (var i = c.First; i <= c.Last && i < count; i++) px[i] = c.Hidden ? 0 : c.Width is { } w ? ColumnWidths.ToPixels(w, key.DigitWidth) : normal;
        var lefts = new int[count + 1];
        for (var i = 0; i < count; i++) lefts[i + 1] = lefts[i] + px[i];
        _columnLefts = lefts;
        _columnsOf = cols;
        _geometryOf = key;
        return _columnPixels = px;
    }

    /// <summary>Left edge of a column.</summary>
    public int ColumnLeft(int column)
    {
        var px = ColumnTable();
        return column <= px.Length ? _columnLefts![column] : _columnLefts![px.Length] + (column - px.Length) * DefaultColumnPixels;
    }

    /// <summary>The column under a place; hidden ones are never hit.</summary>
    public int ColumnAt(double x)
    {
        var px = ColumnTable();
        var lefts = _columnLefts!;
        if (x < 0) x = 0;
        if (x >= lefts[px.Length]) return Math.Min(CellRef.MaxColumns - 1, px.Length + (DefaultColumnPixels > 0 ? (int)((x - lefts[px.Length]) / DefaultColumnPixels) : 0));
        int lo = 0, hi = px.Length - 1;
        while (lo < hi)
        {
            var mid = (lo + hi) >> 1;
            if (lefts[mid + 1] > x) hi = mid;
            else lo = mid + 1;
        }
        return lo;
    }

    // ───────────── rows ─────────────

    public bool IsRowHidden(int row) => HiddenRow(Store.Properties(row));

    private bool HiddenRow(in RowData r) => r.Has(RowFlags.Hidden) || (Defaults.RowsHidden && !r.Has(RowFlags.Exists));

    /// <summary>Points; what a hidden row would have when shown.</summary>
    public double RowHeight(int row) => Store.Properties(row).Height is > 0 and var h ? Math.Round((double)h, 4) : Defaults.RowHeight;

    /// <summary>False when neither the file nor an edit gave the row a height: its content decides (files of other programs).</summary>
    public bool HasRowHeight(int row) => Store.Properties(row).Height > 0;

    public bool HasCustomHeight(int row) => Store.Properties(row).Has(RowFlags.CustomHeight);

    public int RowOutline(int row) => Store.Properties(row).Outline;

    public bool IsRowCollapsed(int row) => Store.Properties(row).Has(RowFlags.Collapsed);

    public static int PixelsOf(double points) => (int)Math.Round(points * 96 / 72, MidpointRounding.AwayFromZero);

    public int DefaultRowPixels => Defaults.RowsHidden ? 0 : PixelsOf(Defaults.RowHeight);

    public int RowPixels(int row) => Pixels(Store.Properties(row));

    private int Pixels(in RowData r) => HiddenRow(r) ? 0 : PixelsOf(r.Height > 0 ? r.Height : Defaults.RowHeight);

    private double[] ChunkTops()
    {
        if (_chunkTops is { } t && t.Length == Store.ChunkCount + 1) return t;
        var chunks = Store.Chunks;
        var tops = new double[chunks.Length + 1];
        double y = 0, normal = DefaultRowPixels;
        var row = 0;
        for (var i = 0; i < chunks.Length; i++)
        {
            y += (chunks[i].Start - row) * normal;
            tops[i] = y;
            var rows = chunks[i].Rows;
            for (var k = 0; k < chunks[i].RowCount; k++) y += Pixels(rows[k]);
            row = chunks[i].End;
        }
        tops[chunks.Length] = y;
        return _chunkTops = tops;
    }

    /// <summary>Top edge of a row.</summary>
    public double RowTop(int row)
    {
        var tops = ChunkTops();
        var chunks = Store.Chunks;
        int lo = 0, hi = Math.Min(chunks.Length, tops.Length - 1);
        while (lo < hi) // the last chunk starting at or before the row
        {
            var mid = (lo + hi) >> 1;
            if (chunks[mid].Start <= row) lo = mid + 1;
            else hi = mid;
        }
        if (--lo < 0) return row * (double)DefaultRowPixels;
        var c = chunks[lo];
        var y = tops[lo];
        for (var k = 0; k < c.RowCount && c.Start + k < row; k++) y += Pixels(c.Rows[k]);
        return row > c.End ? y + (row - c.End) * (double)DefaultRowPixels : y;
    }

    /// <summary>The row under a place; hidden ones are never hit.</summary>
    public int RowAt(double y)
    {
        if (y < 0) y = 0;
        var tops = ChunkTops();
        var chunks = Store.Chunks;
        int lo = 0, hi = Math.Min(chunks.Length, tops.Length - 1);
        while (lo < hi)
        {
            var mid = (lo + hi) >> 1;
            if (tops[mid] <= y) lo = mid + 1;
            else hi = mid;
        }
        var row = 0;
        double top = 0, normal = DefaultRowPixels;
        if (--lo >= 0)
        {
            var c = chunks[lo];
            top = tops[lo];
            for (var k = 0; k < c.RowCount; k++)
            {
                var h = Pixels(c.Rows[k]);
                if (y < top + h) return c.Start + k;
                top += h;
            }
            row = c.End;
        }
        if (normal > 0) row += (int)Math.Min(CellRef.MaxRows, (y - top) / normal);
        else row = CellRef.MaxRows - 1;
        return Math.Min(row, CellRef.MaxRows - 1);
    }
}

/// <summary>Excel's column widths: characters of the normal font's widest digit, rounded to pixels in its own way.</summary>
public static class ColumnWidths
{
    /// <summary>The file's width (with padding) in pixels.</summary>
    public static int ToPixels(double width, int digit) => width <= 0 ? 0 : (int)Math.Floor((256 * width + Math.Floor(128.0 / digit)) / 256 * digit);

    /// <summary>Pixels as the file's width.</summary>
    public static double ToWidth(int pixels, int digit) => Math.Floor((double)pixels / digit * 256) / 256;

    /// <summary>Room left and right of the text and for the grid line.</summary>
    public static int Padding(int digit) => 2 * (int)Math.Ceiling(digit / 4.0) + 1;

    /// <summary>A column of a sheet without any width: 8 digits and padding, rounded up to 8 pixels.</summary>
    public static int DefaultPixels(int characters, int digit) => (characters * digit + Padding(digit) + 7) / 8 * 8;

    /// <summary>The number Excel shows for a width ("8.43").</summary>
    public static double ToCharacters(int pixels, int digit)
    {
        var one = digit + Padding(digit);
        return pixels < one ? Math.Round((double)pixels / one, 2) : Math.Floor((double)(pixels - Padding(digit)) / digit * 100 + 0.5) / 100;
    }

    public static int FromCharacters(double characters, int digit) => characters < 1 ? (int)Math.Round(characters * (digit + Padding(digit))) : (int)Math.Truncate(characters * digit + Padding(digit) + 0.5);

    /// <summary>Width of the widest digit at 100 % for fonts workbooks usually have; a view measures the real one.</summary>
    public static int DigitOf(CellFont f)
    {
        var em = f.Size * 96 / 72;
        var ratio = f.Name.ToLowerInvariant() switch
        {
            "arial" or "helvetica" or "liberation sans" or "arial ce" => 0.556, "times new roman" or "cambria" => 0.5, "verdana" => 0.636, "tahoma" => 0.546, "segoe ui" => 0.539, "aptos narrow" => 0.49, "aptos" => 0.561,
            "consolas" => 0.55, "courier new" => 0.6, "arial narrow" => 0.456, "century gothic" => 0.554, "trebuchet ms" => 0.524, "georgia" => 0.614, _ => 0.507,
        };
        return Math.Max(1, (int)Math.Round(em * ratio));
    }
}
