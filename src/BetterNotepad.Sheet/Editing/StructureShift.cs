namespace BetterNotepad.Sheet;

/// <summary>
/// Rows or columns put in (Count &gt; 0) or taken out (Count &lt; 0) at a place, over the whole sheet or only between two columns / rows
/// (inserting cells). Says where every cell and range goes.
/// </summary>
public readonly record struct StructureShift(bool Rows, int At, int Count, int BandFrom, int BandTo)
{
    public static StructureShift OfRows(int at, int count) => new(true, at, count, 0, CellRef.MaxColumns - 1);
    public static StructureShift OfColumns(int at, int count) => new(false, at, count, 0, CellRef.MaxRows - 1);

    /// <summary>The way back: what was put in is taken out. What was taken out has no place to come back to.</summary>
    public StructureShift Reversed => this with { Count = -Count };

    private int Max => (Rows ? CellRef.MaxRows : CellRef.MaxColumns) - 1;

    /// <summary>Whole rows or columns, not only a band of cells.</summary>
    public bool IsWhole => BandFrom == 0 && BandTo == (Rows ? CellRef.MaxColumns : CellRef.MaxRows) - 1;

    /// <summary>New place of a single index; -1 when it is gone.</summary>
    public int Map(int i) => Count > 0 ? i < At ? i : i + Count > Max ? -1 : i + Count : i < At ? i : i < At - Count ? -1 : i + Count;

    /// <summary>New place of a stretch; null when nothing of it is left.</summary>
    public (int From, int To)? Map(int from, int to)
    {
        if (Count > 0)
        {
            if (to < At) return (from, to);
            var f = from >= At ? from + Count : from;
            return f > Max ? null : (f, Math.Min(Max, to + Count));
        }
        int end = At - Count; // first one behind the removed
        if (to < At) return (from, to);
        if (from >= end) return (from + Count, to == Max && to > from ? to : to + Count); // a range reaching the edge keeps reaching it
        int nf = from < At ? from : At, nt = to >= end ? to == Max && to > from ? to : to + Count : At - 1;
        return nt < nf ? null : (nf, nt);
    }

    public CellRef? Map(CellRef c)
    {
        var other = Rows ? c.Column : c.Row;
        if (other < BandFrom || other > BandTo) return c;
        var i = Map(Rows ? c.Row : c.Column);
        return i < 0 ? null : Rows ? c with { Row = i } : c with { Column = i };
    }

    /// <summary>New place of a range; null when it is gone. A range reaching out of the band stays.</summary>
    public CellRange? Map(CellRange r)
    {
        if (Rows ? r.Left < BandFrom || r.Right > BandTo : r.Top < BandFrom || r.Bottom > BandTo) return Trim(r);
        var max = Max;
        var (from, to) = Rows ? (r.Top, r.Bottom) : (r.Left, r.Right);
        if (from == 0 && to == max) return r; // a whole column stays one
        return Map(from, to) is { } m ? Rows ? r with { Top = m.From, Bottom = m.To } : r with { Left = m.From, Right = m.To } : null;
    }

    /// <summary>Cells taken out from a whole end of a range shorten it, although what stood beside them comes in their place.</summary>
    private CellRange Trim(CellRange r)
    {
        if (Count > 0 || (Rows ? r.Top < At || r.Bottom >= At - Count : r.Left < At || r.Right >= At - Count)) return r;
        if (Rows) return BandFrom <= r.Left && BandTo >= r.Left ? r with { Left = BandTo + 1 } : BandFrom <= r.Right && BandTo >= r.Right ? r with { Right = BandFrom - 1 } : r;
        return BandFrom <= r.Top && BandTo >= r.Top ? r with { Top = BandTo + 1 } : BandFrom <= r.Bottom && BandTo >= r.Bottom ? r with { Bottom = BandFrom - 1 } : r;
    }

    public Seq<CellRange> Map(Seq<CellRange> ranges)
    {
        List<CellRange>? next = null;
        for (var i = 0; i < ranges.Count; i++)
        {
            var m = Map(ranges[i]);
            if (next is null && m == ranges[i]) continue;
            if (next is null)
            {
                next = new List<CellRange>(ranges.Count);
                next.AddRange(ranges.Span[..i]);
            }
            if (m is { } v) next.Add(v);
        }
        return next is null ? ranges : Seq<CellRange>.Of(next);
    }
}
