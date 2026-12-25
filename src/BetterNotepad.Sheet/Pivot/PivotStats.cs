namespace BetterNotepad.Sheet.Pivots;

/// <summary>Everything the functions of a value field need to know about a set of values; two sets can be put together.</summary>
internal struct PivotStats
{
    /// <summary>Values that are not blank, and the numbers among them.</summary>
    public long Count, Numbers;
    public double Sum, Min, Max, Product;
    private double _mean, _squares;
    /// <summary>The first error among the values, its code + 1.</summary>
    private byte _error;
    /// <summary>A result that is given instead of a computed one (calculated items and fields).</summary>
    public bool Fixed;

    public readonly bool IsEmpty => Count == 0 && !Fixed;
    public readonly CellError? Error => _error == 0 ? null : (CellError)(_error - 1);

    public void Add(double v)
    {
        if (Numbers == 0) (Min, Max, Product) = (v, v, v);
        else
        {
            if (v < Min) Min = v;
            if (v > Max) Max = v;
            Product *= v;
        }
        Count++;
        Numbers++;
        Sum += v;
        var d = v - _mean;
        _mean += d / Numbers;
        _squares += d * (v - _mean);
    }

    /// <summary>Texts and true / false are only counted.</summary>
    public void AddOther() => Count++;

    public void Add(CellError e)
    {
        Count++;
        if (_error == 0) _error = (byte)((byte)e + 1);
    }

    public void Add(in PivotStats o)
    {
        if (o._error != 0 && _error == 0) _error = o._error;
        Count += o.Count;
        if (o.Numbers == 0) return;
        if (Numbers == 0)
        {
            (Numbers, Sum, Min, Max, Product, _mean, _squares) = (o.Numbers, o.Sum, o.Min, o.Max, o.Product, o._mean, o._squares);
            return;
        }
        var n = (double)Numbers + o.Numbers;
        var d = o._mean - _mean;
        _squares += o._squares + d * d * Numbers * o.Numbers / n;
        _mean += d * o.Numbers / n;
        Numbers += o.Numbers;
        Sum += o.Sum;
        Min = Math.Min(Min, o.Min);
        Max = Math.Max(Max, o.Max);
        Product *= o.Product;
    }

    public readonly CellValue Result(PivotFunction f)
    {
        if (f == PivotFunction.Count) return CellValue.Of((double)Count);
        if (f == PivotFunction.CountNumbers) return CellValue.Of((double)Numbers);
        if (Error is { } e) return CellValue.Of(e);
        switch (f)
        {
            case PivotFunction.Sum: return CellValue.Of(Sum);
            case PivotFunction.Max: return CellValue.Of(Numbers == 0 ? 0 : Max);
            case PivotFunction.Min: return CellValue.Of(Numbers == 0 ? 0 : Min);
            case PivotFunction.Product: return CellValue.Of(Numbers == 0 ? 0 : Product);
            case PivotFunction.Average: return Numbers == 0 ? CellValue.Of(CellError.Div0) : CellValue.Of(Sum / Numbers);
        }
        var sample = f is PivotFunction.StdDev or PivotFunction.Var;
        if (Numbers < (sample ? 2 : 1)) return CellValue.Of(CellError.Div0);
        var v = Math.Max(0, _squares) / (sample ? Numbers - 1 : Numbers);
        return CellValue.Of(f is PivotFunction.StdDev or PivotFunction.StdDevP ? Math.Sqrt(v) : v);
    }
}
