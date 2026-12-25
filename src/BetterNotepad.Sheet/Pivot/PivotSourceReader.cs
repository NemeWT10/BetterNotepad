using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Sheet.Pivots;

/// <summary>Reads the source of a pivot table from the sheets: where it is now, the names of its columns, all rows.</summary>
internal static class PivotSourceReader
{
    /// <summary>Times are kept to the second, as the file can hold them; otherwise every refresh would find other items.</summary>
    internal static double Seconds(double v, bool date1904) =>
        v == Math.Floor(v) || SheetDates.FromSerial(Math.Floor(v), date1904) is not { } day ? v : SheetDates.ToSerial(day.AddSeconds(Math.Round((v - Math.Floor(v)) * 86400)), date1904);

    /// <summary>The cells a source means at this moment, header included. Throws the reason when there are none.</summary>
    public static (Worksheet Sheet, CellRange Range) Find(Workbook w, PivotSource source)
    {
        switch (source)
        {
            case PivotOutsideSource o: throw new PivotException(o.Refusal, name: o.Text);
            case PivotRangeSource r: return w.Sheet(r.Sheet) is { } s ? (s, Used(s, r.Range)) : throw new PivotException(PivotRefusal.SourceGone, name: r.Sheet);
            case PivotNamedSource n:
                if (w.Table(n.Name, out var on) is { } t) return t.HasHeader ? (on!, t.Range with { Bottom = t.Body.Bottom }) : throw new PivotException(PivotRefusal.SourceHeaderMissing, t.Range, n.Name);
                var from = n.Sheet is null ? null : w.Sheet(n.Sheet);
                if (w.Name(n.Name, from ?? w.Active) is not { } name) throw new PivotException(PivotRefusal.SourceGone, name: n.Name);
                return Reference(w, name.Formula, name.Sheet ?? from ?? w.Active) is { } a ? (a.Sheet, Used(a.Sheet, a.Range)) : throw new PivotException(PivotRefusal.SourceGone, name: n.Name);
            default: throw new PivotException(PivotRefusal.SourceGone);
        }
    }

    /// <summary>What a formula refers to ("Sheet1!$A$1:$C$9", OFFSET(…)); null when it gives no single range.</summary>
    public static (Worksheet Sheet, CellRange Range)? Reference(Workbook w, string formula, Worksheet from)
    {
        try
        {
            var e = new Evaluator(w, new CalcOptions());
            e.Set(from.Index, 0, 0, false);
            if (e.Eval(Parser.Parse(formula)).Ref is { Areas: [var a] }) return (w.Sheets[a.Sheet], a.Range);
        }
        catch (Exception e) when (e is FormulaException or EvalError) { }
        return null;
    }

    /// <summary>Whole columns end with the last used row.</summary>
    private static CellRange Used(Worksheet s, CellRange r)
    {
        if (r.Bottom < CellRef.MaxRows - 1 && r.Right < CellRef.MaxColumns - 1) return r;
        s.WaitLoaded();
        return s.UsedRange is { } u ? r with { Bottom = r.Bottom == CellRef.MaxRows - 1 ? Math.Max(r.Top, u.Bottom) : r.Bottom, Right = r.Right == CellRef.MaxColumns - 1 ? Math.Max(r.Left, u.Right) : r.Right } : r with { Bottom = r.Top, Right = r.Left };
    }

    /// <summary>The names of the columns; equal ones get a number, an empty one is refused.</summary>
    public static string[] Names(Worksheet s, CellRange range)
    {
        s.WaitLoaded();
        var names = new List<string>();
        for (var c = range.Left; c <= range.Right; c++)
        {
            var v = s.Value(range.Top, c);
            var text = v.Kind == ValueKind.Text ? v.Text : s.Text(range.Top, c).Text;
            if (text.Length == 0) throw new PivotException(PivotRefusal.SourceHeaderMissing, new CellRange(range.Top, c, range.Top, c));
            var free = text;
            for (var i = 2; names.Exists(n => string.Equals(n, free, StringComparison.OrdinalIgnoreCase)); i++) free = text + i.ToString(System.Globalization.CultureInfo.InvariantCulture);
            names.Add(free);
        }
        return [.. names];
    }

    /// <summary>
    /// Reads all rows below the header. <paramref name="known"/> gives for a column the values it had before: they keep their numbers, new
    /// ones follow. <paramref name="formats"/> takes the format of the first cell of each column.
    /// </summary>
    public static PivotRecords Read(Worksheet s, CellRange range, Func<int, Seq<PivotValue>> known, out (string Code, int? BuiltIn)[] formats)
    {
        s.WaitLoaded();
        var w = s.Workbook;
        int width = range.Columns, count = range.Rows - 1;
        var makers = new PivotRecordsReader.Maker[width];
        for (var c = 0; c < width; c++) makers[c] = new PivotRecordsReader.Maker(known(c), count);
        formats = new (string, int?)[width];
        for (var c = 0; c < width; c++) formats[c] = w.Styles[s.StyleId(range.Top + 1, range.Left + c)] is var f ? (f.NumberFormat, f.BuiltInFormat) : default;
        var dates = new sbyte[w.Styles.Count];
        // a shared text is looked up once for each column
        var texts = new Dictionary<int, int>[width];
        for (var i = 0; i < count; i++)
        {
            var row = s.Store.Row(range.Top + 1 + i);
            var at = CellStore.LowerBound(row, range.Left);
            for (var c = 0; c < width; c++)
            {
                if (at >= row.Length || row[at].Column != range.Left + c)
                {
                    makers[c].Add(default);
                    continue;
                }
                ref readonly var cell = ref row[at++];
                switch (cell.Kind)
                {
                    case CellKind.Number:
                        var style = cell.Style < dates.Length ? cell.Style : 0;
                        if (dates[style] == 0) dates[style] = (sbyte)(w.Styles.FormatOf(style).IsDate ? 1 : -1);
                        var date = dates[style] > 0 && cell.Number >= 0 && cell.Number <= SheetDates.MaxSerial;
                        makers[c].Number(date ? Seconds(cell.Number, w.Date1904) : cell.Number, date);
                        break;
                    case CellKind.Text when cell.Extra == 0 || s.Extras[cell.Extra].Text is null:
                        texts[c] ??= [];
                        if (texts[c].TryGetValue((int)cell.Number, out var place)) makers[c].Place(place);
                        else texts[c][(int)cell.Number] = makers[c].Add(PivotValue.Of(s.TextOf(cell)));
                        break;
                    case CellKind.Text: makers[c].Add(PivotValue.Of(s.TextOf(cell))); break;
                    case CellKind.Bool: makers[c].Add(PivotValue.Of(cell.Number != 0)); break;
                    case CellKind.Error: makers[c].Add(PivotValue.Of((CellError)(byte)cell.Number)); break;
                    default: makers[c].Add(default); break;
                }
            }
        }
        return new PivotRecords(count, Array.ConvertAll(makers, m => m.Finish(count)));
    }
}

/// <summary>Texts that differ only in case are one item.</summary>
internal sealed class PivotValueComparer : IEqualityComparer<PivotValue>
{
    public static readonly PivotValueComparer IgnoreCase = new();

    public bool Equals(PivotValue a, PivotValue b) => a.Kind == b.Kind && (a.Kind == PivotValueKind.Text ? string.Equals(a.Text, b.Text, StringComparison.CurrentCultureIgnoreCase) : a.Number.Equals(b.Number));

    public int GetHashCode(PivotValue v) => v.Kind == PivotValueKind.Text ? StringComparer.CurrentCultureIgnoreCase.GetHashCode(v.Text) : HashCode.Combine(v.Kind, v.Number);
}
