using System.Runtime.CompilerServices;

namespace BetterNotepad.Sheet.Formulas;

/// <summary>Finding a value in a list the way MATCH, VLOOKUP and XLOOKUP do.</summary>
internal static class Search
{
    /// <summary>One row or column of an array seen as a list.</summary>
    public readonly struct Vector(CellValue[,] table, int fixedIndex, bool column)
    {
        public readonly CellValue[,] Table = table;
        public readonly int Fixed = fixedIndex;
        public readonly bool IsColumn = column;
        public int Length => Table.GetLength(IsColumn ? 0 : 1);
        public CellValue this[int i] => IsColumn ? Table[i, Fixed] : Table[Fixed, i];
    }

    /// <summary>Exact-match indexes of large columns, kept as long as the array they were built from.</summary>
    private static readonly ConditionalWeakTable<CellValue[,], Dictionary<(int, bool), Dictionary<(ValueKind, double, string?), int>>> Indexes = new();

    private static (ValueKind, double, string?) Key(in CellValue v) => v.Kind == ValueKind.Text ? (v.Kind, 0, v.Text.ToUpperInvariant()) : (v.Kind, v.Number, null);

    private static bool Same(in CellValue a, in CellValue b) =>
        a.Kind == b.Kind && (a.Kind == ValueKind.Text ? string.Equals(a.Text, b.Text, StringComparison.OrdinalIgnoreCase) : a.Kind != ValueKind.Empty && a.Number == b.Number);

    public static int Exact(Vector list, CellValue value, bool wildcards, bool reverse = false)
    {
        if (value.Kind == ValueKind.Empty) value = CellValue.Of(0.0);
        if (value.Kind == ValueKind.Text && wildcards && Wildcard.Has(value.Text))
        {
            for (var k = 0; k < list.Length; k++)
            {
                var i = reverse ? list.Length - 1 - k : k;
                if (list[i].Kind == ValueKind.Text && Wildcard.Matches(value.Text, list[i].Text)) return i;
            }
            return -1;
        }
        if (!reverse && list.Length > 512)
        {
            var byVector = Indexes.GetOrCreateValue(list.Table);
            if (!byVector.TryGetValue((list.Fixed, list.IsColumn), out var index))
            {
                byVector[(list.Fixed, list.IsColumn)] = index = new();
                for (var i = 0; i < list.Length; i++)
                    if (list[i].Kind != ValueKind.Empty) index.TryAdd(Key(list[i]), i);
            }
            return index.GetValueOrDefault(Key(value), -1);
        }
        for (var k = 0; k < list.Length; k++)
        {
            var i = reverse ? list.Length - 1 - k : k;
            if (Same(list[i], value)) return i;
        }
        return -1;
    }

    /// <summary>The approximate match of sorted lists: the last value not beyond the one sought, among values of its type.</summary>
    public static int Sorted(Vector list, CellValue value)
    {
        if (value.Kind == ValueKind.Empty) value = CellValue.Of(0.0);
        int lo = 0, hi = list.Length - 1, best = -1;
        while (lo <= hi)
        {
            var mid = (lo + hi) / 2;
            var probe = mid;
            // Values of other types (and blanks) are stepped over.
            while (probe <= hi && list[probe].Kind != value.Kind) probe++;
            if (probe > hi) { hi = mid - 1; continue; }
            var c = Values.Compare(list[probe], value);
            if (c == 0)
            {
                // A hit ends the halving; of equal neighbours the last one counts.
                while (probe + 1 < list.Length && list[probe + 1].Kind == value.Kind && Values.Compare(list[probe + 1], value) == 0) probe++;
                return probe;
            }
            if (c <= 0)
            {
                best = probe;
                lo = probe + 1;
            }
            else hi = mid - 1;
        }
        return best;
    }

    /// <summary>MATCH with -1 goes through the list from the start and ends at the first value that is less.</summary>
    public static int Descending(Vector list, CellValue value)
    {
        if (value.Kind == ValueKind.Empty) value = CellValue.Of(0.0);
        var best = -1;
        for (var i = 0; i < list.Length; i++)
        {
            if (list[i].Kind != value.Kind) continue;
            var c = Values.Compare(list[i], value);
            if (c < 0) break;
            best = i;
            if (c == 0) break;
        }
        return best;
    }

    /// <summary>XLOOKUP / XMATCH: match mode 0 exact, -1 next smaller, 1 next larger, 2 wildcard; search mode 1, -1, 2, -2.</summary>
    public static int Extended(Vector list, CellValue value, int match, int search)
    {
        Args.Require(match is -1 or 0 or 1 or 2 or 3 && search is -2 or -1 or 1 or 2 && !(match == 2 && Math.Abs(search) == 2), CellError.Value);
        if (value.Kind == ValueKind.Empty)
        {
            // Nothing is found in the first cell holding nothing.
            for (var k = 0; k < list.Length; k++)
                if (list[search < 0 ? list.Length - 1 - k : k].IsEmpty) return search < 0 ? list.Length - 1 - k : k;
            if (match is not (1 or -1)) return -1;
            value = CellValue.Of("");
        }
        if (match == 3)
        {
            var regex = new System.Text.RegularExpressions.Regex(value.Kind == ValueKind.Text ? value.Text : value.ToString(), System.Text.RegularExpressions.RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
            for (var k = 0; k < list.Length; k++)
                if (list[search < 0 ? list.Length - 1 - k : k] is var v && !v.IsError && regex.IsMatch(v.ToString())) return search < 0 ? list.Length - 1 - k : k;
            return -1;
        }
        if (Math.Abs(search) == 2)
        {
            // A descending list is the ascending one from its end.
            int lo = 0, hi = list.Length - 1;
            while (lo <= hi)
            {
                var mid = (lo + hi) / 2;
                var c = Values.Compare(list[At(mid)], value);
                if (c == 0)
                {
                    // Of equal ones the first in ascending order.
                    while (mid > 0 && !list[At(mid - 1)].IsError && list[At(mid - 1)].Kind == value.Kind && Values.Compare(list[At(mid - 1)], value) == 0) mid--;
                    return At(mid);
                }
                if (c < 0) lo = mid + 1;
                else hi = mid - 1;
            }
            // Between hi (the next smaller) and lo (the next larger).
            var beside = match == -1 ? hi : match == 1 ? lo : -1;
            return beside >= 0 && beside < list.Length && !list[At(beside)].IsError ? At(beside) : -1;

            int At(int k) => search == 2 ? k : list.Length - 1 - k;
        }
        var exact = Exact(list, value, match == 2, search == -1);
        if (exact >= 0 || match is 0 or 2) return exact;
        var best = -1;
        var near = CellValue.Empty;
        var blank = -1;
        for (var k = 0; k < list.Length; k++)
        {
            var i = search == -1 ? list.Length - 1 - k : k;
            var v = list[i];
            if (v.IsError) continue;
            // Every number is less than every text; a blank cell is beyond them all.
            if (v.IsEmpty)
            {
                if (match > 0 && blank < 0) blank = i;
                continue;
            }
            var c = Values.Compare(v, value);
            if (match < 0 ? c > 0 : c < 0) continue;
            if (best < 0 || (match < 0 ? Values.Compare(v, near) > 0 : Values.Compare(v, near) < 0)) (best, near) = (i, v);
        }
        return best < 0 ? blank : best;
    }
}

internal static partial class FunctionLibrary
{
    private static Search.Vector Line(CellValue[,] t)
    {
        Args.Require(t.GetLength(0) == 1 || t.GetLength(1) == 1, CellError.NA);
        return new Search.Vector(t, 0, t.GetLength(0) != 1);
    }

    /// <summary>A block inside a reference.</summary>
    private static Operand Part(in Area a, int row, int column, int rows, int columns)
    {
        int top = a.Range.Top + row, left = a.Range.Left + column;
        Args.Require(rows >= 1 && columns >= 1 && top >= 0 && left >= 0 && (long)top + rows <= CellRef.MaxRows && (long)left + columns <= CellRef.MaxColumns, CellError.Ref);
        return new Operand(new RefValue(new Area(a.Sheet, new CellRange(top, left, top + rows - 1, left + columns - 1))));
    }

    /// <summary>What looking through a single value gives: nothing is found in a number, text is no list at all.</summary>
    private static CellError NoList(Evaluator ev, in CellValue v) => v.Kind == ValueKind.Text && !ev.TryNumber(v.Text, out _) ? CellError.Value : CellError.NA;

    private static Operand Table2D(Evaluator ev, Operand[] a, bool vertical)
    {
        var value = ev.Single(a[0]);
        var index = ev.Int(a, 2);
        var approximate = a.Length < 4 || ev.Flag(a, 3);
        // A single value is no table to look through.
        if (a[1].Ref is null && a[1].Value.Kind is not (ValueKind.Array or ValueKind.Error)) return NoList(ev, a[1].Value);
        if (a[1].Ref is { Areas: [var area] })
        {
            // Only the column searched is read, and then the one cell.
            var range = area.Range;
            var first = ev.Read(new Area(area.Sheet, vertical ? range with { Right = range.Left } : range with { Bottom = range.Top }));
            var searched = new Search.Vector(first, 0, vertical);
            var at = approximate ? Search.Sorted(searched, value) : Search.Exact(searched, value, true);
            if (at < 0) return CellError.NA;
            Args.Require(index >= 1, CellError.Value);
            Args.Require(index <= (vertical ? range.Columns : range.Rows), CellError.Ref);
            return ev.Cell(area.Sheet, range.Top + (vertical ? at : index - 1), range.Left + (vertical ? index - 1 : at));
        }
        var table = ev.Table(a[1]);
        var across = table.GetLength(vertical ? 1 : 0);
        var list = new Search.Vector(table, 0, vertical);
        var i = approximate ? Search.Sorted(list, value) : Search.Exact(list, value, true);
        if (i < 0) return CellError.NA;
        Args.Require(index >= 1, CellError.Value);
        Args.Require(index <= across, CellError.Ref);
        var (row, column) = vertical ? (i, index - 1) : (index - 1, i);
        return row < table.GetLength(0) && column < table.GetLength(1) ? table[row, column] : CellValue.Empty;
    }

    private static Operand AddressOf(Evaluator ev, Operand[] a)
    {
        int row = ev.Int(a, 0), column = ev.Int(a, 1), kind = ev.Int(a, 2, 1);
        var a1 = !a.Has(3) || ev.Flag(a, 3);
        Args.Require(kind is >= 1 and <= 4 && a.Has(0) && a.Has(1), CellError.Value);
        var rowAbsolute = kind is 1 or 2;
        var columnAbsolute = kind is 1 or 3;
        string cell;
        if (a1)
        {
            Args.Require(row is >= 1 and <= CellRef.MaxRows && column is >= 1 and <= CellRef.MaxColumns, CellError.Value);
            cell = (columnAbsolute ? "$" : "") + CellRef.ColumnName(column - 1) + (rowAbsolute ? "$" : "") + row;
        }
        else
        {
            Args.Require((!rowAbsolute || row is >= 1 and <= CellRef.MaxRows) && (!columnAbsolute || column is >= 1 and <= CellRef.MaxColumns) && Math.Abs(row) <= CellRef.MaxRows && Math.Abs(column) <= CellRef.MaxColumns, CellError.Value);
            cell = (ev.Options.Polish ? "W" : "R") + (rowAbsolute ? row.ToString() : row == 0 ? "" : "[" + row + "]") + (ev.Options.Polish ? "K" : "C") + (columnAbsolute ? column.ToString() : column == 0 ? "" : "[" + column + "]");
        }
        if (!a.Has(4)) return cell;
        var sheet = ev.Str(a, 4);
        return (ReferenceText.NeedsQuotes(sheet.StartsWith('[') && sheet.IndexOf(']') is > 0 and var close ? sheet[(close + 1)..] : sheet) ? "'" + sheet.Replace("'", "''") + "'" : sheet) + "!" + cell;
    }

    /// <summary>A reference written in R1C1 form, for INDIRECT.</summary>
    private static string? FromR1C1(string text, int row, int column)
    {
        var bang = text.LastIndexOf('!');
        var prefix = bang < 0 ? "" : text[..(bang + 1)];
        var corners = text[(bang + 1)..].ToUpperInvariant().Split(':');
        if (corners.Length > 2) return null;
        var written = new string[corners.Length];
        for (var i = 0; i < corners.Length; i++)
        {
            var s = corners[i];
            var p = 0;
            int? r = Part(s, ref p, 'R', 'W', row), c = Part(s, ref p, 'C', 'K', column);
            if (p != s.Length || r is null && c is null) return null;
            if (r is < 0 or >= CellRef.MaxRows || c is < 0 or >= CellRef.MaxColumns) return null;
            written[i] = (c is { } x ? CellRef.ColumnName(x) : "") + (r is { } y ? (y + 1).ToString() : "");
        }
        if (written.Length == 1 && !(char.IsLetter(written[0][0]) && char.IsDigit(written[0][^1]))) written = [written[0], written[0]];
        return prefix + string.Join(':', written);

        static int? Part(string s, ref int p, char letter, char polish, int here)
        {
            if (p >= s.Length || s[p] != letter && s[p] != polish) return null;
            p++;
            var relative = p < s.Length && s[p] == '[';
            if (relative) p++;
            var from = p;
            if (p < s.Length && s[p] == '-') p++;
            while (p < s.Length && char.IsAsciiDigit(s[p])) p++;
            if (p == from) return relative ? null : here;
            var n = int.Parse(s.AsSpan(from, p - from), Evaluator.Invariant);
            if (relative) p++;
            return relative ? here + n : n - 1;
        }
    }

    static partial void RegisterLookup()
    {
        Fn("VLOOKUP", 3, 4, "SRCS", (ev, a) => Table2D(ev, a, true));
        Fn("HLOOKUP", 3, 4, "SRCS", (ev, a) => Table2D(ev, a, false));
        // Arrays are computed whole here also in old formulas: LOOKUP(2,1/(A1:A9=x),B1:B9) and INDEX((…)*(…),0) rely on it.
        Fn("LOOKUP", 2, 3, "SA", (ev, a) =>
        {
            var value = ev.Single(a[0]);
            var table = ev.Given(a[1]);
            var wide = table.GetLength(1) > table.GetLength(0);
            var list = new Search.Vector(table, 0, !wide);
            var i = Search.Sorted(list, value);
            if (i < 0) return CellError.NA;
            if (a.Length < 3) return wide ? table[table.GetLength(0) - 1, i] : table[i, table.GetLength(1) - 1];
            // A single cell stands for the first of as many as there are to look through.
            if (a[2].Ref is { IsSingleCell: true } first && table.Length > 1) return Part(first.Areas[0], wide ? 0 : i, wide ? i : 0, 1, 1) is var cell ? ev.Single(cell) : default;
            var result = Line(ev.Given(a[2]));
            return i < result.Length ? result[i] : CellError.NA;
        });
        Fn("MATCH", 2, 3, "SRC", (ev, a) =>
        {
            var value = ev.Single(a[0]);
            var type = ev.Num(a, 2, 1);
            // A single value given directly is no list.
            if (a[1].Ref is null && a[1].Value.Kind is not (ValueKind.Array or ValueKind.Error)) return NoList(ev, a[1].Value);
            var list = Line(ev.Table(a[1]));
            var i = type == 0 ? Search.Exact(list, value, true) : type < 0 ? Search.Descending(list, value) : Search.Sorted(list, value);
            return i < 0 ? CellError.NA : i + 1;
        });
        Fn("XMATCH", 2, 4, "SRSS", (ev, a) =>
        {
            var i = Search.Extended(Line(ev.Table(a[1])), ev.Single(a[0]), ev.Int(a, 2), ev.Int(a, 3, 1));
            return i < 0 ? CellError.NA : i + 1;
        });
        Fn("XLOOKUP", 3, 6, "SRRRSS", (ev, a) =>
        {
            var table = ev.Table(a[1]);
            var list = Line(table);
            var vertical = list.IsColumn;
            var size = a[2].Ref is { Areas: [var whole] } ? vertical ? whole.Range.Rows : whole.Range.Columns : ev.Table(a[2]).GetLength(vertical ? 0 : 1);
            Args.Require(size == (a[1].Ref is { Areas: [var sought] } ? vertical ? sought.Range.Rows : sought.Range.Columns : list.Length), CellError.Value);
            var i = Search.Extended(list, ev.Single(a[0]), ev.Int(a, 4), ev.Int(a, 5, 1));
            if (i < 0) return a.Has(3) ? a[3] : CellError.NA;
            if (a[2].Ref is { } r)
            {
                var area = r.Areas[0];
                return vertical ? Part(area, i, 0, 1, area.Range.Columns) : Part(area, 0, i, area.Range.Rows, 1);
            }
            var result = ev.Table(a[2]);
            var picked = ev.NewArray(vertical ? 1 : result.GetLength(0), vertical ? result.GetLength(1) : 1);
            for (var k = 0; k < picked.Length; k++)
                picked[vertical ? 0 : k, vertical ? k : 0] = vertical ? result[i, k] : result[k, i];
            return picked.Length == 1 ? picked[0, 0] : picked;
        });

        Fn("INDEX", 2, 4, "ASSS", (ev, a) =>
        {
            Args.Require(a[0].Ref is not null || !a[0].Value.IsEmpty, CellError.Value);
            var rowGiven = a.Has(1);
            int row = ev.Whole(a, 1), column = ev.Whole(a, 2);
            Args.Require(row >= 0 && column >= 0, CellError.Value);
            if (a[0].Ref is { } r)
            {
                var which = ev.Int(a, 3, 1);
                Args.Require(which >= 1, CellError.Value);
                Args.Require(which <= r.Areas.Length, CellError.Ref);
                var area = r.Areas[which - 1];
                int rows = area.Range.Rows, columns = area.Range.Columns;
                // With one row, a single index counts columns.
                if (a.Length == 2 && rows == 1) (row, column) = (1, row);
                else if (a.Length == 2 && columns > 1) Args.Require(rows == 1, CellError.Ref);
                Args.Require(row <= rows && column <= columns, CellError.Ref);
                return Part(area, row == 0 ? 0 : row - 1, column == 0 ? 0 : column - 1, row == 0 ? rows : 1, column == 0 ? columns : 1);
            }
            var t = ev.Table(a[0]);
            int n = t.GetLength(0), m = t.GetLength(1);
            if (a.Length == 2 && n == 1) (row, column) = (1, row);
            else if (a.Length == 2 && m == 1) column = 1;
            Args.Require(row <= n && column <= m && (rowGiven || a.Has(2)), CellError.Ref);
            if (row > 0 && column > 0) return t[row - 1, column - 1];
            var part = new CellValue[row == 0 ? n : 1, column == 0 ? m : 1];
            for (var i = 0; i < part.GetLength(0); i++)
                for (var j = 0; j < part.GetLength(1); j++) part[i, j] = t[row == 0 ? i : row - 1, column == 0 ? j : column - 1];
            return part;
        });
        Fn("OFFSET", 3, 5, "RSSSS", (ev, a) =>
        {
            if (a[0].Ref is not { Areas.Length: 1 } r) return NoReference(a[0]);
            var area = r.Areas[0];
            int rows = ev.Int(a, 3, area.Range.Rows), columns = ev.Int(a, 4, area.Range.Columns);
            int down = ev.Whole(a, 1), right = ev.Whole(a, 2);
            Args.Require(rows != 0 && columns != 0, CellError.Ref);
            // Negative sizes reach up and to the left.
            if (rows < 0) { down += rows + 1; rows = -rows; }
            if (columns < 0) { right += columns + 1; columns = -columns; }
            return Part(area, down, right, rows, columns);
        }, isVolatile: true);
        Fn("INDIRECT", 1, 2, "SS", (ev, a) =>
        {
            var text = ev.Str(a, 0).Trim();
            if (a.Has(1) && !ev.Flag(a, 1)) text = FromR1C1(text, ev.Row, ev.Column) ?? throw new EvalError(CellError.Ref);
            if (text.Length == 0) return CellError.Ref;
            Node node;
            try { node = Parser.Parse(text, ev.Row, ev.Column); }
            catch (FormulaException) { return CellError.Ref; }
            if (node is not (RefNode or NameNode or StructuredNode or BinaryNode { Operator: ":" })) return CellError.Ref;
            var o = ev.Eval(node);
            return o.Ref is null ? CellError.Ref : o;
        }, isVolatile: true);

        Lazy("CHOOSE", 2, 255, (ev, a) =>
        {
            var index = ev.Value(ev.Eval(a[0]));
            if (index.Kind != ValueKind.Array)
            {
                var i = (int)Math.Floor(ev.Number(index));
                return i >= 1 && i < a.Length ? ev.Eval(a[i]) : CellError.Value;
            }
            // An array of numbers picks whole ranges, also where one value would be wanted otherwise.
            var mode = ev.ArrayMode;
            ev.ArrayMode = true;
            var picks = a.Skip(1).Select(n => ev.Value(ev.Eval(n))).ToArray();
            ev.ArrayMode = mode;
            var source = index.Array;
            int rows = source.GetLength(0), columns = source.GetLength(1);
            foreach (var p in picks.Where(p => p.Kind == ValueKind.Array))
                (rows, columns) = (Math.Max(rows, p.Array.GetLength(0)), Math.Max(columns, p.Array.GetLength(1)));
            var r = ev.NewArray(rows, columns);
            for (var i = 0; i < rows; i++)
                for (var j = 0; j < columns; j++)
                {
                    var k = Evaluator.Element(index, i, j);
                    var n = k.IsError ? 0 : (int)Math.Floor(ev.Number(k));
                    r[i, j] = k.IsError ? k : n >= 1 && n <= picks.Length ? Evaluator.Element(picks[n - 1], i, j) : CellValue.Of(CellError.Value);
                }
            return r;
        });
        Fn("ROW", 0, 1, "R", (ev, a) => Positions(ev, a, true));
        Fn("COLUMN", 0, 1, "R", (ev, a) => Positions(ev, a, false));
        Fn("ROWS", 1, 1, "A", (ev, a) => a[0].Grid is { } g ? g.Cells.GetLength(0) : a[0].Ref is { Areas.Length: 1 } r ? r.Areas[0].Range.Rows : ev.Table(a[0]).GetLength(0));
        Fn("COLUMNS", 1, 1, "A", (ev, a) => a[0].Grid is { } g ? g.Cells.GetLength(1) : a[0].Ref is { Areas.Length: 1 } r ? r.Areas[0].Range.Columns : ev.Table(a[0]).GetLength(1));
        Fn("AREAS", 1, 1, "R", (_, a) => a[0].Ref is { } r ? r.Areas.Length : CellError.Value);
        Fn("ADDRESS", 2, 5, "S", AddressOf);
        Fn("FORMULATEXT", 1, 1, "R", (ev, a) =>
        {
            if (a[0].Ref is not { } r) return CellError.NA;
            var area = r.Areas[0];
            if (area.Range.IsSingle || !ev.ArrayMode) return TextOf(area.Range.Top, area.Range.Left);
            var (rows, columns) = ev.Extent(area);
            var each = ev.NewArray(rows, columns);
            for (var i = 0; i < rows; i++)
                for (var j = 0; j < columns; j++) each[i, j] = TextOf(area.Range.Top + i, area.Range.Left + j);
            return each;

            CellValue TextOf(int row, int column) =>
                ev.Source.Formula(area.Sheet, row, column) is { } f ? CellValue.Of(f.StartsWith("TABLE(", StringComparison.Ordinal) ? DataTableText(f, ev.Options) : "=" + FormulaText.ToDisplay(f, FormulaLocale.For(ev.Options.Polish, ev.Options.DecimalSeparator == ','))) : CellValue.Of(CellError.NA);
        });
        // The first argument may be the table and the second one text with all names: the form of the oldest versions.
        Fn("GETPIVOTDATA", 2, 254, "RR" + new string('S', 1), (ev, a) =>
        {
            var old = a[0].Ref is not null && a[1].Ref is null;
            var place = old ? a[0] : a[1];
            if (place.Ref is not { } r) return place.Value is { IsError: true } e ? e : CellError.Ref;
            var name = ev.Str(a, old ? 1 : 0);
            if (!old && a.Length % 2 != 0) return CellError.Ref;
            var area = r.Areas[0];
            return ev.Source.PivotValue(area.Sheet, area.Range.Top, area.Range.Left, old ? null : name, old ? [] : [.. a.Skip(2).Select(x => ev.Single(x))], old ? name : null);
        });
        // The link itself is followed by the view; the cell shows the friendly text.
        Fn("HYPERLINK", 1, 2, "SS", (ev, a) => a.Length > 1 ? ev.Single(a[1]) : CellValue.Of(ev.Str(a, 0)));
    }

    /// <summary>"=TABLE(B3,B2)": the input cell for the values above a data table, and the one for those beside it.</summary>
    private static string DataTableText(string formula, CalcOptions options)
    {
        var f = formula["TABLE(".Length..].Split(',');
        return "=" + (options.Polish ? "TABELA(" : "TABLE(") + (f[0] == "0" ? "" : f[1]) + (options.DecimalSeparator == ',' ? ';' : ',') + (f[0] == "1" ? "" : f[2]) + ")";
    }

    /// <summary>An error in place of a reference ("ROW(#REF!)") is the result.</summary>
    private static Operand NoReference(in Operand a) => a.Value is { IsError: true } e ? e : CellError.Value;

    private static Operand Positions(Evaluator ev, Operand[] a, bool rows)
    {
        if (a.Length == 0) return (rows ? ev.Row : ev.Column) + 1;
        if (a[0].Ref is not { Areas.Length: 1 } r) return NoReference(a[0]);
        var range = r.Areas[0].Range;
        var first = (rows ? range.Top : range.Left) + 1;
        var count = rows ? range.Rows : range.Columns;
        if (count == 1 || !ev.ArrayMode) return first;
        var result = ev.NewArray(rows ? count : 1, rows ? 1 : count);
        for (var i = 0; i < count; i++) result[rows ? i : 0, rows ? 0 : i] = CellValue.Of((double)(first + i));
        return result;
    }
}
