using System.Globalization;
using BetterNotepad.Sheet.Editing;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Sheet;

public enum SortBy : byte { Values, CellColor, FontColor }

/// <summary>One level of a sort: a column (or a row when sorting left to right), by its number on the sheet. With a color: cells of that color come first (or last).</summary>
public sealed record SortKey(int Index, bool Descending = false, SortBy By = SortBy.Values, SheetColor Color = default)
{
    /// <summary>An order of its own, such as the names of the months: these texts come first, in this order, everything else after them as usual.</summary>
    public IReadOnlyList<string>? Order { get; init; }
}

/// <summary>Whether a sort was done; if not, the merged cells in its way.</summary>
public readonly record struct SortResult(bool Done, Seq<CellRange> Merged);

/// <summary>Sorting, duplicates, text to columns.</summary>
public sealed partial class WorkbookEditor
{
    /// <summary>
    /// The block of filled cells around a cell, up to empty rows and columns: what "sort", "filter" and Ctrl+A mean when only one cell is selected.
    /// </summary>
    public static CellRange CurrentRegion(Worksheet s, int row, int column)
    {
        if (s.TableAt(row, column) is { } t) return t.Range;
        var r = new CellRange(row, column, row, column);
        for (var grown = true; grown;)
        {
            grown = false;
            // up and down as far as it goes before the sides are looked at: those cost the whole height each time
            while (r.Top > 0 && Any(new CellRange(r.Top - 1, Math.Max(0, r.Left - 1), r.Top - 1, Math.Min(CellRef.MaxColumns - 1, r.Right + 1)))) (r, grown) = (r with { Top = r.Top - 1 }, true);
            while (r.Bottom < CellRef.MaxRows - 1 && Any(new CellRange(r.Bottom + 1, Math.Max(0, r.Left - 1), r.Bottom + 1, Math.Min(CellRef.MaxColumns - 1, r.Right + 1)))) (r, grown) = (r with { Bottom = r.Bottom + 1 }, true);
            if (r.Left > 0 && Any(new CellRange(Math.Max(0, r.Top - 1), r.Left - 1, r.Bottom + 1, r.Left - 1))) (r, grown) = (r with { Left = r.Left - 1 }, true);
            if (r.Right < CellRef.MaxColumns - 1 && Any(new CellRange(Math.Max(0, r.Top - 1), r.Right + 1, r.Bottom + 1, r.Right + 1))) (r, grown) = (r with { Right = r.Right + 1 }, true);
        }
        // the cell itself may be empty: its border row or column does not belong to the block then
        while (r.Rows > 1 && !Any(r with { Bottom = r.Top })) r = r with { Top = r.Top + 1 };
        while (r.Rows > 1 && !Any(r with { Top = r.Bottom })) r = r with { Bottom = r.Bottom - 1 };
        while (r.Columns > 1 && !Any(r with { Right = r.Left })) r = r with { Left = r.Left + 1 };
        while (r.Columns > 1 && !Any(r with { Left = r.Right })) r = r with { Right = r.Right - 1 };
        return r;

        bool Any(CellRange a)
        {
            for (var y = s.Store.NextRow(a.Top); y >= 0 && y <= a.Bottom; y = s.Store.NextRow(y + 1))
            {
                var cells = s.Store.Row(y);
                for (var i = CellStore.LowerBound(cells, a.Left); i < cells.Length && cells[i].Column <= a.Right; i++)
                    if (!cells[i].IsPlainBlank) return true;
            }
            return false;
        }
    }

    /// <summary>Whether the first row of a range looks like headings: only texts, over a row that has something else or another format.</summary>
    public static bool HasHeader(Worksheet s, CellRange r)
    {
        if (s.TableAt(r.Top, r.Left) is { } t && t.Range.Top == r.Top) return t.HasHeader;
        if (r.Rows < 2) return false;
        bool differs = false, any = false;
        for (var c = r.Left; c <= r.Right; c++)
        {
            CellValue head = s.Value(r.Top, c), next = s.Value(r.Top + 1, c);
            if (head.Kind is ValueKind.Number or ValueKind.Bool or ValueKind.Error || s.HasFormula(r.Top, c)) return false;
            if (head.IsEmpty) continue;
            any = true;
            CellStyle a = s.Style(r.Top, c), b = s.Style(r.Top + 1, c);
            differs |= next.Kind is ValueKind.Number or ValueKind.Bool || a.Font.Bold != b.Font.Bold || a.Fill != b.Fill;
        }
        return any && differs;
    }

    /// <summary>
    /// Sorts rows (or columns with <paramref name="leftToRight"/>) by several keys in Excel's order: numbers, texts, FALSE, TRUE, errors;
    /// empty cells always last. Equal rows keep their order; hidden rows stay where they are. <paramref name="hasHeader"/>
    /// null = look at the cells. Merged cells cannot be sorted: then nothing happens and the result names them, for
    /// <see cref="UnmergeAndFill"/>.
    /// </summary>
    public SortResult Sort(Worksheet s, CellRange range, IReadOnlyList<SortKey> keys, bool? hasHeader = null, bool matchCase = false, bool leftToRight = false)
    {
        s.WaitLoaded();
        var merged = ((IEnumerable<CellRange>)s.Merges).Where(m => m.Intersects(SortedRange(s, range, hasHeader, leftToRight))).ToArray();
        if (merged.Length > 0) return new SortResult(false, merged);
        Edit("Edit.Sort", s, () =>
        {
            var rows = SortedRange(s, range, hasHeader, leftToRight);
            WatchArea(s, rows);
            SortRows(s, range, keys, hasHeader, matchCase, leftToRight);
            MarkSorted(s, rows, keys, matchCase, leftToRight);
        });
        return new SortResult(true, default);
    }

    /// <summary>The filter over the sorted rows remembers by what; sorting only some of them ends what it remembered.</summary>
    private void MarkSorted(Worksheet s, CellRange rows, IReadOnlyList<SortKey> keys, bool matchCase, bool leftToRight)
    {
        for (var i = 0; i < s.Tables.Count; i++)
            if (s.Tables[i] is { Filter: { } f } t && t.Body.Intersects(rows)) ReplaceTable(s, t, t with { Filter = Marked(f, t.Body == rows) });
        if (s.Filter is { } g && Limit(s, g.Range with { Top = g.Range.Top + 1 }) is var body && body.Intersects(rows)) SetFilter(s, Marked(g, body == rows));

        AutoFilter Marked(AutoFilter f, bool all) => f with
        {
            Conditions = !all || leftToRight || keys.Any(k => k.By != SortBy.Values || k.Order is not null) ? default : Seq<SortCondition>.Of(keys.Select(k => new SortCondition(k.Index - f.Range.Left, k.Descending, null)).DistinctBy(c => c.Column)),
            SortMatchCase = all && matchCase && !leftToRight && keys.All(k => k.By == SortBy.Values),
        };
    }

    /// <summary>What really changes places: without heading and totals.</summary>
    private static CellRange SortedRange(Worksheet s, CellRange range, bool? hasHeader, bool leftToRight)
    {
        range = Limit(s, range);
        // the totals row of a table never moves
        if (s.TableAt(range.Top, range.Left) is { HasTotals: true } table && table.Range.Contains(range.Bottom, range.Right) && range.Bottom == table.Range.Bottom) range = range with { Bottom = range.Bottom - 1 };
        var heading = s.TableAt(range.Top, range.Left) is { HasHeader: true } t && t.Range.Top == range.Top; // that of a table never does either
        return !leftToRight && (heading || (hasHeader ?? HasHeader(s, range))) ? range with { Top = range.Top + 1 } : range;
    }

    private void SortRows(Worksheet s, CellRange range, IReadOnlyList<SortKey> keys, bool? hasHeader, bool matchCase, bool leftToRight)
    {
        range = SortedRange(s, range, hasHeader, leftToRight);
        if (range.Top > range.Bottom) return;
        KeepPivots(s, range);
        // only rows inside one table can change places, or cells outside of all
        foreach (var t in s.Tables)
            if (t.Range.Intersects(range) && (leftToRight || !Covers(t.Body, range))) throw new SheetEditException(EditError.Table);
        KeepBlocks(s, range);
        var lines = new List<int>();
        if (leftToRight)
        {
            for (var c = range.Left; c <= range.Right; c++)
                if (!s.IsColumnHidden(c)) lines.Add(c);
        }
        else
            for (var r = range.Top; r <= range.Bottom; r++)
                if (!s.IsRowHidden(r)) lines.Add(r);
        var values = new SortValue[lines.Count][];
        for (var i = 0; i < lines.Count; i++)
        {
            values[i] = new SortValue[keys.Count];
            for (var k = 0; k < keys.Count; k++) values[i][k] = ValueFor(s, leftToRight ? keys[k].Index : lines[i], leftToRight ? lines[i] : keys[k].Index, keys[k]);
        }
        var order = Enumerable.Range(0, lines.Count).ToArray();
        var compare = CultureInfo.GetCultureInfo(_book.Culture.Name).CompareInfo;
        Array.Sort(order, (x, y) =>
        {
            for (var k = 0; k < keys.Count; k++)
            {
                var c = SortValue.Compare(values[x][k], values[y][k], keys[k].Descending, compare, matchCase ? CompareOptions.None : CompareOptions.IgnoreCase);
                if (c != 0) return c;
            }
            return x.CompareTo(y);
        });
        Reorder(s, range, lines, order, leftToRight);
    }

    private readonly record struct SortValue(int Group, double Number, string? Text)
    {
        /// <summary>Groups: 0 number, 1 text, 2 boolean, 3 error, 9 empty (always last).</summary>
        public static int Compare(in SortValue a, in SortValue b, bool descending, CompareInfo culture, CompareOptions options)
        {
            if (a.Group == 9 || b.Group == 9) return a.Group == b.Group ? 0 : a.Group == 9 ? 1 : -1;
            var c = a.Group != b.Group ? a.Group.CompareTo(b.Group) : a.Text is not null ? Texts(a.Text, b.Text!, culture, options) : a.Number.CompareTo(b.Number);
            return descending ? -c : c;
        }

        /// <summary>Hyphens and apostrophes count only between texts that are otherwise the same: "co-op" stands right behind "coop".</summary>
        private static int Texts(string a, string b, CompareInfo culture, CompareOptions options)
        {
            string x = Bare(a), y = Bare(b);
            if (culture.Compare(x, y, options) is not 0 and var c) return c;
            bool hyphens = a.AsSpan().IndexOfAny('-', '\'') >= 0, others = b.AsSpan().IndexOfAny('-', '\'') >= 0;
            return hyphens != others ? hyphens ? 1 : -1 : hyphens ? culture.Compare(a, b, options) : 0;

            static string Bare(string t) => t.AsSpan().IndexOfAny('-', '\'', 'ß') < 0 ? t : t.Replace("-", "").Replace("'", "").Replace("ß", "ss");
        }
    }

    private SortValue ValueFor(Worksheet s, int row, int column, SortKey key)
    {
        if (key.By != SortBy.Values)
        {
            var style = s.Style(row, column);
            var color = _book.Palette.Resolve(key.By == SortBy.FontColor ? style.Font.Color : style.Fill.Pattern == FillPattern.Solid ? style.Fill.Foreground : SheetColor.None);
            return new SortValue(0, color == _book.Palette.Resolve(key.Color) ? 0 : 1, null);
        }
        var v = s.Value(row, column);
        if (key.Order is { } own && v.Kind == ValueKind.Text)
            for (var i = 0; i < own.Count; i++)
                if (string.Equals(own[i], v.Text, StringComparison.CurrentCultureIgnoreCase)) return new SortValue(-1, i, null);
        return v.Kind switch
        {
            ValueKind.Number => new SortValue(0, v.Number, null), ValueKind.Text => new SortValue(1, 0, v.Text), ValueKind.Bool => new SortValue(2, v.Number, null),
            ValueKind.Error => new SortValue(3, 0, null), _ => new SortValue(9, 0, null),
        };
    }

    /// <summary>Line i of the range gets what stood on line order[i]; notes and links go along, formulas read as if copied.</summary>
    private void Reorder(Worksheet s, CellRange range, List<int> lines, int[] order, bool columns)
    {
        var moves = new Dictionary<int, int>(); // from → to
        for (var i = 0; i < order.Length; i++)
            if (order[i] != i) moves[lines[order[i]]] = lines[i];
        if (moves.Count == 0) return;
        FormulaTemplate? last = null;
        var rows = new List<(int Row, Cell[] Cells)>();
        if (columns)
        {
            var place = Enumerable.Range(range.Left, range.Columns).Select(c => moves.GetValueOrDefault(c, c)).ToArray();
            for (var row = range.Top; row <= range.Bottom; row++)
            {
                var cells = s.Store.Row(row).ToArray();
                if (cells.Length == 0) continue;
                for (var i = 0; i < cells.Length; i++)
                {
                    if (cells[i].Column < range.Left || cells[i].Column > range.Right) continue;
                    var to = place[cells[i].Column - range.Left];
                    if (cells[i].Extra != 0) cells[i].Extra = Carried(s, cells[i].Extra, row, cells[i].Column, row, to, ref last);
                    cells[i].Column = to;
                }
                Array.Sort(cells, (x, y) => x.Column.CompareTo(y.Column));
                rows.Add((row, cells));
            }
        }
        else
            foreach (var (from, to) in moves)
            {
                // what stands left and right of the range stays, the middle comes from the other row
                ReadOnlySpan<Cell> own = s.Store.Row(to), other = s.Store.Row(from);
                int l = CellStore.LowerBound(own, range.Left), r = CellStore.LowerBound(own, range.Right + 1), a = CellStore.LowerBound(other, range.Left), b = CellStore.LowerBound(other, range.Right + 1);
                Cell[] cells = [.. own[..l], .. other[a..b], .. own[r..]];
                foreach (ref var c in cells.AsSpan(l, b - a))
                    if (c.Extra != 0) c.Extra = Carried(s, c.Extra, from, c.Column, to, c.Column, ref last);
                rows.Add((to, cells));
            }
        var change = new RowCellsChange(s, range, rows);
        change.Swap(false);
        _open!.Changes.Add(change);
        CellRef Map(CellRef c) => !range.Contains(c.Row, c.Column) ? c : columns ? moves.TryGetValue(c.Column, out var x) ? c with { Column = x } : c : moves.TryGetValue(c.Row, out var y) ? c with { Row = y } : c;
        SetNotes(s, s.Notes.Map(n => Map(n.Cell) is var c && c == n.Cell ? n : n with { Cell = c, Anchor = default }));
        SetComments(s, s.Comments.Map(n => Map(n.Cell) is var c && c == n.Cell ? n : n with { Cell = c }));
        SetHyperlinks(s, s.Hyperlinks.Map(h => !h.Range.IsSingle || Map(h.Range.TopLeft) is var c && c == h.Range.TopLeft ? h : h with { Range = new CellRange(Map(h.Range.TopLeft)) }));
    }

    /// <summary>A block filled by one formula cannot change places in parts; formulas that give one value can, even if they could give more.</summary>
    private static void KeepBlocks(Worksheet s, CellRange range)
    {
        foreach (var a in s.Arrays)
            if (a.Intersects(range) && !(a.IsSingle && s.Store.TryGet(a.Top, a.Left, out var c) && c.Extra != 0 && s.Extras[c.Extra].Info is ArrayFormula { DataTable: null })) throw new SheetEditException(EditError.ArrayPart);
    }

    /// <summary>The side entry of a cell for another place: its formula reads as if copied there.</summary>
    private static int Carried(Worksheet s, int extra, int row, int column, int toRow, int toColumn, ref FormulaTemplate? last)
    {
        if (Template(s, extra, row, column, ref last) is not null || s.Extras[extra] is not { Info: ArrayFormula a, Formula: { } f } x) return extra;
        return s.Extras.Add(new CellExtra { Formula = References.Offset(f, toRow - row, toColumn - column), Text = x.Text, Info = a.Copy() });
    }

    /// <summary>Deletes rows of a range that say the same in the given columns (numbers on the sheet) as an earlier one; gives how many.</summary>
    public int RemoveDuplicates(Worksheet s, CellRange range, IReadOnlyList<int> columns, bool hasHeader)
    {
        var removed = 0;
        Edit("Edit.RemoveDuplicates", s, () =>
        {
            range = Limit(s, range);
            KeepPivots(s, range);
            foreach (var m in s.Merges)
                if (m.Intersects(range)) throw new SheetEditException(EditError.MergedCells);
            KeepBlocks(s, range);
            var top = range.Top + (hasHeader ? 1 : 0);
            if (s.TableAt(range.Top, range.Left) is { HasTotals: true } t && t.Range.Bottom == range.Bottom) range = range with { Bottom = range.Bottom - 1 };
            var seen = new HashSet<string>(StringComparer.CurrentCultureIgnoreCase);
            var keep = new List<int>();
            var key = new System.Text.StringBuilder();
            for (var row = top; row <= range.Bottom; row++)
            {
                key.Clear();
                foreach (var c in columns)
                {
                    var v = s.Value(row, c);
                    key.Append((char)('a' + (int)v.Kind)).Append(v.Kind == ValueKind.Text ? v.Text : v.ToString()).Append('\u0001');
                }
                if (seen.Add(key.ToString())) keep.Add(row);
            }
            removed = range.Bottom - top + 1 - keep.Count;
            if (removed == 0) return;
            FormulaTemplate? last = null;
            for (var i = 0; i < keep.Count; i++)
            {
                int from = keep[i], to = top + i;
                if (from == to) continue;
                var cells = s.Store.Row(from).ToArray();
                foreach (var c in s.Store.Row(to).ToArray())
                    if (c.Column >= range.Left && c.Column <= range.Right && CellStore.IndexOf(cells, c.Column) < 0) Remove(s, to, c.Column);
                foreach (var c in cells)
                {
                    if (c.Column < range.Left || c.Column > range.Right) continue;
                    var cell = c;
                    if (c.Extra != 0)
                    {
                        cell.Extra = Carried(s, c.Extra, from, c.Column, to, c.Column, ref last);
                        if (cell.Extra == c.Extra) cell.Extra = s.Extras.Add(s.Extras[c.Extra]);
                    }
                    Put(s, to, cell);
                }
            }
            for (var row = top + keep.Count; row <= range.Bottom; row++)
                foreach (var c in s.Store.Row(row).ToArray())
                    if (c.Column >= range.Left && c.Column <= range.Right) Remove(s, row, c.Column); // the rows moved up, with their looks
        });
        return removed;
    }

    /// <summary>
    /// Splits the texts of a column into the columns on its right. <paramref name="separators"/> empty: at the character positions of
    /// <paramref name="widths"/>. Pieces are read like typed text; <paramref name="asText"/> names those kept as text, <paramref name="skip"/> those left out.
    /// </summary>
    public void TextToColumns(Worksheet s, CellRange range, string separators, bool joinSeparators = false, char quote = '"', IReadOnlyList<int>? widths = null, IReadOnlySet<int>? asText = null, IReadOnlySet<int>? skip = null) =>
        Edit("Edit.TextToColumns", s, () =>
        {
            var area = Limit(s, range) with { Right = range.Left };
            for (var row = area.Top; row <= area.Bottom; row++)
            {
                var v = s.Value(row, area.Left);
                if (v.IsEmpty) continue;
                var text = v.Kind == ValueKind.Text ? v.Text : s.EditText(row, area.Left);
                var parts = separators.Length > 0 ? Separate(text, separators, joinSeparators, quote) : Cut(text, widths ?? []);
                var column = area.Left;
                for (var i = 0; i < parts.Count; i++)
                {
                    if (skip?.Contains(i) == true) continue;
                    if (column >= CellRef.MaxColumns) throw new SheetEditException(EditError.OutOfSheet);
                    if (asText?.Contains(i) == true)
                    {
                        var c = CellAt(s, row, column);
                        Put(s, row, new Cell(column, _book.Styles.Add(_book.Styles[c.Style].WithFormat("@")), CellKind.Text, _book.Strings.Add(parts[i])));
                    }
                    else Input(s, row, column, parts[i], ExcelLikeInput, formulasMayFail: true);
                    column++;
                }
            }
        });

    internal static List<string> Separate(string text, string separators, bool join, char quote)
    {
        var parts = new List<string>();
        var sb = new System.Text.StringBuilder();
        var quoted = false;
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (quote != '\0' && c == quote && (quoted || sb.Length == 0))
            {
                if (quoted && i + 1 < text.Length && text[i + 1] == quote) sb.Append(text[++i]);
                else quoted = !quoted;
            }
            else if (!quoted && separators.Contains(c))
            {
                if (!join || i == 0 || !separators.Contains(text[i - 1])) parts.Add(sb.ToString());
                sb.Clear();
            }
            else sb.Append(c);
        }
        parts.Add(sb.ToString());
        return parts;
    }

    private static List<string> Cut(string text, IReadOnlyList<int> at)
    {
        var parts = new List<string>();
        var from = 0;
        foreach (var p in at)
        {
            if (p <= from || p >= text.Length) continue;
            parts.Add(text[from..p]);
            from = p;
        }
        parts.Add(text[from..]);
        return parts;
    }
}
