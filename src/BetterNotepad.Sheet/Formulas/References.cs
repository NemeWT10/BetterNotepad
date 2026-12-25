using System.Text;

namespace BetterNotepad.Sheet.Formulas;

/// <summary>A change of the workbook's shape that moves references.</summary>
public abstract record StructureChange;

public sealed record InsertRows(string Sheet, int Row, int Count) : StructureChange;

public sealed record DeleteRows(string Sheet, int Row, int Count) : StructureChange;

public sealed record InsertColumns(string Sheet, int Column, int Count) : StructureChange;

public sealed record DeleteColumns(string Sheet, int Column, int Count) : StructureChange;

/// <summary>Cells inserted into a block, pushing what is there down or to the right.</summary>
public sealed record InsertCells(string Sheet, CellRange Range, bool Down) : StructureChange;

/// <summary>Cells removed, pulling what follows up or to the left.</summary>
public sealed record DeleteCells(string Sheet, CellRange Range, bool Up) : StructureChange;

/// <summary>A block cut and pasted elsewhere.</summary>
public sealed record MoveCells(string Sheet, CellRange Range, string ToSheet, CellRef To) : StructureChange;

public sealed record RenameSheet(string Sheet, string NewName) : StructureChange;

/// <summary>A sheet removed; sheet order (all names, before the removal) is needed to shrink 3-D references.</summary>
public sealed record DeleteSheet(string Sheet, IReadOnlyList<string>? Order = null) : StructureChange;

/// <summary>A sheet went to another place among the tabs; the orders are the names before and after.</summary>
public sealed record MoveSheet(string Sheet, IReadOnlyList<string> Before, IReadOnlyList<string> After) : StructureChange;

public sealed record RenameTable(string Table, string NewName) : StructureChange;

/// <summary>Rewrites the references of formula text (file form) when cells move, are copied or filled. Spacing is kept.</summary>
public static class References
{
    /// <summary>Absolute positions of a reference whose relative parts are offsets from (row, column); wraps around like Excel names do.</summary>
    internal static RefInfo Resolve(RefInfo r, int row, int column)
    {
        if (row == 0 && column == 0 && r.A.Row >= 0 && r.A.Column >= 0 && r.B.Row >= 0 && r.B.Column >= 0) return r;
        return r with { A = At(r.A), B = At(r.B) };

        RefPart At(RefPart p) => p with
        {
            Row = p.RowAbsolute || r.Kind == RefKind.Columns ? p.Row : Wrap(p.Row + row, CellRef.MaxRows),
            Column = p.ColumnAbsolute || r.Kind == RefKind.Rows ? p.Column : Wrap(p.Column + column, CellRef.MaxColumns),
        };

        static int Wrap(int v, int max) => ((v % max) + max) % max;
    }

    /// <summary>The formula as it reads after being copied or filled by (rows, columns): relative parts move; what leaves the sheet becomes #REF!. Also expands shared formulas.</summary>
    public static string Offset(string formula, int rows, int columns) => Rewrite(formula, (r, _) =>
    {
        if (r.Kind == RefKind.Invalid) return null;
        var ok = true;
        var a = Move(r.A);
        var b = r.Kind == RefKind.Cell ? a : Move(r.B);
        if (!ok) return Broken(r);
        if (a == r.A && b == r.B) return null;
        return ReferenceText.Write(Ordered(r with { A = a, B = b }));

        RefPart Move(RefPart p)
        {
            var row = p.RowAbsolute || r.Kind == RefKind.Columns ? p.Row : p.Row + rows;
            var column = p.ColumnAbsolute || r.Kind == RefKind.Rows ? p.Column : p.Column + columns;
            if (row is < 0 or >= CellRef.MaxRows || column is < 0 or >= CellRef.MaxColumns) ok = false;
            return p with { Row = row, Column = column };
        }
    });

    /// <summary>
    /// The formula after a structural change. <paramref name="formulaSheet"/> is the name of the sheet the formula stood on before the change;
    /// for a moved formula cell pass where it goes in <paramref name="newFormulaSheet"/>.
    /// </summary>
    public static string Adjust(string formula, string formulaSheet, StructureChange change, string? newFormulaSheet = null) => Adjust(formula, formulaSheet, change, newFormulaSheet, null);

    /// <summary>The same for a defined name. Its relative parts are counted from the cell the name is used in, so rows and columns that come or go do not concern them.</summary>
    public static string AdjustName(string formula, string sheet, StructureChange change)
    {
        bool? rows = change switch { InsertRows or DeleteRows => true, InsertColumns or DeleteColumns => false, InsertCells c => c.Down, DeleteCells c => c.Up, _ => null };
        return Adjust(formula, sheet, change, null, rows);
    }

    private static string Adjust(string formula, string formulaSheet, StructureChange change, string? newFormulaSheet, bool? onlyAbsoluteRows)
    {
        if (change is RenameTable t) return RenameTableIn(formula, t);
        return Rewrite(formula, (r, _) =>
        {
            if (r.Book is not null) return null;
            var sheet = r.Sheet ?? formulaSheet;
            switch (change)
            {
                case RenameSheet n:
                {
                    var first = Same(r.Sheet, n.Sheet) ? n.NewName : r.Sheet;
                    var last = Same(r.LastSheet, n.Sheet) ? n.NewName : r.LastSheet;
                    return first == r.Sheet && last == r.LastSheet ? null : ReferenceText.Write(r with { Sheet = first, LastSheet = last });
                }
                case DeleteSheet d:
                {
                    if (r.LastSheet is null) return Same(r.Sheet, d.Sheet) ? "#REF!" : null;
                    if (!Same(r.Sheet, d.Sheet) && !Same(r.LastSheet, d.Sheet)) return null;
                    var order = d.Order?.ToList();
                    int i = order?.FindIndex(x => Same(x, r.Sheet)) ?? -1, j = order?.FindIndex(x => Same(x, r.LastSheet)) ?? -1;
                    if (order is null || i < 0 || j <= i) return "#REF!";
                    var first = Same(r.Sheet, d.Sheet) ? order[i + 1] : r.Sheet!;
                    var last = Same(r.LastSheet, d.Sheet) ? order[j - 1] : r.LastSheet!;
                    return ReferenceText.Write(r with { Sheet = first, LastSheet = Same(first, last) ? null : last });
                }
                case MoveSheet s:
                {
                    // the first or last sheet of "Jan:Mar" that comes to stand on the other side of the other one is left out
                    if (r.LastSheet is null || !Same(r.Sheet, s.Sheet) && !Same(r.LastSheet, s.Sheet)) return null;
                    int Place(IReadOnlyList<string> order, string? name)
                    {
                        for (var k = 0; k < order.Count; k++)
                            if (Same(order[k], name)) return k;
                        return -1;
                    }
                    int from = Place(s.Before, r.Sheet), to = Place(s.Before, r.LastSheet);
                    if (from < 0 || to <= from || Place(s.After, r.Sheet) < Place(s.After, r.LastSheet)) return null;
                    var first = Same(r.Sheet, s.Sheet) ? s.Before[from + 1] : r.Sheet!;
                    var last = Same(r.LastSheet, s.Sheet) ? s.Before[to - 1] : r.LastSheet!;
                    return ReferenceText.Write(r with { Sheet = first, LastSheet = Same(first, last) ? null : last });
                }
                case MoveCells m: return Moved(r, sheet, formulaSheet, newFormulaSheet ?? formulaSheet, m);
                default:
                {
                    if (r.Kind == RefKind.Invalid || r.LastSheet is not null) return null;
                    if (onlyAbsoluteRows is { } rows && !(rows ? r.A.RowAbsolute && (r.Kind == RefKind.Cell || r.B.RowAbsolute) : r.A.ColumnAbsolute && (r.Kind == RefKind.Cell || r.B.ColumnAbsolute))) return null;
                    var changed = change switch
                    {
                        InsertRows c when Same(sheet, c.Sheet) => Shift(r, true, c.Row, c.Count, 0, CellRef.MaxColumns - 1),
                        DeleteRows c when Same(sheet, c.Sheet) => Shift(r, true, c.Row, -c.Count, 0, CellRef.MaxColumns - 1),
                        InsertColumns c when Same(sheet, c.Sheet) => Shift(r, false, c.Column, c.Count, 0, CellRef.MaxRows - 1),
                        DeleteColumns c when Same(sheet, c.Sheet) => Shift(r, false, c.Column, -c.Count, 0, CellRef.MaxRows - 1),
                        InsertCells c when Same(sheet, c.Sheet) => c.Down
                            ? Shift(r, true, c.Range.Top, c.Range.Rows, c.Range.Left, c.Range.Right)
                            : Shift(r, false, c.Range.Left, c.Range.Columns, c.Range.Top, c.Range.Bottom),
                        DeleteCells c when Same(sheet, c.Sheet) => c.Up
                            ? Shift(r, true, c.Range.Top, -c.Range.Rows, c.Range.Left, c.Range.Right)
                            : Shift(r, false, c.Range.Left, -c.Range.Columns, c.Range.Top, c.Range.Bottom),
                        _ => r,
                    };
                    if (changed is null) return Broken(r);
                    return ReferenceEquals(changed, r) ? null : ReferenceText.Write(changed);
                }
            }
        }, change);
    }

    private static bool Same(string? a, string? b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

    private static string Broken(RefInfo r) => ReferenceText.Prefix(r.Book, r.Sheet, r.LastSheet) + "#REF!";

    /// <summary>"B9:A1" as "A1:B9"; a dollar sign goes along with its row or column.</summary>
    internal static RefInfo Ordered(RefInfo r)
    {
        RefPart a = r.A, b = r.B;
        if (a.Row > b.Row) (a, b) = (a with { Row = b.Row, RowAbsolute = b.RowAbsolute }, b with { Row = a.Row, RowAbsolute = a.RowAbsolute });
        if (a.Column > b.Column) (a, b) = (a with { Column = b.Column, ColumnAbsolute = b.ColumnAbsolute }, b with { Column = a.Column, ColumnAbsolute = a.ColumnAbsolute });
        return r with { A = a, B = b };
    }

    /// <summary>Rows (or columns) inserted (count &gt; 0) or removed (count &lt; 0) at an index, within a band of the other direction. Null = the reference is gone.</summary>
    private static RefInfo? Shift(RefInfo r, bool rows, int at, int count, int bandFrom, int bandTo)
    {
        if (rows && r.Kind == RefKind.Columns || !rows && r.Kind == RefKind.Rows) return r;
        // Only references lying wholly inside the shifted band move.
        int from = rows ? r.Kind == RefKind.Rows ? 0 : r.A.Column : r.Kind == RefKind.Columns ? 0 : r.A.Row;
        int to = rows ? r.Kind == RefKind.Rows ? CellRef.MaxColumns - 1 : r.B.Column : r.Kind == RefKind.Columns ? CellRef.MaxRows - 1 : r.B.Row;
        if (from < bandFrom || to > bandTo)
        {
            // cells taken out from a whole end of a range shorten it, although what stood beside them comes in their place
            if (count > 0 || r.Kind != RefKind.Range || (rows ? r.A.Row < at || r.B.Row >= at - count : r.A.Column < at || r.B.Column >= at - count)) return r;
            if (bandFrom <= from && bandTo >= from) return r with { A = rows ? r.A with { Column = bandTo + 1 } : r.A with { Row = bandTo + 1 } };
            return bandFrom <= to && bandTo >= to ? r with { B = rows ? r.B with { Column = bandFrom - 1 } : r.B with { Row = bandFrom - 1 } } : r;
        }
        var max = rows ? CellRef.MaxRows : CellRef.MaxColumns;
        int a = rows ? r.A.Row : r.A.Column, b = rows ? r.B.Row : r.B.Column;
        int na = a, nb = b;
        if (count > 0)
        {
            if (a >= at) na += count;
            if (b >= at) nb += count;
            if (na >= max) return null;
            nb = Math.Min(nb, max - 1);
        }
        else
        {
            var end = at - count; // first index that stays
            if (a >= at && b < end) return null;
            if (a >= end) na += count;
            else if (a >= at) na = at;
            // A range that reaches the edge of the sheet keeps reaching it.
            if (b >= end) nb = b == max - 1 && r.Kind != RefKind.Cell ? b : b + count;
            else if (b >= at) nb = at - 1;
        }
        if (na == a && nb == b) return r;
        return r with
        {
            A = rows ? r.A with { Row = na } : r.A with { Column = na },
            B = rows ? r.B with { Row = nb } : r.B with { Column = nb },
        };
    }

    private static string? Moved(RefInfo r, string sheet, string formulaSheet, string newFormulaSheet, MoveCells m)
    {
        if (r.Kind == RefKind.Invalid || r.LastSheet is not null) return null;
        var top = r.Kind == RefKind.Columns ? 0 : r.A.Row;
        var bottom = r.Kind == RefKind.Columns ? CellRef.MaxRows - 1 : r.B.Row;
        var left = r.Kind == RefKind.Rows ? 0 : r.A.Column;
        var right = r.Kind == RefKind.Rows ? CellRef.MaxColumns - 1 : r.B.Column;
        var inside = Same(sheet, m.Sheet) && m.Range.Contains(top, left) && m.Range.Contains(bottom, right);
        if (inside)
        {
            int dr = m.To.Row - m.Range.Top, dc = m.To.Column - m.Range.Left;
            var moved = r with
            {
                A = r.A with { Row = r.A.Row + (r.Kind == RefKind.Columns ? 0 : dr), Column = r.A.Column + (r.Kind == RefKind.Rows ? 0 : dc) },
                B = r.B with { Row = r.B.Row + (r.Kind == RefKind.Columns ? 0 : dr), Column = r.B.Column + (r.Kind == RefKind.Rows ? 0 : dc) },
                Sheet = r.Sheet is null && Same(m.ToSheet, newFormulaSheet) ? null : m.ToSheet,
            };
            var text = ReferenceText.Write(moved);
            return text == ReferenceText.Write(r) ? null : text;
        }
        if (Same(m.Sheet, m.ToSheet) && Same(sheet, m.Sheet))
        {
            int dr = m.To.Row - m.Range.Top, dc = m.To.Column - m.Range.Left;
            // A block holding a whole edge of the range and moved along it takes the edge with it.
            var area = new CellRange(top, left, bottom, right);
            var (t, b, l, e) = (top, bottom, left, right);
            bool columns = m.Range.Left <= left && m.Range.Right >= right, rows = m.Range.Top <= top && m.Range.Bottom >= bottom;
            if (dc == 0 && columns && r.Kind is RefKind.Range or RefKind.Rows)
            {
                // moved away from the range it grows, moved into it only the block's own rows are missing at the end
                if (m.Range.Contains(bottom, left) && bottom + dr >= top) b = dr > 0 ? b + dr : Math.Max(m.Range.Top - 1, m.To.Row + m.Range.Rows - 1);
                else if (m.Range.Contains(top, left) && top + dr <= bottom) t = dr < 0 ? t + dr : Math.Min(m.Range.Bottom + 1, m.To.Row);
            }
            else if (dr == 0 && rows && r.Kind is RefKind.Range or RefKind.Columns)
            {
                if (m.Range.Contains(top, right) && right + dc >= left) e = dc > 0 ? e + dc : Math.Max(m.Range.Left - 1, m.To.Column + m.Range.Columns - 1);
                else if (m.Range.Contains(top, left) && left + dc <= right) l = dc < 0 ? l + dc : Math.Min(m.Range.Right + 1, m.To.Column);
            }
            if (new CellRange(t, l, b, e) != area)
                return ReferenceText.Write(r with
                {
                    A = r.A with { Row = r.Kind == RefKind.Columns ? r.A.Row : t, Column = r.Kind == RefKind.Rows ? r.A.Column : l },
                    B = r.B with { Row = r.Kind == RefKind.Columns ? r.B.Row : b, Column = r.Kind == RefKind.Rows ? r.B.Column : e },
                });
        }
        else if (Same(sheet, m.Sheet) && r.Kind == RefKind.Range)
        {
            // the end of a range that went to another sheet is missing here
            var (t, b, l, e) = (top, bottom, left, right);
            if (m.Range.Left <= left && m.Range.Right >= right)
            {
                if (m.Range.Contains(top, left)) t = m.Range.Bottom + 1;
                else if (m.Range.Contains(bottom, left)) b = m.Range.Top - 1;
            }
            else if (m.Range.Top <= top && m.Range.Bottom >= bottom)
            {
                if (m.Range.Contains(top, left)) l = m.Range.Right + 1;
                else if (m.Range.Contains(top, right)) e = m.Range.Left - 1;
            }
            if ((t, b, l, e) != (top, bottom, left, right))
                return ReferenceText.Write(r with { A = r.A with { Row = t, Column = l }, B = r.B with { Row = b, Column = e }, Sheet = r.Sheet ?? (Same(formulaSheet, newFormulaSheet) ? null : formulaSheet) });
        }
        // What lay under the place the block went to is gone.
        if (Same(sheet, m.ToSheet))
        {
            var target = new CellRange(m.To.Row, m.To.Column, m.To.Row + m.Range.Rows - 1, m.To.Column + m.Range.Columns - 1);
            if (target.Contains(top, left) && target.Contains(bottom, right)) return Broken(r);
        }
        // A formula carried to another sheet keeps pointing where it did.
        if (r.Sheet is null && !Same(formulaSheet, newFormulaSheet)) return ReferenceText.Write(r with { Sheet = formulaSheet });
        return null;
    }

    private static string RenameTableIn(string formula, RenameTable change)
    {
        var sb = new StringBuilder(formula.Length);
        foreach (var t in Tokenizer.Tokenize(formula))
        {
            var s = t.In(formula);
            if (t.Kind is TokenKind.Structured or TokenKind.Name)
            {
                var bracket = s.IndexOf('[');
                var name = bracket < 0 ? s : s[..bracket];
                if (Same(name, change.Table)) s = change.NewName + s[name.Length..];
            }
            sb.Append(s);
        }
        return sb.ToString();
    }

    private static string Rewrite(string formula, Func<RefInfo, Token, string?> map, StructureChange? change = null)
    {
        var tokens = Tokenizer.Tokenize(formula);
        StringBuilder? sb = null;
        var copied = 0;
        foreach (var t in tokens)
        {
            string? replacement = null;
            if (t.Kind == TokenKind.Reference) replacement = map(t.Ref!, t);
            else if (t.Kind is TokenKind.Name or TokenKind.Function && change is RenameSheet or DeleteSheet)
            {
                // Sheet-scoped names carry the sheet too.
                var s = t.In(formula);
                var bang = s.LastIndexOf('!');
                if (bang > 0)
                {
                    var sheet = s[..bang];
                    if (sheet[0] == '\'') sheet = sheet[1..^1].Replace("''", "'");
                    if (change is RenameSheet n && Same(sheet, n.Sheet)) replacement = ReferenceText.Prefix(null, n.NewName, null) + s[(bang + 1)..];
                    else if (change is DeleteSheet d && Same(sheet, d.Sheet)) replacement = "#REF!";
                }
            }
            if (replacement is null) continue;
            sb ??= new StringBuilder(formula.Length + 16);
            sb.Append(formula, copied, t.Start - copied).Append(replacement);
            copied = t.End;
        }
        return sb is null ? formula : sb.Append(formula, copied, formula.Length - copied).ToString();
    }
}
