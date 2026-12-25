using System.Runtime.CompilerServices;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.Layout;

/// <summary>Offers a row to the page: its place in the flow, whether a break before it is allowed, its lower edge in the table, its notes.</summary>
internal delegate bool RowTaker(FlowPos pos, bool canBreak, double bottom, List<int> notes);

/// <summary>Puts the rows of a table under each other, repeats header rows and cuts a row that is too high for the rest of a page.</summary>
internal sealed class TableFiller(LayoutContext x, FlowFiller filler)
{
    private static readonly ConditionalWeakTable<TableCell, KeptCell> Known = [];

    internal static void Trim() => Known.Clear();

    private sealed class KeptCell
    {
        public FillResult? Content;
        public double Width;
        public TableContext? Context;
        public double Pitch;
    }

    /// <param name="room">Free height from the table's top.</param>
    /// <param name="alone">Nothing stands above on this page: a row that is too high has to be cut even when it should not be.</param>
    public Ended? Place(PlacedTable item, FlowPos from, FillArea a, double room, bool alone, RowTaker take)
    {
        var plan = item.Plan;
        var rows = plan.Table.Rows;
        double y = 0, under = 0;
        if ((from.Row >= plan.HeaderRows && from.Row > 0 || from.Cells is not null) && plan.HeaderRows > 0)
        {
            var headers = new List<PlacedRow>();
            var height = 0.0;
            for (var h = 0; h < plan.HeaderRows; h++)
            {
                var row = Build(plan, h, null, a, double.PositiveInfinity, item, null, 0)!;
                row.Repeated = true;
                row.Top = height;
                height += row.Height;
                headers.Add(row);
            }
            // headers higher than the page would leave no room for the rows themselves
            if (height < room * 0.75)
            {
                item.Rows.AddRange(headers);
                y = height;
                // the line under the header belongs to the row that follows it, here as on the first page
                foreach (var c in plan.Cells[plan.HeaderRows - 1]) under = Math.Max(under, BorderMath.Thickness(c.Bottom));
            }
        }
        var kept = false;
        var end = rows.Length - 1;
        while (end > 0 && IsDeleted(rows[end])) end--;
        for (var r = from.Row; r < rows.Length; r++)
        {
            x.Cancel.ThrowIfCancellationRequested();
            if (IsDeleted(rows[r]) && r != end) continue;
            var parts = r == from.Row ? from.Cells : null;
            var pos = r == from.Row ? from : new FlowPos(item.Block, 0, r);
            var merged = r == from.Row ? from.Merged : null;
            var least = r == from.Row ? under : 0;
            var row = Build(plan, r, parts, a, double.PositiveInfinity, item, merged, least)!;
            var last = r == end;
            row.BorderBottom = last ? plan.RowBorders[^1] : 0;
            var bottom = y + row.Height + row.BorderBottom;
            var notes = NotesOf(row);
            var fits = double.IsPositiveInfinity(room) || bottom <= room + 0.01;
            var can = !kept && !(r > 0 && r < plan.HeaderRows);
            var first = alone && r == from.Row;
            if (!fits || !take(pos, can, bottom, notes))
            {
                var props = rows[r].Props;
                var mayCut = props.HeightRule != LineRule.Exact && (props.CantSplit != true || first) && r >= plan.HeaderRows;
                if (mayCut && Build(plan, r, parts, a, room - y, item, merged, least) is { } part && part.Cells.Exists(c => c.Content.Next is not null))
                {
                    part.Top = y;
                    var next = new FlowPos?[plan.Cells[r].Length];
                    foreach (var c in part.Cells) next[c.Cell.At.Cell] = c.Content.Next;
                    if (take(pos, can, y + part.Height, NotesOf(part)))
                    {
                        item.Rows.Add(part);
                        item.Height = part.Top + part.Height;
                        return new Ended(new FlowPos(item.Block, 0, r, next), true, FillEnd.Full);
                    }
                }
                if (!first) return new Ended(pos, false, FillEnd.Full, can);
                take(pos, can, bottom, notes); // too high and not to be cut: hangs over the page's end
            }
            row.Top = y;
            item.Rows.Add(row);
            y += row.Height + row.BorderBottom;
            item.Height = y;
            kept = KeepsWithNext(plan, r);
        }
        return null;
    }

    private static List<int> NotesOf(PlacedRow row)
    {
        var list = new List<int>();
        foreach (var c in row.Cells) list.AddRange(c.Content.Notes);
        return list;
    }

    private bool KeepsWithNext(TablePlan plan, int row)
    {
        foreach (var c in plan.Cells[row])
            if (!c.Covered && c.Model.Blocks.FirstOrDefault(b => b is Paragraph) is Paragraph p) return x.Styles.Resolve(p.Props, c.Context).KeepNext;
        return false;
    }

    // ───────────── one row ─────────────

    /// <summary>A row with its cells filled; with limited <paramref name="room"/> the part that fits, null when some cell would get nothing.</summary>
    private PlacedRow? Build(TablePlan plan, int r, FlowPos?[]? parts, FillArea a, double room, PlacedTable item, FlowPos?[]? merged, double leastBorder)
    {
        var props = plan.Table.Rows[r].Props;
        var border = Math.Max(plan.RowBorders[r], leastBorder);
        // the first row of the table on this page (behind repeated headers)
        var opens = item.Rows.TrueForAll(q => q.Repeated);
        var row = new PlacedRow { Row = r, BorderTop = border, HasStart = parts is null };
        var limited = !double.IsPositiveInfinity(room);
        double marginTop = 0, marginBottom = 0, content = 0;
        foreach (var c in plan.Cells[r])
        {
            if (c.Covered && !Ends(c, r)) continue;
            marginTop = Math.Max(marginTop, c.MarginTop);
            marginBottom = Math.Max(marginBottom, c.MarginBottom);
        }
        foreach (var c in plan.Cells[r])
        {
            if (c.Covered)
            {
                var owner = plan.Cells[c.At.TopRow].First(q => q.At.Column == c.At.Column);
                FillResult? text = null;
                if (opens)
                {
                    // goes on from the page before with what is left of its text
                    var start = merged?[c.At.Cell];
                    text = start is null ? new FillResult { Width = owner.InnerWidth } : Rest(owner, start, a, double.PositiveInfinity);
                    row.Cells.Add(new PlacedCell { Cell = owner, Content = text, Start = start ?? new FlowPos(owner.Model.Blocks.Length) });
                }
                // the text needs the height of all its rows together: the last one gives what is missing
                if (!Ends(c, r) || limited || parts is not null) continue;
                var used = 0.0;
                for (var i = item.Rows.Count - 1; i >= 0 && text is null; i--)
                {
                    used += item.Rows[i].Height;
                    text = item.Rows[i].Cells.Find(q => ReferenceEquals(q.Cell, owner))?.Content;
                }
                if (text is not null) content = Math.Max(content, HeightOf(text) - used);
                continue;
            }
            var turn = c.Props.TextDirection switch { "btLr" => 270, "tbRl" or "tbRlV" => 90, _ => 0 };
            FillResult filled;
            if (turn != 0) filled = Turned(c, props, a, out var length, ref content);
            else if (parts is not null && parts[c.At.Cell] is null) filled = new FillResult { Width = c.InnerWidth };
            else if (!limited && parts is null) filled = Whole(c, a);
            else
            {
                filled = filler.Fill(c.Model.Blocks, parts?[c.At.Cell] ?? FlowPos.Start, new FillArea
                {
                    Width = c.InnerWidth, Height = limited ? room - border - marginTop - marginBottom : double.PositiveInfinity, Grid = a.Grid, Table = c.Context, KeepTopSpace = parts is null, Below = true, InCell = true,
                });
                if (limited && filled.IsEmpty && filled.Next is not null) return null;
            }
            if (turn == 0 && (c.At.Rows == 1 || limited || parts is not null)) content = Math.Max(content, limited ? filled.Height : HeightOf(filled));
            row.Cells.Add(new PlacedCell { Cell = c, Content = filled, Turn = turn });
            if (filled.Next is not null) row.HasEnd = false;
        }
        var inner = content + marginTop + marginBottom;
        var given = (props.Height ?? 0) / 20.0;
        row.Height = props.HeightRule == LineRule.Exact && given > 0 ? given : Math.Max(inner, parts is null && !limited ? given : 0) + border;
        if (limited) row.Height = Math.Min(row.HasEnd ? row.Height : Math.Max(row.Height, room), room);
        foreach (var c in row.Cells)
        {
            c.ContentTop = border + marginTop;
            var free = row.Height - border - marginTop - marginBottom - (c.Turn == 0 ? HeightOf(c.Content) : 0);
            if (free <= 0 || c.Turn != 0 || limited || c.Cell.At.Rows > 1) continue;
            c.ContentTop += c.Cell.Props.VAlign switch { CellAlign.Center => free / 2, CellAlign.Bottom => free, _ => 0 };
        }
        return row;
    }

    /// <summary>With the space after the last paragraph, which counts in cells.</summary>
    public static double HeightOf(FillResult r) => r.Height + r.SpaceBelow;

    private static bool Ends(PlanCell c, int row) => c.At.TopRow + c.At.Rows - 1 == row;

    private FillResult Rest(PlanCell cell, FlowPos start, FillArea a, double height) =>
        filler.Fill(cell.Model.Blocks, start, new FillArea { Width = cell.InnerWidth, Height = height, Below = true, Grid = a.Grid, Table = cell.Context, KeepTopSpace = start.AtBlockStart && start.Block == 0, InCell = true });

    /// <summary>
    /// The page ends inside of the table: cells merged over the place show as much of their text as their rows here have room for.
    /// Gives the place back with where those texts go on.
    /// </summary>
    public FlowPos Close(PlacedTable item, FlowPos next, FillArea a)
    {
        var plan = item.Plan;
        FlowPos?[]? merged = null;
        if (next.Row >= plan.Cells.Length) return next;
        for (var i = 0; i < item.Rows.Count; i++)
            foreach (var c in item.Rows[i].Cells)
            {
                var at = c.Cell.At;
                if (at.Rows < 2 || at.TopRow + at.Rows <= next.Row || item.Rows[i].Repeated || c.Turn != 0) continue;
                double room = -item.Rows[i].BorderTop - c.Cell.MarginTop - c.Cell.MarginBottom;
                for (var k = i; k < item.Rows.Count; k++) room += item.Rows[k].Height;
                if (c.Content.Height <= room + 0.01) continue;
                c.Content = Rest(c.Cell, c.Start, a, Math.Max(0, room));
                var index = Array.FindIndex(plan.Cells[next.Row], q => q.At.Column == at.Column);
                if (c.Content.Next is { } go && index >= 0) (merged ??= new FlowPos?[plan.Cells[next.Row].Length])[index] = go;
            }
        return merged is null ? next : new FlowPos(next.Block, next.Offset, next.Row, next.Cells, merged);
    }

    /// <summary>All of a cell's text at its width; kept with the cell as long as its paragraphs stay as they are.</summary>
    private FillResult Whole(PlanCell cell, FillArea a)
    {
        var k = Known.GetOrCreateValue(cell.Model);
        lock (k)
        {
            if (k.Content is { } known && k.Width == cell.InnerWidth && ReferenceEquals(k.Context, cell.Context) && k.Pitch == a.Grid.Pitch && StillRight(known, cell)) return known;
            (k.Width, k.Context, k.Pitch) = (cell.InnerWidth, cell.Context, a.Grid.Pitch);
            return k.Content = filler.Fill(cell.Model.Blocks, FlowPos.Start, new FillArea { Width = cell.InnerWidth, Grid = a.Grid, Table = cell.Context, KeepTopSpace = true, InCell = true });
        }
    }

    /// <summary>Deleted with change tracking on: not shown, as if the change were accepted.</summary>
    private static bool IsDeleted(TableRow r) => r.Props.Extra is { } e && e.Contains("<w:del ", StringComparison.Ordinal);

    /// <summary>Numbers, notes and fields in the cell still show what they showed.</summary>
    private bool StillRight(FillResult r, PlanCell c)
    {
        foreach (var i in r.Items)
        {
            if (i is PlacedParagraph p && !ReferenceEquals(TextShaper.Shape(x, p.Text.Paragraph, c.Context), p.Text)) return false;
            if (i is PlacedTable) return false;
        }
        return r.Floats.Count == 0 && r.Frames.Count == 0;
    }

    /// <summary>Vertical text: its lines run along the height of the row.</summary>
    private FillResult Turned(PlanCell c, RowProps props, FillArea a, out double length, ref double content)
    {
        length = props.Height is > 0 and var h ? Math.Max(1, h / 20.0 - c.MarginTop - c.MarginBottom) : double.PositiveInfinity;
        if (double.IsPositiveInfinity(length))
        {
            var free = filler.Fill(c.Model.Blocks, FlowPos.Start, new FillArea { Width = 100000, Table = c.Context, KeepTopSpace = true, InCell = true });
            length = 1;
            foreach (var i in free.Items)
                if (i is PlacedParagraph p)
                {
                    foreach (var l in p.Lines) length = Math.Max(length, l.Line.Width + p.Text.Format.IndentStart + p.Text.Format.IndentEnd + 0.01);
                    p.Text.Broken = null;
                }
        }
        content = Math.Max(content, length);
        return filler.Fill(c.Model.Blocks, FlowPos.Start, new FillArea { Width = length, Table = c.Context, KeepTopSpace = true, InCell = true });
    }
}
