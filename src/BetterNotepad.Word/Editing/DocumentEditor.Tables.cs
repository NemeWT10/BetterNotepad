using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

// Tables: inserting, rows and columns, merging and splitting, looks.
public sealed partial class DocumentEditor
{
    /// <summary>The innermost table around the selection with the selected cells (the one of the caret when only text is selected).</summary>
    public (BlockPath Table, CellBlock Cells)? TableAtSelection()
    {
        if (Document.CellsOf(Selection) is { } cells) return cells;
        var (container, _, _) = Ranges.Common(Selection.Start, Selection.End);
        if (container.Length == 0) container = Selection.Start.Path.InTable ? Selection.Start.Path.Container : Selection.End.Path.Container;
        if (container.Length == 0) return null;
        var path = container.Take(container.Length - 2);
        var grid = new TableGrid((Table)Document.BlockAt(Selection.Story, path));
        return (path, grid.Between(container[container.Length - 2], container[container.Length - 1], container[container.Length - 2], container[container.Length - 1]));
    }

    private static Paragraph EmptyLike(Paragraph? p) => p is null ? new Paragraph { Text = "", Runs = [] }
        : new Paragraph { Text = "", Runs = [], Props = p.Props with { PageBreakBefore = null, Frame = null }, MarkProps = p.MarkProps };

    private static TableCell EmptyCell(CellProps props, TableCell? like = null) => new() { Props = props, Blocks = [EmptyLike(like?.Blocks.FirstOrDefault(b => b is Paragraph) as Paragraph)] };

    /// <summary>Room for a table at a place, in twips.</summary>
    private int RoomAt(DocPosition at)
    {
        if (at.Path.InTable && Document.BlockAt(at.Story, at.Path.Table) is Table t)
        {
            var grid = new TableGrid(t);
            var c = grid[at.Path.Row, at.Path.Cell];
            return Math.Max(600, grid.Widths().Skip(c.Column).Take(c.Span).Sum() - 216);
        }
        // in a text box as wide as the box is inside
        if (Document.BoxOf(at.Story) is { } box && DrawingBody.RoomOf(box.Drawing, box.Box) is { } room) return Math.Max(200, (int)Math.Round(room * 20));
        return (int)Math.Round(TextWidthOf(SectionAt(at)) * 20);
    }

    /// <summary>
    /// Changes the table at the selection (null = takes it out); the selection goes where <paramref name="select"/> says, else it stays
    /// at the nearest place that is left.
    /// </summary>
    private void ChangeTable(Func<Table, CellBlock, Table?> change, Func<BlockPath, CellBlock, DocPosition>? select = null)
    {
        if (TableAtSelection() is not var (path, cells)) return;
        var t = cells.Grid.Table;
        var now = change(t, cells);
        if (now is null)
        {
            RemoveBlock(path);
            return;
        }
        if (ReferenceEquals(now, t)) return;
        var d = Document.WithBlock(Selection.Story, path, now);
        Apply(EditKind.Table, d, select is not null ? new DocRange(d.Nearest(select(path, cells))) : new DocRange(d.Nearest(Selection.Anchor), d.Nearest(Selection.Focus)));
    }

    /// <summary>Takes a table out; the caret goes to the paragraph behind it.</summary>
    private void RemoveBlock(BlockPath path)
    {
        var story = Selection.Story;
        var d = Document.Splice(story, path.Container, path.Last, 1, []);
        var blocks = d.ContainerArray(story, path.Container);
        var i = path.Last;
        while (i < blocks.Length && blocks[i] is not Paragraph) i++;
        Apply(EditKind.Table, d, new DocPosition(story, path.WithLast(Math.Min(i, blocks.Length - 1)), 0));
    }

    // ───────────── inserting and deleting ─────────────

    /// <summary>A new table at the caret, as wide as the text (or <paramref name="width"/> points); the caret goes into its first cell.</summary>
    /// <param name="style">Name of a built-in table style or the id of one of the document's; null = without lines.</param>
    public void InsertTable(int rows, int columns, double? width = null, string? style = "Table Grid")
    {
        rows = Math.Clamp(rows, 1, 1000);
        columns = Math.Clamp(columns, 1, 63);
        Group(EditKind.Table, () =>
        {
            if (!Selection.IsEmpty) DeleteSelection();
            var at = Caret;
            var d = Document;
            string? id = null;
            if (style is not null && d.Styles.Get(style) is { Kind: StyleKind.Table }) id = style;
            else if (style is not null) d = WithBuiltIn(d, style, out id);
            var total = width is { } w ? (int)Math.Round(w * 20) : RoomAt(at);
            int[] grid = [.. Enumerable.Range(0, columns).Select(i => total * (i + 1) / columns - total * i / columns)];
            var table = new Table
            {
                Grid = grid,
                Props = new TableProps { Style = id, Width = width is null ? WWidth.Auto : new WWidth(total, "dxa"), Look = TableLook.FirstRow | TableLook.FirstColumn | TableLook.NoColumnBands },
                Rows = [.. Enumerable.Range(0, rows).Select(_ => new TableRow { Cells = [.. grid.Select(g => EmptyCell(new CellProps { Width = new WWidth(g, "dxa") }))] })],
            };
            InsertBlock(d, at, table, EditKind.Table, path => new DocPosition(at.Story, path.InCell(0, 0), 0));
        });
    }

    /// <summary>
    /// Puts a block between paragraphs at the caret: a paragraph is cut in two there. Two tables never touch (Word would make one of
    /// them).
    /// </summary>
    private void InsertBlock(WordDocument d, DocPosition at, Block block, EditKind kind, Func<BlockPath, DocPosition> caret)
    {
        var p = d.ParagraphAt(at);
        var blocks = d.ContainerArray(at.Story, at.Path.Container);
        var i = at.Path.Last;
        Block[] with;
        if (at.Offset == 0) with = block is Table && i > 0 && blocks[i - 1] is Table ? [EmptyLike(p), block, p] : [block, p];
        else
        {
            var (first, second) = SplitAt(d, p, at.Offset, TypingFormat(d, p, at.Offset));
            with = [first, block, second];
        }
        Apply(kind, d.Splice(at.Story, at.Path.Container, i, 1, with), caret(at.Path.WithLast(i + Array.IndexOf(with, block))));
    }

    /// <summary>New rows above or below the selected ones, looking like them.</summary>
    public void InsertRows(bool below, int count = 1) =>
        ChangeTable((t, cells) => WithRows(t, cells, below, Math.Clamp(count, 1, 1000)), (path, cells) => new DocPosition(Selection.Story, path.InCell(below ? cells.Bottom : cells.Top, 0), 0));

    private static Table WithRows(Table t, CellBlock cells, bool below, int count)
    {
        var like = below ? cells.Bottom - 1 : cells.Top;
        var row = t.Rows[like];
        var made = row.Cells.Select((c, i) =>
        {
            var g = cells.Grid[like, i];
            // inside a merged cell the new one belongs to it
            var inside = below ? g.TopRow + g.Rows - 1 > like : g.TopRow < like;
            return (Props: c.Props with { Merge = inside ? VerticalMerge.Continue : VerticalMerge.None }, Like: c);
        }).ToArray();
        var props = below && row.Props.Header == true ? row.Props with { Header = null } : row.Props;
        var fresh = Enumerable.Range(0, count).Select(_ => new TableRow { Props = props, Cells = [.. made.Select(m => EmptyCell(m.Props, m.Like))] });
        var at = below ? like + 1 : like;
        return t.With(rows: [.. t.Rows[..at], .. fresh, .. t.Rows[at..]]);
    }

    /// <summary>New columns left or right of the selected ones, as wide as their neighbor; the table grows at most to the width of the text.</summary>
    public void InsertColumns(bool right, int count = 1)
    {
        if (TableAtSelection() is not var (table, _)) return;
        count = Math.Clamp(count, 1, 63);
        var room = RoomAt(new DocPosition(Selection.Story, table, 0));
        ChangeTable((t, cells) =>
        {
            var widths = cells.Grid.Widths(room);
            var g = right ? cells.Right : cells.Left;
            int at = widths.Take(g).Sum(), wide = widths[Math.Clamp(right ? g - 1 : g, 0, widths.Length - 1)], add = wide * count;
            var boxes = new TableBoxes(cells.Grid, widths);
            foreach (var r in boxes.Rows)
            {
                var next = r.Cells.FindIndex(c => c.Left >= at);
                var over = r.Cells.Find(c => c.Left < at && c.Right > at);
                var begins = r.Cells[0].Left;
                foreach (var c in r.Cells.Where(c => c.Left >= at))
                {
                    c.Left += add;
                    c.Right += add;
                }
                if (over is not null)
                {
                    over.Right += add; // a merged cell across the place grows
                    continue;
                }
                if (begins > at || (next < 0 && r.Cells[^1].Right < at)) continue; // a row that begins further right or ends before
                if (next < 0) next = r.Cells.Count;
                var like = r.Cells[Math.Clamp(right ? next - 1 : next, 0, r.Cells.Count - 1)].Cell;
                r.Cells.InsertRange(next, Enumerable.Range(0, count).Select(i => new TableBoxes.Box(at + i * wide, at + (i + 1) * wide, EmptyCell(like.Props with { Span = 1,
                    Merge = VerticalMerge.None }, like))));
            }
            var total = boxes.Rows.Max(r => r.Cells[^1].Right);
            if (total > room && widths.Sum() <= room + 20) boxes.Scale(room / (double)total);
            return boxes.ToTable();
        }, (path, cells) =>
        {
            var g = right ? cells.Right : cells.Left;
            return new DocPosition(Selection.Story, path.InCell(cells.Top, cells.Grid.Row(cells.Top).Count(c => c.EndColumn <= g)), 0);
        });
    }

    /// <summary>Deletes the rows of the selected cells; the last ones take the table with them.</summary>
    public void DeleteRows() => ChangeTable((t, cells) =>
    {
        if (cells.Bottom - cells.Top >= t.Rows.Length) return null;
        var rows = t.Rows.ToList();
        // a merged cell that loses its first rows goes on in the next one, with its text
        if (cells.Bottom < rows.Count)
            foreach (var c in cells.Grid.Row(cells.Bottom).Where(c => c.TopRow >= cells.Top && c.TopRow < cells.Bottom))
            {
                var top = cells.Grid.Row(c.TopRow).First(x => x.Column == c.Column);
                Set(cells.Bottom, c.Cell, x => x.With(x.Props with { Merge = c.TopRow + c.Rows - cells.Bottom > 1 ? VerticalMerge.Restart : VerticalMerge.None },
                    t.Rows[c.TopRow].Cells[top.Cell].Blocks));
            }
        // and one that keeps only its first row is an ordinary cell again
        if (cells.Top > 0)
            foreach (var c in cells.Grid.Row(cells.Top).Where(c => c.TopRow == cells.Top - 1 && c.TopRow + c.Rows <= cells.Bottom))
                Set(c.TopRow, cells.Grid.Row(c.TopRow).First(x => x.Column == c.Column).Cell, x => x.With(x.Props with { Merge = VerticalMerge.None }));
        rows.RemoveRange(cells.Top, cells.Bottom - cells.Top);
        return t.With(rows: [.. rows]);

        void Set(int row, int cell, Func<TableCell, TableCell> change)
        {
            var with = (TableCell[])rows[row].Cells.Clone();
            with[cell] = change(with[cell]);
            rows[row] = rows[row].With(cells: with);
        }
    });

    public void DeleteColumns() => ChangeTable((t, cells) =>
    {
        if (cells.Left == 0 && cells.Right >= cells.Grid.Columns) return null;
        var widths = cells.Grid.Widths();
        int from = widths.Take(cells.Left).Sum(), to = widths.Take(cells.Right).Sum();
        var boxes = new TableBoxes(cells.Grid, widths);
        foreach (var r in boxes.Rows)
        {
            r.Cells.RemoveAll(c => c.Left >= from && c.Right <= to);
            foreach (var c in r.Cells)
            {
                c.Left = c.Left <= from ? c.Left : Math.Max(from, c.Left - (to - from));
                c.Right = c.Right <= from ? c.Right : Math.Max(from, c.Right - (to - from));
            }
        }
        return boxes.ToTable();
    });

    public void DeleteTable()
    {
        if (TableAtSelection() is var (path, _)) RemoveBlock(path);
    }

    // ───────────── merging and splitting ─────────────

    /// <summary>Makes one cell of the selected ones; their texts follow each other in it.</summary>
    public void MergeCells() => ChangeTable((t, cells) =>
    {
        var list = cells.Cells.ToList();
        if (list.TrueForAll(c => c.TopRow == list[0].TopRow && c.Column == list[0].Column)) return t;
        var first = t.Rows[list[0].Row].Cells[list[0].Cell];
        var content = new List<Block>();
        foreach (var c in list)
            if (t.Rows[c.Row].Cells[c.Cell].Blocks is var blocks && blocks is not [Paragraph { Text.Length: 0, Marks.Length: 0 }]) content.AddRange(blocks);
        if (content.Count == 0) content.AddRange(first.Blocks);
        var rows = (TableRow[])t.Rows.Clone();
        var tall = cells.Bottom - cells.Top > 1;
        var widths = cells.Grid.Widths();
        foreach (var g in list.GroupBy(c => c.Row))
        {
            var old = rows[g.Key].Cells;
            int from = g.Min(c => c.Cell), to = g.Max(c => c.Cell), left = g.Min(c => c.Column), right = g.Max(c => c.EndColumn);
            var props = first.Props with
            {
                Span = right - left, Width = new WWidth(widths.Skip(left).Take(right - left).Sum(), "dxa"), Merge = !tall ? VerticalMerge.None : g.Key == cells.Top ? VerticalMerge.Restart
                    : VerticalMerge.Continue,
            };
            var one = old[from].With(props, g.Key == cells.Top ? [.. content] : [EmptyLike(first.Blocks[0] as Paragraph)]);
            rows[g.Key] = rows[g.Key].With(cells: [.. old[..from], one, .. old[(to + 1)..]]);
        }
        return t.With(rows: rows);
    }, (path, cells) => new DocPosition(Selection.Story, path.InCell(cells.Top, cells.Cells.First().Cell), 0));

    /// <summary>Cuts a cell into rows and columns; its text stays in the first one. Several selected cells are merged first.</summary>
    public void SplitCells(int rows, int columns)
    {
        rows = Math.Clamp(rows, 1, 100);
        columns = Math.Clamp(columns, 1, 63);
        Group(EditKind.Table, () =>
        {
            MergeCells();
            ChangeTable((t, cells) => Split(t, cells, rows, columns), (path, cells) => new DocPosition(Selection.Story, path.InCell(cells.Top, cells.Cells.First().Cell), 0));
        });
    }

    private static Table? Split(Table t, CellBlock block, int parts, int columns)
    {
        var grid = block.Grid;
        var target = grid[block.Cells.First().Row, block.Cells.First().Cell];
        int top = target.TopRow, height = target.Rows;
        // rows first: a tall cell gives its own rows away, missing ones are put in below, where the other cells go on
        if (parts > 1)
        {
            var rows = t.Rows.ToList();
            int missing = Math.Max(0, parts - height), last = top + height - 1, total = height + missing;
            if (missing > 0)
            {
                var row = rows[last];
                var props = row.Props.Height is { } h ? row.Props with { Height = h / (missing + 1) } : row.Props;
                var below = row.Cells.Select(c => EmptyCell(c.Props with { Merge = VerticalMerge.Continue }, c)).ToArray();
                rows[last] = row.With(props, [.. row.Cells.Select((c, i) => grid[last, i].Column == target.Column || c.Props.Merge != VerticalMerge.None ? c
                    : c.With(c.Props with { Merge = VerticalMerge.Restart }))]);
                rows.InsertRange(last + 1, Enumerable.Range(0, missing).Select(_ => new TableRow { Props = props with { Header = null }, Cells = [.. below.Select(c => c.With())] }));
            }
            for (var r = 0; r < total; r++)
            {
                var part = r * parts / total;
                bool begins = r == 0 || (r - 1) * parts / total != part, goesOn = r + 1 < total && (r + 1) * parts / total == part;
                var merge = begins ? goesOn ? VerticalMerge.Restart : VerticalMerge.None : VerticalMerge.Continue;
                var column = rows[top + r].Props.GridBefore;
                rows[top + r] = rows[top + r].With(cells: [.. rows[top + r].Cells.Select(c =>
                {
                    var here = column == target.Column;
                    column += c.Props.Span;
                    return !here || c.Props.Merge == merge ? c : c.With(c.Props with { Merge = merge });
                })]);
            }
            t = t.With(rows: [.. rows]);
            grid = new TableGrid(t);
            height = total;
        }
        if (columns == 1) return t;
        var widths = grid.Widths();
        int left = widths.Take(target.Column).Sum(), wide = widths.Skip(target.Column).Take(target.Span).Sum();
        var boxes = new TableBoxes(grid, widths);
        for (var r = top; r < top + height; r++)
        {
            var i = boxes.Rows[r].Cells.FindIndex(c => c.Left == left);
            if (i < 0) continue;
            var was = boxes.Rows[r].Cells[i];
            boxes.Rows[r].Cells.RemoveAt(i);
            boxes.Rows[r].Cells.InsertRange(i, Enumerable.Range(0, columns).Select(k =>
                new TableBoxes.Box(left + wide * k / columns, left + wide * (k + 1) / columns, k == 0 ? was.Cell : EmptyCell(was.Cell.Props with { Span = 1 }, was.Cell))).ToList());
        }
        return boxes.ToTable();
    }

    // ───────────── sizes ─────────────

    /// <summary>The width of the selected columns in points; the others keep theirs.</summary>
    public void SetColumnWidth(double points) => ChangeTable((_, cells) =>
    {
        var widths = cells.Grid.Widths();
        for (var i = cells.Left; i < Math.Min(cells.Right, widths.Length); i++) widths[i] = Twips(points);
        return new TableBoxes(cells.Grid, widths).ToTable();
    });

    private static int Twips(double points) => Math.Clamp((int)Math.Round(points * 20), 40, 31680);

    /// <summary>All column widths at once, in points (dragging a line between columns); as many as <see cref="TableGrid.Columns"/>.</summary>
    public void SetColumnWidths(BlockPath table, IReadOnlyList<double> points)
    {
        var t = (Table)Document.BlockAt(Selection.Story, table);
        var grid = new TableGrid(t);
        if (points.Count != grid.Columns) throw new ArgumentException($"The table has {grid.Columns} columns.");
        Apply(EditKind.Table, Document.WithBlock(Selection.Story, table, new TableBoxes(grid, [.. points.Select(Twips)]).ToTable()!), Selection);
    }

    /// <summary>The height of the selected rows in points; null = as the text needs.</summary>
    public void SetRowHeight(double? points, LineRule rule = LineRule.AtLeast) => ChangeRows(p => p with { Height = points is { } h ? (int)Math.Round(h * 20) : null, HeightRule = points is null
        ? LineRule.Auto : rule });

    private void ChangeRows(Func<RowProps, RowProps> change) => ChangeTable((t, cells) =>
    {
        var rows = (TableRow[])t.Rows.Clone();
        var any = false;
        for (var r = cells.Top; r < cells.Bottom; r++)
        {
            var props = change(rows[r].Props);
            if (props == rows[r].Props) continue;
            rows[r] = rows[r].With(props);
            any = true;
        }
        return any ? t.With(rows: rows) : t;
    });

    /// <summary>The selected columns (all, when only the caret is in the table) share their width equally.</summary>
    public void DistributeColumns() => ChangeTable((_, cells) =>
    {
        var widths = cells.Grid.Widths();
        var (from, to) = cells.Right - cells.Left > 1 ? (cells.Left, Math.Min(cells.Right, widths.Length)) : (0, widths.Length);
        var total = widths[from..to].Sum();
        for (var i = from; i < to; i++) widths[i] = total * (i - from + 1) / (to - from) - total * (i - from) / (to - from);
        return new TableBoxes(cells.Grid, widths).ToTable();
    });

    /// <summary>The selected rows get the same height. <paramref name="totalPoints"/>: how tall they are together now (the layout knows).</summary>
    public void DistributeRows(double totalPoints)
    {
        if (TableAtSelection() is var (_, cells)) SetRowHeight(totalPoints / (cells.Bottom - cells.Top));
    }

    /// <summary>The selected rows repeat at the top of every page, or no longer.</summary>
    public void SetHeaderRow(bool on) => ChangeRows(p => p with { Header = on ? true : null });

    // ───────────── looks ─────────────

    private static IEnumerable<GridCell> AllCells(TableGrid grid) => Enumerable.Range(0, grid.Table.Rows.Length).SelectMany(grid.Row);

    private static Table WithCells(Table t, IEnumerable<GridCell> cells, Func<GridCell, TableCell, TableCell> change)
    {
        var rows = (TableRow[])t.Rows.Clone();
        var any = false;
        foreach (var g in cells.GroupBy(c => c.Row))
        {
            var with = (TableCell[])rows[g.Key].Cells.Clone();
            var here = false;
            foreach (var c in g)
            {
                var now = change(c, with[c.Cell]);
                here |= !ReferenceEquals(now, with[c.Cell]);
                with[c.Cell] = now;
            }
            if (here) rows[g.Key] = rows[g.Key].With(cells: with);
            any |= here;
        }
        return any ? t.With(rows: rows) : t;
    }

    private static TableCell WithProps(TableCell c, CellProps props) => props == c.Props ? c : c.With(props);

    /// <summary>
    /// Lines around and between the selected cells; null removes them. The neighbor's line at the same edge changes too, or it would
    /// still be seen. For the whole table they become the table's own.
    /// </summary>
    public void SetCellBorders(BorderSides sides, WBorder? line) => ChangeTable((t, cells) =>
    {
        var b = line ?? WBorder.None;
        var none = new WBorders();
        if (cells.IsWholeTable && (sides & (BorderSides.DiagonalDown | BorderSides.DiagonalUp)) == 0)
        {
            var own = t.Props.Borders ?? none;
            if (sides.HasFlag(BorderSides.Top)) own = own with { Top = b };
            if (sides.HasFlag(BorderSides.Bottom)) own = own with { Bottom = b };
            if (sides.HasFlag(BorderSides.Left)) own = own with { Left = b };
            if (sides.HasFlag(BorderSides.Right)) own = own with { Right = b };
            if (sides.HasFlag(BorderSides.InsideH)) own = own with { InsideH = b };
            if (sides.HasFlag(BorderSides.InsideV)) own = own with { InsideV = b };
            var cleared = WithCells(t, cells.Cells, (c, cell) =>
            {
                if (cell.Props.Borders is not { } x) return cell;
                if (sides.HasFlag(c.Row == 0 ? BorderSides.Top : BorderSides.InsideH)) x = x with { Top = null };
                if (sides.HasFlag(c.Row == cells.Bottom - 1 ? BorderSides.Bottom : BorderSides.InsideH)) x = x with { Bottom = null };
                if (sides.HasFlag(c.Column == 0 ? BorderSides.Left : BorderSides.InsideV)) x = x with { Left = null };
                if (sides.HasFlag(c.EndColumn >= cells.Right ? BorderSides.Right : BorderSides.InsideV)) x = x with { Right = null };
                return WithProps(cell, cell.Props with { Borders = x == none ? null : x });
            });
            return cleared.With(cleared.Props with { Borders = own });
        }
        return WithCells(t, AllCells(cells.Grid), (c, cell) =>
        {
            bool inRows = c.Row >= cells.Top && c.Row < cells.Bottom, inColumns = c.Column < cells.Right && c.EndColumn > cells.Left;
            var x = cell.Props.Borders ?? none;
            if (inRows && inColumns)
            {
                // the hidden parts of a tall cell have no lines between them
                if (c.Row == c.TopRow && sides.HasFlag(c.Row == cells.Top ? BorderSides.Top : BorderSides.InsideH)) x = x with { Top = b };
                if (c.Row == c.TopRow + c.Rows - 1 && sides.HasFlag(c.Row == cells.Bottom - 1 ? BorderSides.Bottom : BorderSides.InsideH)) x = x with { Bottom = b };
                if (sides.HasFlag(c.Column <= cells.Left ? BorderSides.Left : BorderSides.InsideV)) x = x with { Left = b };
                if (sides.HasFlag(c.EndColumn >= cells.Right ? BorderSides.Right : BorderSides.InsideV)) x = x with { Right = b };
                if (sides.HasFlag(BorderSides.DiagonalDown)) x = x with { DiagonalDown = b };
                if (sides.HasFlag(BorderSides.DiagonalUp)) x = x with { DiagonalUp = b };
            }
            else if (inColumns && c.Row == cells.Top - 1 && sides.HasFlag(BorderSides.Top)) x = x with { Bottom = b };
            else if (inColumns && c.Row == cells.Bottom && sides.HasFlag(BorderSides.Bottom)) x = x with { Top = b };
            else if (inRows && c.EndColumn == cells.Left && sides.HasFlag(BorderSides.Left)) x = x with { Right = b };
            else if (inRows && c.Column == cells.Right && sides.HasFlag(BorderSides.Right)) x = x with { Left = b };
            return x == (cell.Props.Borders ?? none) ? cell : cell.With(cell.Props with { Borders = x });
        });
    });

    /// <summary>The background of the selected cells; null = none (also where the table style gives one).</summary>
    public void SetCellShading(WColor? fill) => ChangeTable((t, cells) =>
        WithCells(t, cells.Cells, (_, c) => WithProps(c, c.Props with { Shading = new WShading("clear", WColor.Automatic, fill ?? WColor.Automatic) })));

    /// <summary>Where the text stands in the selected cells.</summary>
    public void SetCellAlign(CellAlign vertical, ParaAlign? horizontal = null) => ChangeTable((t, cells) => WithCells(t, cells.Cells, (_, c) =>
    {
        c = WithProps(c, c.Props with { VAlign = vertical == CellAlign.Top ? null : vertical });
        if (horizontal is not { } h || !c.Blocks.Any(b => b is Paragraph p && Document.Styles.Resolve(p.Props).Align != h)) return c;
        return c.With(blocks: [.. c.Blocks.Select(b => b is Paragraph p && Document.Styles.Resolve(p.Props).Align != h ? p.With(props: p.Props with { Align = h }) : b)]);
    }));

    /// <summary>Another table style; <paramref name="look"/>: which special rows and columns it shows (null = as before).</summary>
    public void SetTableStyle(string styleId, TableLook? look = null)
    {
        if (TableAtSelection() is not var (path, cells)) return;
        var d = Document;
        if (d.Styles.Get(styleId) is not { Kind: StyleKind.Table }) d = WithBuiltIn(d, styleId, out styleId);
        // lines and backgrounds set by hand would hide the style's
        var plain = WithCells(cells.Grid.Table, AllCells(cells.Grid), (_, c) => WithProps(c, c.Props with { Borders = null, Shading = null }));
        Apply(EditKind.Table, d.WithBlock(Selection.Story, path, plain.With(plain.Props with { Style = styleId, Look = look ?? plain.Props.Look, Borders = null, Shading = null })), Selection);
    }

    /// <summary>Changes the properties of the table as a whole: alignment, indent, cell margins, position…</summary>
    public void FormatTable(Func<TableProps, TableProps> change) => ChangeTable((t, _) => change(t.Props) is var p && p == t.Props ? t : t.With(p));

    /// <summary>Tab in a table: selects the next cell; behind the last one a new row is added. False outside of tables.</summary>
    public bool NextCell(bool back = false)
    {
        var at = Selection.Focus;
        if (!at.Path.InTable) return false;
        var path = at.Path.Table;
        var t = (Table)Document.BlockAt(at.Story, path);
        int r = at.Path.Row, c = at.Path.Cell;
        do
        {
            c += back ? -1 : 1;
            if (c < 0)
            {
                if (--r < 0) return true;
                c = t.Rows[r].Cells.Length - 1;
            }
            else if (c >= t.Rows[r].Cells.Length)
            {
                c = 0;
                if (++r < t.Rows.Length) continue;
                var added = WithRows(t, new CellBlock(new TableGrid(t), t.Rows.Length - 1, t.Rows.Length, 0, int.MaxValue), true, 1);
                Apply(EditKind.Table, Document.WithBlock(at.Story, path, added), new DocPosition(at.Story, path.InCell(t.Rows.Length, 0), 0));
                return true;
            }
        } while (t.Rows[r].Cells[c].Props.Merge == VerticalMerge.Continue);
        var cell = path.CellOf(r, c);
        Select(new DocRange(Document.FirstIn(at.Story, cell), Document.LastIn(at.Story, cell)));
        return true;
    }
}
