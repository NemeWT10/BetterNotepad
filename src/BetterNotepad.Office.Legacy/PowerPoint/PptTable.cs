using System.Text;
using BetterNotepad.Office.Legacy.Drawing;

namespace BetterNotepad.Office.Legacy.PowerPoint;

/// <summary>
/// A table: in the old format a group with a box for every cell and a line for every border. The columns and rows are found from
/// the places of the boxes.
/// </summary>
internal sealed class PptTable(PptInk ink, PptShapes shapes)
{
    private const int MaxCells = 20_000;

    private sealed class Cell
    {
        public required EscherRecord Shape;
        public required EscherOptions Options;
        public int Row, Column, Rows = 1, Columns = 1;
        public string Left = "", Right = "", Top = "", Bottom = "", Down = "", Up = "";
    }

    /// <summary>The table as p:graphicFrame; null when the boxes do not make one.</summary>
    public string? Write(EscherRecord group, PptBox around, int id, string names, string place)
    {
        var members = new List<(EscherRecord Shape, EscherOptions Options, PptBox Box, int Kind)>();
        foreach (var c in group.Children.Skip(1))
        {
            if (c.Type != EscherRecord.Shape || c.Child(EscherRecord.ShapeInfo) is not { } info) return null;
            members.Add((c, new EscherOptions(c), PptShapes.BoxOf(c), info.Instance));
        }
        var boxes = members.Where(static m => m.Kind != 20).ToList();
        if (boxes.Count is 0 or > MaxCells) return null;
        var xs = Edges(boxes.SelectMany(static m => new[] { m.Box.X, m.Box.X + m.Box.Width }));
        var ys = Edges(boxes.SelectMany(static m => new[] { m.Box.Y, m.Box.Y + m.Box.Height }));
        int columns = xs.Count - 1, rows = ys.Count - 1;
        if (columns < 1 || rows < 1 || (long)columns * rows > MaxCells) return null;

        var grid = new Cell?[rows, columns];
        var cells = new List<Cell>();
        foreach (var (shape, o, box, _) in boxes)
        {
            int column = At(xs, box.X), row = At(ys, box.Y), right = At(xs, box.X + box.Width), bottom = At(ys, box.Y + box.Height);
            if (right <= column || bottom <= row) return null;
            var cell = new Cell { Shape = shape, Options = o, Row = row, Column = column, Rows = bottom - row, Columns = right - column };
            for (var r = row; r < bottom; r++)
                for (var c = column; c < right; c++)
                {
                    if (grid[r, c] is not null) return null;
                    grid[r, c] = cell;
                }
            cells.Add(cell);
        }
        foreach (var (shape, o, box, _) in members.Where(static m => m.Kind == 20)) Border(shape, o, box, xs, ys, grid);

        var (x, y, w, h) = around;
        // the group may have been scaled as a whole
        double wide = w / (double)Math.Max(1, xs[^1] - xs[0]), high = h / (double)Math.Max(1, ys[^1] - ys[0]);
        var sb = new StringBuilder($"<p:graphicFrame><p:nvGraphicFramePr>{names}<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp=\"1\"/></p:cNvGraphicFramePr><p:nvPr>{place}</p:nvPr></p:nvGraphicFramePr>"
            + $"<p:xfrm><a:off x=\"{x.S()}\" y=\"{y.S()}\"/><a:ext cx=\"{w.S()}\" cy=\"{h.S()}\"/></p:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/table\"><a:tbl>"
            + "<a:tblPr><a:tableStyleId>{2D5ABB26-0587-4C30-8999-92F81FD0307C}</a:tableStyleId></a:tblPr><a:tblGrid>");
        for (var c = 0; c < columns; c++) sb.Append($"<a:gridCol w=\"{((long)Math.Round((xs[c + 1] - xs[c]) * wide)).S()}\"/>");
        sb.Append("</a:tblGrid>");
        for (var r = 0; r < rows; r++)
        {
            sb.Append($"<a:tr h=\"{((long)Math.Round((ys[r + 1] - ys[r]) * high)).S()}\">");
            for (var c = 0; c < columns; c++)
            {
                if (grid[r, c] is not { } cell)
                {
                    sb.Append("<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></a:txBody><a:tcPr/></a:tc>");
                    continue;
                }
                var first = cell.Row == r && cell.Column == c;
                sb.Append("<a:tc");
                if (cell.Rows > 1 && cell.Row == r) sb.Append($" rowSpan=\"{cell.Rows.S()}\"");
                if (cell.Columns > 1 && cell.Column == c) sb.Append($" gridSpan=\"{cell.Columns.S()}\"");
                if (cell.Column != c) sb.Append(" hMerge=\"1\"");
                if (cell.Row != r) sb.Append(" vMerge=\"1\"");
                sb.Append("><a:txBody><a:bodyPr/><a:lstStyle/>").Append(first ? shapes.Paragraphs(shapes.TextOf(cell.Shape), null) : "<a:p><a:endParaRPr/></a:p>").Append("</a:txBody>").Append(Properties(cell)).Append("</a:tc>");
            }
            sb.Append("</a:tr>");
        }
        return sb.Append("</a:tbl></a:graphicData></a:graphic></p:graphicFrame>").ToString();
    }

    private string Properties(Cell cell)
    {
        var body = PptShapes.Body(cell.Options);
        var sb = new StringBuilder("<a:tcPr");
        foreach (var (name, from, usual) in new[] { ("marL", "lIns", "91440"), ("marR", "rIns", "91440"), ("marT", "tIns", "45720"), ("marB", "bIns", "45720"), ("vert", "vert", "horz"), ("anchor", "anchor", "t"), ("anchorCtr", "anchorCtr", "0") })
            if (body[from] != usual) sb.Append($" {name}=\"{body[from]}\"");
        sb.Append('>');
        foreach (var (name, line) in new[] { ("lnL", cell.Left), ("lnR", cell.Right), ("lnT", cell.Top), ("lnB", cell.Bottom), ("lnTlToBr", cell.Down), ("lnBlToTr", cell.Up) })
            if (line.Length > 0) sb.Append($"<a:{name}{line[5..^7]}</a:{name}>");
        return sb.Append(ink.Fill(cell.Options)).Append("</a:tcPr>").ToString();
    }

    /// <summary>A line of the group becomes the border of the cells it runs along, or the diagonal of one.</summary>
    private void Border(EscherRecord shape, EscherOptions o, PptBox box, List<long> xs, List<long> ys, Cell?[,] grid)
    {
        var line = ink.Line(o);
        int left = At(xs, box.X), right = At(xs, box.X + box.Width), top = At(ys, box.Y), bottom = At(ys, box.Y + box.Height);
        int rows = ys.Count - 1, columns = xs.Count - 1;
        if (top == bottom)
        {
            for (var c = left; c < right; c++)
            {
                if (top < rows && grid[top, c] is { } under && under.Row == top) under.Top = line;
                if (top > 0 && grid[top - 1, c] is { } over && over.Row + over.Rows == top) over.Bottom = line;
            }
        }
        else if (left == right)
        {
            for (var r = top; r < bottom; r++)
            {
                if (left < columns && grid[r, left] is { } after && after.Column == left) after.Left = line;
                if (left > 0 && grid[r, left - 1] is { } before && before.Column + before.Columns == left) before.Right = line;
            }
        }
        else if (top < rows && left < columns && grid[top, left] is { } cell)
        {
            var flags = shape.Child(EscherRecord.ShapeInfo)!.Int(4);
            if ((flags & 0x40) != 0 != ((flags & 0x80) != 0)) cell.Up = line;
            else cell.Down = line;
        }
    }

    /// <summary>The different places in order; those next to each other are one, only rounded in different ways.</summary>
    private static List<long> Edges(IEnumerable<long> all)
    {
        var list = new List<long>();
        foreach (var v in all.Order())
            if (list.Count == 0 || v - list[^1] > 3200) list.Add(v);
        return list;
    }

    private static int At(List<long> edges, long v)
    {
        var i = edges.BinarySearch(v);
        if (i >= 0) return i;
        i = ~i;
        return i == 0 ? 0 : i == edges.Count ? i - 1 : v - edges[i - 1] <= edges[i] - v ? i - 1 : i;
    }
}
