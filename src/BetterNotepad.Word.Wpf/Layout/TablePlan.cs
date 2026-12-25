using System.Runtime.CompilerServices;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.Layout;

/// <summary>A cell with everything its table and style give it: place, margins, borders, fill.</summary>
internal sealed class PlanCell
{
    public required GridCell At { get; init; }
    public required TableCell Model { get; init; }
    public required TableContext Context { get; init; }
    /// <summary>Direct formatting over the style's.</summary>
    public required CellProps Props { get; init; }
    /// <summary>Margins in points.</summary>
    public double MarginTop, MarginLeft, MarginBottom, MarginRight;
    /// <summary>The borders shown, after the ones of neighbors were weighed against them.</summary>
    public WBorder? Top, Left, Bottom, Right;
    /// <summary>Edges from the table's left, in points.</summary>
    public double X, Width;
    public Rgba? Fill;

    /// <summary>Goes on a vertically merged cell from above: has no text of its own.</summary>
    public bool Covered => At.TopRow != At.Row;
    public double InnerWidth => Math.Max(1, Width - MarginLeft - MarginRight);
}

/// <summary>The columns of a table with their widths and the formatting of all cells; independent of pages.</summary>
internal sealed class TablePlan
{
    private static readonly ConditionalWeakTable<Table, Kept> Known = [];

    internal static void Trim() => Known.Clear();

    private sealed class Kept
    {
        public TablePlan? Plan;
        public double Room;
        public TableContext? Around;
        public StyleSheet? Styles;
    }

    public required Table Table { get; init; }
    public required TableProps Props { get; init; }
    public required TableGrid Grid { get; init; }
    public required PlanCell[][] Cells { get; init; }
    /// <summary>Column edges from the table's left, one more than columns.</summary>
    public required double[] Edges { get; init; }
    /// <summary>The first grid line from the column's left edge.</summary>
    public required double Left { get; init; }
    /// <summary>Thickness of the borders above every row, and below the last one.</summary>
    public required double[] RowBorders { get; init; }
    /// <summary>Room between two cells and between the cells and the outer border (twice what the file says); 0 = cells share their borders.</summary>
    public double Spacing { get; init; }
    /// <summary>The border around the table when the cells stand apart.</summary>
    public WBorders? Outer { get; init; }
    public double Width => Edges[^1];

    /// <summary>How many rows at the top are repeated on every page.</summary>
    public int HeaderRows { get; init; }

    /// <summary>From the place a table outside of the flow is given to its first grid line, and from the last one to where it ends.</summary>
    public double Before { get; init; }
    public double Behind { get; init; }

    /// <summary>How far the outer lines stand out from the grid.</summary>
    public double EdgeLeft { get; init; }
    public double EdgeRight { get; init; }

    public static TablePlan Of(LayoutContext x, FlowFiller filler, Table table, double room, TableContext? around)
    {
        var k = Known.GetOrCreateValue(table);
        lock (k)
        {
            // text in cells may change with its numbers; widths that depend on it are measured again then (cheap: the text is kept shaped)
            if (k.Plan is { } p && k.Room == room && ReferenceEquals(k.Around, around) && ReferenceEquals(k.Styles, x.Styles)) return p;
            (k.Room, k.Around, k.Styles) = (room, around, x.Styles);
            return k.Plan = Make(x, filler, table, room, around);
        }
    }

    private static TablePlan Make(LayoutContext x, FlowFiller filler, Table table, double room, TableContext? around)
    {
        var props = x.Styles.ResolveTable(table.Props);
        var grid = new TableGrid(table);
        var columns = Math.Max(1, grid.Columns);
        int rows = table.Rows.Length;
        var look = props.Look ?? TableLook.FirstRow | TableLook.FirstColumn | TableLook.NoColumnBands;
        int rowBand = props.RowBandSize ?? 1, columnBand = props.ColumnBandSize ?? 1;
        var heads = StyleSheet.HeadRows(table, look);
        var cells = new PlanCell[rows][];
        for (var r = 0; r < rows; r++)
        {
            var row = table.Rows[r];
            var over = row.Props.TableOverride is { } o ? props.With(o) : props;
            cells[r] = new PlanCell[row.Cells.Length];
            for (var c = 0; c < row.Cells.Length; c++)
            {
                var at = grid[r, c];
                var parts = StyleSheet.PartsOf(look, heads, r, rows, c, row.Cells.Length, rowBand, columnBand);
                var context = x.Styles.CellContext(table.Props.Style, parts);
                var model = row.Cells[c];
                var p = context.Cell.With(model.Props);
                var m = p.Margins;
                var t = over.CellMargins;
                cells[r][c] = new PlanCell
                {
                    At = at, Model = model, Context = context, Props = p,
                    MarginTop = (m?.Top ?? t?.Top ?? 0) / 20.0, MarginBottom = (m?.Bottom ?? t?.Bottom ?? 0) / 20.0, MarginLeft = (m?.Left ?? t?.Left ?? 115) / 20.0, MarginRight = (m?.Right ?? t?.Right ?? 115) / 20.0,
                    Fill = FillOf(p.Shading ?? over.Shading, x.Document.Theme),
                };
            }
        }
        Borders(x, table, props, look, heads, rowBand, columnBand, grid, cells);
        var spacing = (props.CellSpacing ?? 0) / 10.0;
        if (spacing > 0)
            foreach (var row in cells)
                foreach (var c in row)
                {
                    // every cell has a box of its own: its borders stand inside of it
                    var inside = props.Borders;
                    c.Top = c.Model.Props.Borders?.Top ?? inside?.InsideH;
                    c.Bottom = c.Model.Props.Borders?.Bottom ?? inside?.InsideH;
                    c.Left = c.Model.Props.Borders?.Left ?? inside?.InsideV;
                    c.Right = c.Model.Props.Borders?.Right ?? inside?.InsideV;
                    c.MarginTop += BorderMath.Thickness(c.Top);
                    c.MarginBottom += BorderMath.Thickness(c.Bottom);
                    c.MarginLeft += BorderMath.Thickness(c.Left);
                    c.MarginRight += BorderMath.Thickness(c.Right);
                }
        var borders = new double[rows + 1];
        for (var r = 0; r < rows; r++)
            foreach (var c in cells[r])
            {
                borders[r] = Math.Max(borders[r], c.Covered ? 0 : BorderMath.Thickness(c.Top));
                if (r == rows - 1 || c.At.TopRow + c.At.Rows == rows) borders[rows] = Math.Max(borders[rows], BorderMath.Thickness(c.Bottom));
            }

        double edgeLeft = 0, edgeRight = 0, textLeft = 0;
        if (spacing > 0)
        {
            Array.Fill(borders, spacing);
            borders[0] += BorderMath.Thickness(props.Borders?.Top);
            borders[rows] += BorderMath.Thickness(props.Borders?.Bottom);
            (edgeLeft, edgeRight) = (BorderMath.Thickness(props.Borders?.Left), BorderMath.Thickness(props.Borders?.Right));
        }
        for (var r = 0; r < rows && spacing <= 0; r++)
        {
            if (cells[r].Length == 0) continue;
            edgeLeft = Math.Max(edgeLeft, BorderMath.Thickness(cells[r][0].Left));
            edgeRight = Math.Max(edgeRight, BorderMath.Thickness(cells[r][^1].Right));
        }
        // a table inside of a cell stands at the cell's text edge in every version
        if (cells[0].Length > 0 && around is null) textLeft = cells[0][0].MarginLeft;
        // Word 2013: the outer edge of the border stands on the text edge; before, the text in the cells did
        var usable = x.Modern ? room - (edgeLeft + edgeRight) / 2 : room + textLeft + (cells[0].Length > 0 && around is null ? cells[0][^1].MarginRight : 0);
        var widths = new ColumnFitter(x, filler, table, props, cells, columns, usable - spacing * (columns + 1), room).Widths();
        // edges run through the middle of the gaps between the cells, the outer ones along the table's border
        var edges = new double[columns + 1];
        for (var i = 0; i < columns; i++) edges[i + 1] = edges[i] + widths[i] + (i == 0 ? spacing : spacing / 2) + (i == columns - 1 ? spacing : spacing / 2);
        foreach (var row in cells)
            foreach (var c in row)
            {
                int from = Math.Min(c.At.Column, columns), to = Math.Min(c.At.EndColumn, columns);
                c.X = edges[from] + (from == 0 ? spacing : spacing / 2);
                c.Width = edges[to] - (to == columns ? spacing : spacing / 2) - c.X;
            }
        var indent = (props.Indent ?? 0) / 20.0;
        var align = props.Align ?? ParaAlign.Left;
        var right = x.Modern ? room - edgeRight / 2 : room + (cells[0].Length > 0 && around is null ? cells[0][^1].MarginRight : 0);
        var mirrored = props.RightToLeft == true;
        var left = align switch
        {
            ParaAlign.Center => (room - edges[^1]) / 2,
            // the columns of a table from right to left begin on the right
            ParaAlign.Left when mirrored => right - edges[^1] - indent,
            ParaAlign.Right when !mirrored => right - edges[^1],
            _ => indent + (x.Modern ? edgeLeft / 2 : -textLeft),
        };
        if (mirrored)
        {
            foreach (var row in cells)
                foreach (var c in row)
                {
                    c.X = edges[^1] - c.X - c.Width;
                    (c.Left, c.Right) = (c.Right, c.Left);
                    (c.MarginLeft, c.MarginRight) = (c.MarginRight, c.MarginLeft);
                }
            edges = [.. edges.Reverse().Select(e => edges[^1] - e)];
        }
        var headers = 0;
        while (headers < rows && table.Rows[headers].Props.Header == true) headers++;
        var (before, behind) = x.Modern ? (edgeLeft / 2, edgeRight / 2) : (-textLeft, cells[0].Length > 0 ? -cells[0][^1].MarginRight : 0);
        return new TablePlan { Before = before, Behind = behind, EdgeLeft = edgeLeft / 2, EdgeRight = edgeRight / 2, Table = table, Props = props, Grid = grid, Cells = cells, Edges = edges, Left = left, RowBorders = borders, Spacing = spacing, Outer = spacing > 0 ? props.Borders : null, HeaderRows = headers == rows ? 0 : headers };
    }

    internal static Rgba? FillOf(WShading? s, Theme theme)
    {
        if (s is null || s.Pattern == "nil") return null;
        var fill = s.Fill.Resolve(theme);
        if (s.Pattern == "solid") return s.Color.Resolve(theme) ?? Rgba.Black;
        if (s.Pattern.StartsWith("pct", StringComparison.Ordinal) && int.TryParse(s.Pattern.AsSpan(3), out var pct))
        {
            Rgba front = s.Color.Resolve(theme) ?? Rgba.Black, back = fill ?? Rgba.White;
            var k = pct / 100.0;
            return Rgba.From((front.R * k + back.R * (1 - k)) / 255, (front.G * k + back.G * (1 - k)) / 255, (front.B * k + back.B * (1 - k)) / 255);
        }
        return fill;
    }

    // ───────────── borders ─────────────

    private static void Borders(LayoutContext x, Table table, TableProps props, TableLook look, int heads, int rowBand, int columnBand, TableGrid grid, PlanCell[][] cells)
    {
        var rows = cells.Length;
        var chain = x.Styles.Chain(table.Props.Style ?? x.Styles.DefaultTableStyle);
        for (var r = 0; r < rows; r++)
        {
            var outer = table.Rows[r].Props.TableOverride?.Borders is { } o ? ParaProps.MergeBorders(props.Borders, o) : props.Borders;
            for (var c = 0; c < cells[r].Length; c++)
            {
                var cell = cells[r][c];
                bool firstRow = r == 0, lastRow = cell.At.TopRow + cell.At.Rows >= rows || r == rows - 1, firstColumn = cell.At.Column == 0, lastColumn = c == cells[r].Length - 1;
                cell.Top = firstRow ? outer?.Top : outer?.InsideH;
                cell.Bottom = lastRow ? outer?.Bottom : outer?.InsideH;
                cell.Left = firstColumn ? outer?.Left : outer?.InsideV;
                cell.Right = lastColumn ? outer?.Right : outer?.InsideV;
                // parts of the style, weakest first; between two cells of the same part its inside lines count
                foreach (var part in StyleSheet.PartsOf(look, heads, r, rows, c, cells[r].Length, rowBand, columnBand))
                    foreach (var s in chain)
                    {
                        if (s.TableParts?.GetValueOrDefault(part) is not { } f) continue;
                        foreach (var b in new[] { part == TablePart.WholeTable ? null : f.Table.Borders, f.Cell.Borders })
                        {
                            if (b is null) continue;
                            cell.Top = (Same(r - 1, c, part) ? b.InsideH : b.Top) ?? cell.Top;
                            cell.Bottom = (Same(r + 1, c, part) ? b.InsideH : b.Bottom) ?? cell.Bottom;
                            cell.Left = (Same(r, c - 1, part) ? b.InsideV : b.Left) ?? cell.Left;
                            cell.Right = (Same(r, c + 1, part) ? b.InsideV : b.Right) ?? cell.Right;
                        }
                    }
                if (cell.Model.Props.Borders is { } own)
                {
                    cell.Top = own.Top ?? cell.Top;
                    cell.Bottom = own.Bottom ?? cell.Bottom;
                    cell.Left = own.Left ?? cell.Left;
                    cell.Right = own.Right ?? cell.Right;
                }

                bool Same(int row, int column, TablePart part)
                {
                    if (row < 0 || row >= rows || column < 0 || column >= cells[row].Length) return false;
                    if (part is TablePart.Band1Rows or TablePart.Band2Rows && row != r && rowBand <= 1) return false;
                    if (part is TablePart.Band1Columns or TablePart.Band2Columns && column != c && columnBand <= 1) return false;
                    return StyleSheet.PartsOf(look, heads, row, rows, column, cells[row].Length, rowBand, columnBand).Contains(part);
                }
            }
        }
        // neighbors share one line: the stronger border shows on both
        if (props.CellSpacing is > 0) return;
        for (var r = 0; r < rows; r++)
            for (var c = 0; c < cells[r].Length; c++)
            {
                var cell = cells[r][c];
                if (c + 1 < cells[r].Length)
                {
                    var next = cells[r][c + 1];
                    cell.Right = next.Left = Shared(cell.Right, next.Left, cell.Model.Props.Borders?.Right, next.Model.Props.Borders?.Left);
                }
                if (r + 1 >= rows) continue;
                foreach (var below in cells[r + 1])
                {
                    if (below.At.EndColumn <= cell.At.Column || below.At.Column >= cell.At.EndColumn) continue;
                    if (below.At.TopRow <= r)
                    {
                        // inside of a merged cell there is no line
                        if (cell.At.TopRow == below.At.TopRow && cell.At.Column == below.At.Column) cell.Bottom = below.Top = null;
                        continue;
                    }
                    var line = Shared(cell.Bottom, below.Top, cell.Model.Props.Borders?.Bottom, below.Model.Props.Borders?.Top);
                    below.Top = line;
                    if (below.At.Column <= cell.At.Column && below.At.EndColumn >= cell.At.EndColumn) cell.Bottom = line;
                }
            }

        // a border set on one of the two cells beats what the table gives the other
        static WBorder? Shared(WBorder? a, WBorder? b, WBorder? ownA, WBorder? ownB)
        {
            if (ownA is not null && ownB is null) return ownA.Visible || b is not { Visible: true } ? ownA : ownA.Style == "nil" ? ownA : b;
            if (ownB is not null && ownA is null) return ownB.Visible || a is not { Visible: true } ? ownB : ownB.Style == "nil" ? ownB : a;
            return BorderMath.Stronger(a, b);
        }
    }
}
