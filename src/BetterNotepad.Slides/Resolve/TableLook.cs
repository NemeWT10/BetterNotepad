using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Resolve;

/// <summary>
/// What a table looks like: every cell's fill and text styles, and each line between cells once. Made of the table style (its parts in
/// the order of their weight) and what the cells say themselves.
/// </summary>
public sealed class TableLook
{
    /// <summary>Parts of a style from the weakest to the strongest.</summary>
    [Flags]
    private enum Region
    {
        Band1V = 1, Band2V = 2, Band1H = 4, Band2H = 8, LastColumn = 16, FirstColumn = 32, LastRow = 64, FirstRow = 128, SouthEast = 256, SouthWest = 512, NorthEast = 1024, NorthWest = 2048,
    }

    private static readonly (Region Region, string Name)[] Names =
    [
        (Region.Band1V, "a:band1V"), (Region.Band2V, "a:band2V"), (Region.Band1H, "a:band1H"), (Region.Band2H, "a:band2H"), (Region.LastColumn, "a:lastCol"), (Region.FirstColumn, "a:firstCol"), (Region.LastRow, "a:lastRow"),
        (Region.FirstRow, "a:firstRow"), (Region.SouthEast, "a:seCell"), (Region.SouthWest, "a:swCell"), (Region.NorthEast, "a:neCell"), (Region.NorthWest, "a:nwCell"),
    ];

    private readonly CellLook[,] _cells;
    private readonly LineLook?[,] _vertical, _horizontal;

    private TableLook(CellLook[,] cells, LineLook?[,] vertical, LineLook?[,] horizontal, Fill background) => (_cells, _vertical, _horizontal, Background) = (cells, vertical, horizontal, background);

    /// <summary>Behind all cells.</summary>
    public Fill Background { get; }

    public CellLook this[int row, int column] => _cells[row, column];

    /// <summary>The line left of a column in a row (<paramref name="edge"/> = number of columns: the table's right side); null = none.</summary>
    public LineLook? Vertical(int row, int edge) => _vertical[row, edge];

    /// <summary>The line above a row in a column (<paramref name="edge"/> = number of rows: the bottom).</summary>
    public LineLook? Horizontal(int edge, int column) => _horizontal[edge, column];

    internal static TableLook Make(Table table, PageResolver page)
    {
        int rows = table.Rows.Length, columns = table.Columns.Length;
        var theme = page.Theme;
        var style = TableStyles.Find(page.TableStyles, table.StyleId);
        var options = table.Options;
        var whole = style?.Child("a:wholeTbl");
        var cells = new CellLook[rows, columns];
        var vertical = new LineLook?[rows, columns + 1];
        var horizontal = new LineLook?[rows + 1, columns];
        // how strongly the present line of an edge is wanted
        var verticalRank = new int[rows, columns + 1];
        var horizontalRank = new int[rows + 1, columns];
        var regions = new Region[rows, columns];
        for (var r = 0; r < rows; r++)
            for (var c = 0; c < columns; c++) regions[r, c] = RegionOf(r, c);

        var background = Fill.None;
        if (style?.Child("a:tblBg") is { } bg) background = FillOf(bg) ?? Fill.None;
        if (table.Properties is { } own && ShapeLook.FillOf(own, theme) is { } ownFill) background = ownFill;

        for (var r = 0; r < rows; r++)
            for (var c = 0; c < columns; c++)
            {
                var region = regions[r, c];
                Fill fill = FillOf(whole?.Child("a:tcStyle")) ?? Fill.None;
                RunValues? text = RunOf(whole?.Child("a:tcTxStyle"));
                Edges(r, c, whole, 1, r == 0, r == rows - 1, c == 0, c == columns - 1);
                for (var i = 0; i < Names.Length; i++)
                {
                    var (which, name) = Names[i];
                    if ((region & which) == 0 || style?.Child(name) is not { } part) continue;
                    if (FillOf(part.Child("a:tcStyle")) is { } f) fill = f;
                    if (RunOf(part.Child("a:tcTxStyle")) is { } t) text = text is null ? t : t.Over(text);
                    Edges(r, c, part, 2 + i, r == 0 || (regions[r - 1, c] & which) == 0, r == rows - 1 || (regions[r + 1, c] & which) == 0, c == 0 || (regions[r, c - 1] & which) == 0, c == columns - 1 || (regions[r, c + 1] & which) == 0);
                }
                var cell = table[r, c];
                var p = cell.Properties;
                if (ShapeLook.FillOf(p, theme) is { } cellFill) fill = cellFill;
                cells[r, c] = new CellLook(fill, BodyOf(cell), page.CellStyles((table.StyleId ?? "") + (int)region, text, cell.Text), Own(p, "a:lnTlToBr"), Own(p, "a:lnBlToTr"));
            }

        // what cells say themselves wins; a merged cell speaks for its whole outline
        for (var r = 0; r < rows; r++)
            for (var c = 0; c < columns; c++)
            {
                var cell = table[r, c];
                if (cell.IsCovered) continue;
                int bottom = Math.Min(r + cell.RowSpan, rows), right = Math.Min(c + cell.ColumnSpan, columns);
                for (var i = r; i < bottom; i++)
                    for (var j = c; j < right; j++)
                    {
                        if (j > c) vertical[i, j] = null;
                        if (i > r) horizontal[i, j] = null;
                    }
                var p = cell.Properties;
                // where two cells meet, only what the first says about its right side or bottom counts, also that there is no line there: PowerPoint
                // writes the line into both, and shows none that only the second one has
                for (var i = r; i < bottom; i++)
                {
                    if (c == 0) Put(vertical, verticalRank, i, c, Own(p, "a:lnL"), 1000);
                    Put(vertical, verticalRank, i, right, Own(p, "a:lnR"), 1001);
                }
                for (var j = c; j < right; j++)
                {
                    if (r == 0) Put(horizontal, horizontalRank, r, j, Own(p, "a:lnT"), 1000);
                    Put(horizontal, horizontalRank, bottom, j, Own(p, "a:lnB"), 1001);
                }
            }
        return new TableLook(cells, vertical, horizontal, background);

        Region RegionOf(int r, int c)
        {
            Region x = 0;
            bool top = options.FirstRow && r == 0, last = options.LastRow && r == rows - 1 && !top, left = options.FirstColumn && c == 0, right = options.LastColumn && c == columns - 1 && !left;
            if (options.BandedColumns && !left && !right) x |= (c - (options.FirstColumn ? 1 : 0)) % 2 == 0 ? Region.Band1V : Region.Band2V;
            if (options.BandedRows && !top && !last) x |= (r - (options.FirstRow ? 1 : 0)) % 2 == 0 ? Region.Band1H : Region.Band2H;
            if (left) x |= Region.FirstColumn;
            if (right) x |= Region.LastColumn;
            if (last) x |= Region.LastRow | (left ? Region.SouthWest : 0) | (right ? Region.SouthEast : 0);
            if (top) x |= Region.FirstRow | (left ? Region.NorthWest : 0) | (right ? Region.NorthEast : 0);
            return x;
        }

        void Edges(int r, int c, XElem? part, int rank, bool top, bool bottom, bool left, bool right)
        {
            if (part?.Path("a:tcStyle", "a:tcBdr") is not { Children.Count: > 0 } b) return;
            Put(horizontal, horizontalRank, r, c, Border(b, top ? "a:top" : "a:insideH"), rank);
            Put(horizontal, horizontalRank, r + 1, c, Border(b, bottom ? "a:bottom" : "a:insideH"), rank);
            Put(vertical, verticalRank, r, c, Border(b, left ? "a:left" : "a:insideV"), rank);
            Put(vertical, verticalRank, r, c + 1, Border(b, right ? "a:right" : "a:insideV"), rank);
        }

        static void Put(LineLook?[,] lines, int[,] ranks, int i, int j, LineLook? line, int rank)
        {
            if (line is null || ranks[i, j] > rank) return;
            lines[i, j] = line.Visible ? line : null;
            ranks[i, j] = rank;
        }

        LineLook? Border(XElem borders, string side)
        {
            if (borders.Child(side) is not { } e) return null;
            if (e.Child("a:ln") is { } ln) return ShapeLook.ReadLine(ln, theme, null, null) is var line && ln.Double("w") is null && line.Visible ? line with { Width = 1 } : line;
            if (e.Child("a:lnRef") is not { } reference || reference.Int("idx") is not > 0) return null;
            return ShapeLook.Resolve(null, XElem.Around("p:style", reference), theme).Line;
        }

        LineLook? Own(XElem? p, string name) => p?.Child(name) is { } ln && ln.Children.Count > 0 ? ShapeLook.ReadLine(ln, theme, null, new LineLook(Fill.None, 1)) : null;

        Fill? FillOf(XElem? holder)
        {
            if (holder is null) return null;
            if (holder.Child("a:fill") is { } f) return ShapeLook.FillOf(f, theme);
            return holder.Child("a:fillRef") is { } reference ? ShapeLook.Resolve(null, XElem.Around("p:style", reference), theme).Fill : null;
        }

        static RunValues? RunOf(XElem? t)
        {
            if (t is null) return null;
            var font = PageResolver.FontReference(t.Child("a:fontRef"));
            var colored = t.Children.Any(static c => c.Name.EndsWith("Clr", StringComparison.Ordinal));
            return new RunValues
            {
                Bold = t["b"] switch { "on" => true, "off" => false, _ => null }, Italic = t["i"] switch { "on" => true, "off" => false, _ => null }, Fill = colored ? t : font?.Fill,
                Latin = t.Path("a:font", "a:latin")?["typeface"] ?? font?.Latin, EastAsian = font?.EastAsian, Complex = font?.Complex,
            };
        }

        static BodyLook BodyOf(TableCell cell)
        {
            var p = cell.Properties;
            var body = cell.Text.Properties;
            return new BodyLook
            {
                Left = Pt("marL") ?? 7.2, Right = Pt("marR") ?? 7.2, Top = Pt("marT") ?? 3.6, Bottom = Pt("marB") ?? 3.6, Anchor = p?["anchor"] ?? "t", AnchorCenter = p?.Bool("anchorCtr") == true, Direction = p?["vert"] ?? "horz",
                HorizontalOverflow = p?["horzOverflow"] ?? "clip", Autofit = AutofitKind.None, KeepsOuterSpacing = body?.Bool("spcFirstLastPara") == true,
            };

            double? Pt(string name) => p?.Double(name) / Units.EmuPerPoint;
        }
    }
}
