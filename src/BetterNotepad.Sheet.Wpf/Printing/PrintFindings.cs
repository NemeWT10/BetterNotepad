using BetterNotepad.Sheet.Storage;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Sheet.Wpf.Printing;

public enum PrintProblem : byte
{
    /// <summary>The last columns (<see cref="PrintFinding.Items"/>) fall on pages of their own.</summary>
    LonelyColumns,
    /// <summary>Only text that runs out of its cell falls on pages of its own.</summary>
    TextRunsOver,
    /// <summary>The last rows fall on a page of their own.</summary>
    LonelyRows,
    /// <summary>Pages with nothing on them, because of something far away or of formatting only (<see cref="PrintFinding.Cause"/>).</summary>
    EmptyPages,
    /// <summary>Printed smaller than about 7 points.</summary>
    SmallText,
    /// <summary>A table over several pages without its header on each.</summary>
    HeaderNotRepeated,
    /// <summary>The print area ends inside a table or in front of further data.</summary>
    AreaCutsData,
    /// <summary>Hidden rows or columns are not printed.</summary>
    HiddenLeftOut,
}

/// <summary>What makes pages print that look empty.</summary>
public enum EmptyCause : byte { None, Value, Spaces, Drawing, Format }

/// <summary>
/// One thing about a print that is probably not meant. The texts are made from it by <see cref="PrintWords"/>; <see cref="Fix"/> are
/// the settings with it put right.
/// </summary>
public sealed record PrintFinding(PrintProblem Problem, PrintSetup Fix)
{
    /// <summary>The columns or rows it is about.</summary>
    public Band Items { get; init; }

    /// <summary>The cells it is about.</summary>
    public CellRange? Cells { get; init; }

    /// <summary>How many pages (or hidden rows) are concerned.</summary>
    public int Count { get; init; }

    /// <summary>Hidden columns.</summary>
    public int Columns { get; init; }

    public EmptyCause Cause { get; init; }

    /// <summary>The name of a table or drawing.</summary>
    public string? Name { get; init; }

    /// <summary>Size of the letters in points: now, and with the fix.</summary>
    public double Size { get; init; }
    public double FixedSize { get; init; }

    /// <summary>The fix turns the pages.</summary>
    public bool Turns { get; init; }

    /// <summary>Pages with the fix.</summary>
    public int FixedPages { get; init; }
}

/// <summary>Looks for what people are surprised by when the paper comes out.</summary>
internal static class PrintFindings
{
    private const double SmallestText = 7;

    public static IReadOnlyList<PrintFinding> Of(PrintPlan plan, PrintSource source)
    {
        var found = new List<PrintFinding>();
        if (plan.PageCount == 0 || source.Content.IsChart) return found;
        Empty(plan, source, found);
        if (found.Count == 0) Lonely(plan, source, found); // empty pages come first: without them the others look different
        Small(plan, source, found);
        Cut(plan, source, found);
        Header(plan, source, found);
        Hidden(plan, source, found);
        return found;
    }

    private static PrintPlan With(PrintPlan plan, PrintSource source, PrintSetup setup) => new(source, setup, plan.Only);

    private static double SizeAt(PrintSource source, PrintPlan plan) => source.Content.NormalFont.Size * plan.Percent / 100;

    private static CellRange CellsOf(SheetDrawing d) => d.Anchor.Kind == AnchorKind.TwoCell
        ? new CellRange(d.Anchor.From.Row, d.Anchor.From.Column, d.Anchor.To.Row, d.Anchor.To.Column) : new CellRange(d.Anchor.From.Row, d.Anchor.From.Column, d.Anchor.From.Row, d.Anchor.From.Column);

    // ───────────── columns and rows alone on a page ─────────────

    private static void Lonely(PrintPlan plan, PrintSource source, List<PrintFinding> found)
    {
        foreach (var area in plan.Areas)
        {
            var grid = area.Grid;
            if (grid.Across.Count > 1 && !area.Columns[^1].ByHand)
            {
                var last = area.Columns[^1];
                var fix = plan.Setup.FitWidth();
                var fitted = With(plan, source, fix);
                // a narrow rest is worth smaller letters; half a page of columns only when the text stays easy to read
                if (SizeAt(source, fitted) >= (grid.Across[^1].To - grid.Across[^1].From <= 0.4 * grid.RoomWidth ? 5 : SmallestText))
                {
                    var texts = !AnyContent(source.Content, new CellRange(area.Range.Top, last.First, area.Range.Bottom, last.Last));
                    found.Add(new PrintFinding(texts ? PrintProblem.TextRunsOver : PrintProblem.LonelyColumns, fix) { Items = new Band(last.First, last.Last), Count = grid.Down.Count, FixedPages = fitted.PageCount, FixedSize = SizeAt(source, fitted) });
                    return;
                }
            }
            if (plan.Areas.Count == 1 && grid.Down.Count > 1 && !area.Rows[^1].ByHand && grid.Down[^1].To - grid.Down[^1].From <= 0.12 * grid.RoomHeight)
            {
                var last = area.Rows[^1];
                var fix = plan.Setup with { Page = plan.Setup.Page with { FitToPage = true, FitWidth = grid.Across.Count, FitHeight = grid.Down.Count - 1 } };
                var fitted = With(plan, source, fix);
                if (fitted.Percent < 0.85 * plan.Percent) continue;
                found.Add(new PrintFinding(PrintProblem.LonelyRows, fix) { Items = new Band(last.First, last.Last), Count = grid.Across.Count, FixedPages = fitted.PageCount });
                return;
            }
        }
    }

    private static bool AnyContent(SheetContent content, CellRange r)
    {
        var store = content.Sheet.Store;
        for (var row = store.NextRow(r.Top); row >= 0 && row <= r.Bottom; row = store.NextRow(row + 1))
        {
            var cells = store.Row(row);
            for (var i = CellStore.LowerBound(cells, r.Left); i < cells.Length && cells[i].Column <= r.Right; i++)
                if (cells[i].Kind != CellKind.Blank) return true;
        }
        foreach (var d in content.Sheet.Drawings)
            if (!d.Hidden && CellsOf(d).Intersects(r)) return true;
        return false;
    }

    // ───────────── empty pages ─────────────

    private static void Empty(PrintPlan plan, PrintSource source, List<PrintFinding> found)
    {
        if (plan.PageCount < 2 || plan.Areas.Count != 1 || plan.Only is not null) return;
        var area = plan.Areas[0];
        var range = area.Range;
        var sheet = source.Sheet;
        var store = sheet.Store;
        int across = area.Columns.Count, down = area.Rows.Count;

        // which pages hold something real, and the first thing on each of them
        var real = new bool[across, down];
        var first = new Dictionary<(int X, int Y), (CellRange Cells, EmptyCause Cause, string? Name)>();
        var blanks = new Dictionary<int, bool>();
        for (var row = store.NextRow(range.Top); row >= 0 && row <= range.Bottom; row = store.NextRow(row + 1))
        {
            var y = PlanArea.PartOf(area.Rows, row);
            if (y < 0) continue;
            foreach (var c in store.Row(row))
            {
                if (c.Kind == CellKind.Blank || c.Column < range.Left || c.Column > range.Right) continue;
                var x = PlanArea.PartOf(area.Columns, c.Column);
                if (x < 0 || real[x, y]) continue;
                var spaces = c.Kind == CellKind.Text && IsBlankText(c);
                if (!spaces) real[x, y] = true;
                if (!spaces || !first.ContainsKey((x, y))) first[(x, y)] = (new CellRange(row, c.Column, row, c.Column), spaces ? EmptyCause.Spaces : EmptyCause.Value, null);
            }
        }
        foreach (var d in sheet.Drawings)
        {
            if (d.Hidden) continue;
            var cells = CellsOf(d);
            for (var y = 0; y < down; y++)
            for (var x = 0; x < across; x++)
                if (!real[x, y] && cells.Left <= area.Columns[x].Last && cells.Right >= area.Columns[x].First && cells.Top <= area.Rows[y].Last && cells.Bottom >= area.Rows[y].First)
                {
                    real[x, y] = true;
                    first[(x, y)] = (cells, EmptyCause.Drawing, d.Name);
                }
        }

        // the block that starts at the first page; what stands behind a whole stripe of empty pages is far away
        int endX = across - 1, endY = down - 1;
        for (var x = 0; x < across; x++)
            if (!Enumerable.Range(0, down).Any(y => real[x, y]))
            {
                endX = x - 1;
                break;
            }
        for (var y = 0; y < down; y++)
            if (!Enumerable.Range(0, across).Any(x => real[x, y]))
            {
                endY = y - 1;
                break;
            }
        if (endX < 0 || endY < 0 || endX == across - 1 && endY == down - 1) return;
        var empty = 0;
        for (var y = 0; y < down; y++)
        for (var x = 0; x < across; x++)
            if (!real[x, y] && area.PageAt(x, y) >= 0) empty++;
        // text running over a page edge is somebody else's finding
        if (empty == 0 || endY == down - 1 && first.Keys.All(k => k.X <= endX) && !AnyFormat(new CellRange(range.Top, area.Columns[endX].Last + 1, range.Bottom, range.Right))) return;

        // the last row and column with something to see on the pages that stay
        int bottom = range.Top, right = range.Left, lastRow = area.Rows[endY].Last, lastColumn = area.Columns[endX].Last;
        for (var row = store.NextRow(range.Top); row >= 0 && row <= lastRow; row = store.NextRow(row + 1))
            foreach (var c in store.Row(row))
                if (c.Column <= lastColumn && (c.Kind != CellKind.Blank || HasFormat(c.Style))) (bottom, right) = (row, Math.Max(right, c.Column));
        foreach (var d in sheet.Drawings)
            if (!d.Hidden && CellsOf(d) is var o && o.Top <= lastRow && o.Left <= lastColumn) (bottom, right) = (Math.Max(bottom, o.Bottom), Math.Max(right, o.Right));
        right = Math.Max(right, PrintedRange.Overflow(source.Content, range.Top, bottom, right));

        var far = first.Where(f => f.Key.X > endX || f.Key.Y > endY).OrderBy(f => f.Value.Cause == EmptyCause.Spaces).ThenBy(f => f.Key.Y).ThenBy(f => f.Key.X).Select(f => f.Value).FirstOrDefault();
        var fix = plan.Setup with { Areas = [new CellRange(range.Top, range.Left, bottom, right)] };
        found.Add(new PrintFinding(PrintProblem.EmptyPages, fix)
        {
            Count = empty, Cause = far.Cause == EmptyCause.None ? EmptyCause.Format : far.Cause, Name = far.Name, FixedPages = With(plan, source, fix).PageCount,
            Cells = far.Cause == EmptyCause.None ? new CellRange(endY < down - 1 ? lastRow + 1 : range.Top, endX < across - 1 ? lastColumn + 1 : range.Left, range.Bottom, range.Right) : far.Cells,
        });

        bool HasFormat(int style) => !sheet.Workbook.Styles[style].Border.IsNone || !sheet.Workbook.Styles[style].Fill.IsNone;

        bool AnyFormat(CellRange r)
        {
            for (var row = store.NextRow(r.Top); row >= 0 && row <= r.Bottom; row = store.NextRow(row + 1))
                foreach (var c in store.Row(row))
                    if (c.Column >= r.Left && c.Column <= r.Right && HasFormat(c.Style)) return true;
            return false;
        }

        bool IsBlankText(in Cell c)
        {
            if (c.Extra != 0) return string.IsNullOrWhiteSpace(sheet.TextOf(c));
            var id = (int)c.Number;
            if (!blanks.TryGetValue(id, out var blank)) blanks[id] = blank = string.IsNullOrWhiteSpace(sheet.TextOf(c));
            return blank;
        }
    }

    // ───────────── letters too small ─────────────

    private static void Small(PrintPlan plan, PrintSource source, List<PrintFinding> found)
    {
        var size = SizeAt(source, plan);
        if (size >= SmallestText || plan.Percent >= 100) return;
        var page = plan.Setup.Page;
        var fixes = new List<PrintSetup>();
        if (page.FitToPage && !plan.Landscape) fixes.Add(plan.Setup with { Page = page with { Landscape = true } });
        if (page is { FitToPage: true, FitHeight: > 0 }) fixes.Add(plan.Setup.FitWidth());
        if (page is { FitToPage: true } && !plan.Landscape) fixes.Add((plan.Setup with { Page = page with { Landscape = true } }).FitWidth());
        fixes.Add(plan.Setup.Scaled((int)Math.Ceiling(100 * SmallestText / source.Content.NormalFont.Size)));
        PrintPlan? best = null;
        foreach (var fix in fixes)
        {
            var p = With(plan, source, fix);
            // good enough, or clearly better than what there is so far
            if (best is not null && SizeAt(source, p) < SizeAt(source, best) * 1.15) continue;
            if (SizeAt(source, p) < size * 1.15) continue;
            best = p;
            // turning the pages is the least anyone has to get used to: taken as soon as the letters can be read
            if (SizeAt(source, p) >= (p.Landscape && !plan.Landscape ? 5.5 : SmallestText)) break;
        }
        if (best is not null) found.Add(new PrintFinding(PrintProblem.SmallText, best.Setup) { Size = size, FixedSize = SizeAt(source, best), Turns = best.Landscape && !plan.Landscape, FixedPages = best.PageCount });
    }

    // ───────────── print area and data ─────────────

    private static void Cut(PrintPlan plan, PrintSource source, List<PrintFinding> found)
    {
        if (plan.Only is not null) return;
        for (var i = 0; i < plan.Setup.Areas.Count; i++)
        {
            var area = PrintedRange.Clipped(source, plan.Setup.Areas[i]);
            foreach (var t in source.Sheet.Tables)
            {
                if (!t.Range.Intersects(area) || area.Union(t.Range) == area) continue;
                Add(area.Union(t.Range), t.Range, t.Name);
                return;
            }
            // rows added below or columns added beside the area since it was set
            int row = area.Bottom + 1, filled = -1;
            while (filled < 0 && --row >= area.Top)
                foreach (var c in source.Sheet.Store.Row(row))
                    if (c.Kind != CellKind.Blank && c.Column >= area.Left && c.Column <= area.Right)
                    {
                        filled = c.Column;
                        break;
                    }
            if (filled < 0) continue;
            var block = source.Content.Region(row, filled);
            if (area.Union(block) == area || block.Top < area.Top || block.Left < area.Left) continue;
            Add(area.Union(block), block.Bottom > area.Bottom ? new CellRange(area.Bottom + 1, block.Left, block.Bottom, block.Right) : new CellRange(block.Top, area.Right + 1, block.Bottom, block.Right), null);
            return;

            void Add(CellRange whole, CellRange cells, string? name)
            {
                var fix = plan.Setup with { Areas = plan.Setup.Areas.SetAt(i, whole) };
                found.Add(new PrintFinding(PrintProblem.AreaCutsData, fix) { Cells = cells, Name = name, FixedPages = With(plan, source, fix).PageCount });
            }
        }
    }

    // ───────────── header on every page ─────────────

    private static void Header(PrintPlan plan, PrintSource source, List<PrintFinding> found)
    {
        if (plan.Setup.TitleRows is not null) return;
        foreach (var area in plan.Areas)
        {
            if (area.Rows.Count < 2 || HeaderOf(source.Sheet, area.Range) is not { } h) continue;
            var pages = area.Rows.Count(p => p.First <= h.Data.Bottom && p.Last >= h.Data.Top);
            if (pages < 2) continue;
            var fix = plan.Setup with { TitleRows = h.Rows };
            found.Add(new PrintFinding(PrintProblem.HeaderNotRepeated, fix) { Items = h.Rows, Name = h.Table, Count = pages, FixedPages = With(plan, source, fix).PageCount });
            return;
        }
    }

    /// <summary>The header rows of a range: of a table, of filtered data, frozen on the screen, or by their looks; with the data they belong to.</summary>
    internal static (Band Rows, string? Table, CellRange Data)? HeaderOf(Worksheet sheet, CellRange range)
    {
        (Band, string?, CellRange)? best = null;
        foreach (var t in sheet.Tables)
            if (t.HasHeader && t.Range.Intersects(range) && (best is null || t.Range.Rows > best.Value.Item3.Rows)) best = (new Band(t.Range.Top, t.Range.Top), t.Name, t.Range);
        if (best is not null) return best;
        if (sheet.Filter is { } f && f.Range.Intersects(range)) return (new Band(f.Range.Top, f.Range.Top), null, f.Range);
        // rows frozen on the screen are what the user wants to see all the time
        if (sheet.View.Pane is { State: PaneState.Frozen, FrozenRows: > 0 and <= 5 } pane) return (new Band(sheet.View.TopLeft.Row, sheet.View.TopLeft.Row + pane.FrozenRows - 1), null, range);
        return LooksLikeHeader(sheet, range) is >= 0 and var row ? (new Band(row, row), null, range) : null;
    }

    /// <summary>A first row of texts, bold or over numbers; -1 = there is none.</summary>
    private static int LooksLikeHeader(Worksheet sheet, CellRange range)
    {
        var first = sheet.Store.NextRow(range.Top);
        if (first < 0 || first > range.Bottom) return -1;
        int texts = 0, bold = 0, numbersBelow = 0;
        foreach (var c in sheet.Store.Row(first))
        {
            if (c.Kind == CellKind.Blank || c.Column < range.Left || c.Column > range.Right) continue;
            if (c.Kind != CellKind.Text) return -1;
            texts++;
            if (sheet.Workbook.Styles[c.Style].Font.Bold) bold++;
            if (sheet.Store.TryGet(first + 1, c.Column, out var below) && below.Kind == CellKind.Number) numbersBelow++;
        }
        return texts >= 2 && (bold == texts || numbersBelow > 0) ? first : -1;
    }

    // ───────────── hidden rows and columns ─────────────

    private static void Hidden(PrintPlan plan, PrintSource source, List<PrintFinding> found)
    {
        if (plan.Setup.ShowsHidden) return;
        int rows = 0, columns = 0;
        foreach (var a in plan.Areas)
        {
            var (r, c) = source.HiddenIn(a.Range);
            rows += r;
            columns += c;
        }
        if (rows + columns == 0) return;
        var fix = plan.Setup with { ShowsHidden = true };
        found.Add(new PrintFinding(PrintProblem.HiddenLeftOut, fix) { Count = rows, Columns = columns, FixedPages = With(plan, source, fix).PageCount });
    }
}
