using System.Text;
using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;

namespace BetterNotepad.Office.Tests.Pivots;

/// <summary>
/// Reports made by Excel against ours: from the same definition and the same data every line and every cell has to come out the same. The
/// files are saved by Excel after each of many changes; without their folder (BN_PIVOTS) nothing is compared.
/// </summary>
public class ExcelTruthTests
{
    public static string? Folder { get; } = Find();

    private static string? Find()
    {
        if (Environment.GetEnvironmentVariable("BN_PIVOTS") is { Length: > 0 } set) return Directory.Exists(set) ? set : null;
        for (var d = new DirectoryInfo(AppContext.BaseDirectory); d is not null; d = d.Parent)
            if (Path.Combine(d.FullName, @"artifacts\handoff\ref\pivot-core\out") is var f && Directory.Exists(f)) return f;
        return null;
    }

    [ExcelFact]
    public void Reports_come_out_as_in_Excel() => ExcelFiles.Compare("compute", Compare);

    internal static string Output => Directory.CreateDirectory(Path.Combine(Path.GetDirectoryName(Sheet.SheetCorpus.Output("x"))!, "..", "pivots")).FullName;

    internal static List<string> Compare(string file, ref int cells)
    {
        var findings = new List<string>();
        using var w = Sheet.SheetCorpus.Open(file);
        foreach (var s in w.Sheets) s.EnsureLoaded();
        var saved = File.GetLastWriteTime(file).Date;
        foreach (var s in w.Sheets)
            foreach (var p in (IEnumerable<PivotArea>)s.Pivots)
            {
                if (p.State?.Value is not { } state)
                {
                    findings.Add($"{p.Name}: not read");
                    continue;
                }
                if (!state.Table.Cache.HasRecords) continue;
                try
                {
                    var r = PivotEngine.Compute(state.Table, saved);
                    Compare(findings, s, p, state, r, ref cells);
                }
                catch (Exception e)
                {
                    findings.Add($"{p.Name}: {e.GetType().Name} {e.Message} {e.StackTrace?.Split('\n').FirstOrDefault()?.Trim()}");
                }
            }
        return findings;
    }

    internal static void Compare(List<string> findings, Worksheet s, PivotArea p, PivotState state, PivotResult r, ref int cells)
    {
        Lines("row", state.Lines.Rows, r.Lines.Rows);
        Lines("column", state.Lines.Columns, r.Lines.Columns);
        var (x, y) = (state.Lines, r.Lines);
        string Shape(PivotLines l) => $"header {l.HeaderRows} first {l.FirstHeaderRow} labels {l.LabelColumns} pages {l.PageRows}x{l.PageColumns}";
        if (Shape(x) != Shape(y)) findings.Add($"{p.Name}: {Shape(x)}, ours {Shape(y)}");
        var grid = PivotGrid.Of(r);
        var table = p.Range with { Top = p.Range.Top + p.PageRows };
        if (grid.Height != table.Rows || grid.Width != table.Columns) findings.Add($"{p.Name}: {table} is {table.Rows}x{table.Columns}, ours {grid.Height}x{grid.Width}");
        for (var row = 0; row < Math.Min(grid.Height, table.Rows); row++)
            for (var column = 0; column < Math.Min(grid.Width, table.Columns); column++) Cell(table.Top + row, table.Left + column, grid.Cells[row, column], ref cells);
        var merges = grid.Merges.Select(m => new CellRange(m.Top + table.Top, m.Left + table.Left, m.Bottom + table.Top, m.Right + table.Left).ToString()).Order().ToArray();
        var known = ((IEnumerable<CellRange>)s.Merges).Where(table.Intersects).Select(m => m.ToString()).Order().ToArray();
        if (!merges.SequenceEqual(known)) findings.Add($"{p.Name} merges: {string.Join(' ', known.Except(merges))} | ours {string.Join(' ', merges.Except(known))}");
        foreach (var (row, column, cell) in grid.Pages) Cell(p.Range.Top + row, p.Range.Left + column, cell, ref cells);

        void Cell(int row, int column, PivotGridCell c, ref int cells)
        {
            cells++;
            string Excel = Show(s, row, column), ours = Show(c.Value, c.Format ?? "General", c.Alignment, c.Button);
            if (Excel != ours && !Close(s.Value(row, column), c.Value, Excel, ours)) findings.Add($"{p.Name} {new CellRef(row, column)}: {Excel} | ours {ours}");
        }

        void Lines(string what, IReadOnlyList<PivotLine> excel, IReadOnlyList<PivotLine> ours)
        {
            if (excel.Count != ours.Count) findings.Add($"{p.Name}: {excel.Count} {what}s, ours {ours.Count}");
            for (var i = 0; i < Math.Min(excel.Count, ours.Count); i++)
                if (Text(excel[i]) != Text(ours[i]))
                {
                    findings.Add($"{p.Name} {what} {i}: {Text(excel[i])} | ours {Text(ours[i])}");
                    return;
                }
        }

        static string Text(PivotLine l) => $"{(l.Kind == PivotLineKind.Heading ? PivotLineKind.Item : l.Kind)} r{l.Repeats} v{Math.Max(0, l.Value)} {l.Function} [{string.Join(' ', ((IEnumerable<PivotCoordinate>)l.Items).Select(i => $"{i.Field}:{i.Item}"))}]";
    }

    internal static string Show(Worksheet s, int row, int column) => s.Style(row, column) is var style ? Show(s.Value(row, column), style.NumberFormat, style.Alignment, style.PivotButton) : "";

    private static string Show(CellValue v, string format, CellAlignment a, bool button) => $"{(v.Kind == ValueKind.Text ? $"\"{v.Text}\"" : v.Kind == ValueKind.Number ? v.Number.ToString("G12", System.Globalization.CultureInfo.InvariantCulture) : v.ToString())} {{{format}}} {(a.Horizontal == HorizontalAlign.General ? "" : a.Horizontal)}{(a.Indent > 0 ? a.Indent : "")}{(a.Vertical == VerticalAlign.Center ? " middle" : "")}{(button ? " button" : "")}";

    /// <summary>The last digits of sums depend on the order things are added in.</summary>
    internal static bool Close(CellValue a, CellValue b, string x, string y) =>
        a.Kind == ValueKind.Number && b.Kind == ValueKind.Number && x[x.IndexOf('{')..] == y[y.IndexOf('{')..] && Math.Abs(a.Number - b.Number) <= 1e-9 * Math.Max(1, Math.Max(Math.Abs(a.Number), Math.Abs(b.Number)));
}
