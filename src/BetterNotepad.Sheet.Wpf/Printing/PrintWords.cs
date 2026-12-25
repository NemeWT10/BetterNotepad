using System.Globalization;
using BetterNotepad.Office.Wpf.Printing;

namespace BetterNotepad.Sheet.Wpf.Printing;

/// <summary>Says a print plan and its findings in sentences.</summary>
public static class PrintWords
{
    /// <summary>"A1:H48, 3 pages, A4 portrait, scale 56%".</summary>
    public static string Summary(PrintPlan plan, PrintLabels l)
    {
        if (plan.PageCount == 0) return l["nothing"];
        var parts = new List<string>();
        if (plan.Areas[0].Range is var first && plan.Sheet.Kind != SheetKind.Chart) parts.Add(plan.Areas.Count == 1 ? first.ToString() : l.Format("summary.ranges", first, plan.Areas.Count - 1));
        parts.Add(l.Count("pages", plan.PageCount));
        parts.Add(l.Format(plan.Landscape ? "summary.landscape" : "summary.portrait", PaperName(plan.Paper, l)));
        if (plan.Percent != 100) parts.Add(l.Format("summary.scale", plan.Percent));
        if (LeftOut(plan.Setup.SkippedColumns, plan, true) is > 0 and var columns) parts.Add(l.Count("leftout.columns", columns));
        if (LeftOut(plan.Setup.SkippedRows, plan, false) is > 0 and var rows) parts.Add(l.Count("leftout.rows", rows));
        return string.Join(", ", parts);
    }

    private static int LeftOut(Seq<Band> bands, PrintPlan plan, bool column)
    {
        var n = 0;
        foreach (var b in bands)
        {
            var range = plan.Areas.Select(a => column ? (a.Range.Left, a.Range.Right) : (a.Range.Top, a.Range.Bottom)).FirstOrDefault(r => b.First <= r.Item2 && b.Last >= r.Item1, (0, -1));
            n += Math.Max(0, Math.Min(b.Last, range.Item2) - Math.Max(b.First, range.Item1) + 1);
        }
        return n;
    }

    /// <summary>"A4", "Letter", or the measures of a paper without a common name.</summary>
    public static string PaperName(int paper, PrintLabels l)
    {
        if (paper switch { 1 or 2 => "Letter", 3 or 17 => "Tabloid", 5 => "Legal", 7 => "Executive", 8 => "A3", 9 or 10 => "A4", 11 => "A5", 12 => "B4 (JIS)", 13 => "B5 (JIS)", 34 => "B5", 66 => "A2", 70 => "A6", _ => null } is { } name) return name;
        var (w, h) = PaperSize.Of(paper);
        return l.Format("paper.other", (w * 2.54).ToString("0.#", l.Culture), (h * 2.54).ToString("0.#", l.Culture));
    }

    public static string Columns(Band b) => b.Count == 1 ? Column(b.First) : $"{Column(b.First)}–{Column(b.Last)}";

    public static string Rows(Band b) => b.Count == 1 ? (b.First + 1).ToString(CultureInfo.InvariantCulture) : $"{b.First + 1}–{b.Last + 1}";

    public static string Column(int index) => new CellRef(0, index).ToString()[..^1];

    /// <summary>A finding as a remark: what is the matter, why, and the name of its button.</summary>
    /// <param name="use">Takes the settings of the fix.</param>
    public static PrintNote Note(PrintFinding f, PrintLabels l, Action<PrintSetup> use)
    {
        string pages = l.Count("pages", f.FixedPages), title, button;
        string? why;
        switch (f.Problem)
        {
            case PrintProblem.LonelyColumns:
                title = l.Format(f.Items.Count == 1 ? "lonely.column" : "lonely.columns", Columns(f.Items));
                (why, button) = (l.Format("lonely.why", pages, l.Points(f.FixedSize)), l["lonely.fix"]);
                break;
            case PrintProblem.TextRunsOver:
                (title, why, button) = (l["lonely.text"], l["lonely.text.why"], l["lonely.fix"]);
                break;
            case PrintProblem.LonelyRows:
                title = f.Items.Count == 1 ? l["lonely.row"] : l.Format(f.Items.Count % 10 is >= 2 and <= 4 && f.Items.Count % 100 is < 12 or > 14 ? "lonely.rows.2" : "lonely.rows.5", f.Items.Count);
                (why, button) = (l.Format("lonely.rows.why", pages), l["lonely.rows.fix"]);
                break;
            case PrintProblem.EmptyPages:
                title = l.Count("empty", f.Count);
                why = f.Cause switch
                {
                    EmptyCause.Value => l.Format("empty.value", f.Cells!.Value),
                    EmptyCause.Spaces => l.Format("empty.spaces", f.Cells!.Value),
                    EmptyCause.Drawing => string.IsNullOrWhiteSpace(f.Name) ? l["empty.drawing.plain"] : l.Format("empty.drawing", f.Name),
                    _ => l.Format("empty.format", f.Cells!.Value),
                };
                button = l["empty.fix"];
                break;
            case PrintProblem.SmallText:
                title = l.Format("small", l.Points(f.Size));
                (why, button) = f.Turns ? (l.Format("small.turn", l.Points(f.FixedSize), pages), l["small.turn.fix"]) : (l.Format("small.spread", l.Points(f.FixedSize), pages) + " " + l["small.columns"], l["small.spread.fix"]);
                break;
            case PrintProblem.HeaderNotRepeated:
                title = f.Name is null ? l["header"] : l.Format("header.table", f.Name);
                (why, button) = (l.Format("header.why", l.Count("pages", f.Count)), l["header.fix"]);
                break;
            case PrintProblem.AreaCutsData:
                title = f.Name is null ? l["cut.data"] : l.Format("cut.table", f.Name);
                (why, button) = (l.Format("cut.why", f.Cells!.Value), l["cut.fix"]);
                break;
            default:
                var hidden = f.Count == 0 ? l.Count("columns", f.Columns) : f.Columns == 0 ? l.Count("rows", f.Count) : l.Format("and", l.Count("rows", f.Count), l.Count("columns", f.Columns));
                (title, why, button) = (l["hidden.title"], l.Format("hidden.why", hidden), l["hidden.fix"]);
                break;
        }
        return new PrintNote(title, why, button, () => use(f.Fix)) { Quiet = f.Problem == PrintProblem.HiddenLeftOut || f is { Problem: PrintProblem.AreaCutsData, Name: null } }; // an area may well be meant to be smaller
    }
}
