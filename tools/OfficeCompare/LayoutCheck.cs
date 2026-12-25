using System.Windows;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;

namespace OfficeCompare;

/// <summary>
/// What must hold for every layout, whatever the document: no text lost or shown twice, every caret place found again by a click on
/// it, the arrow keys get through the text and stop, two ways to the same document give the same pages. Used by the tool on whole
/// folders and by the tests.
/// </summary>
public static class LayoutCheck
{
    /// <summary>All problems found, empty = fine.</summary>
    public static List<string> Problems(DocumentLayout layout)
    {
        var bad = new List<string>();
        Text(layout, bad);
        Notes(layout, bad);
        Carets(layout, bad);
        Arrows(layout, bad);
        return bad;
    }

    // ───────────── text ─────────────

    /// <summary>The lines of every paragraph follow each other without gaps from its first to its last character.</summary>
    private static void Text(DocumentLayout layout, List<string> bad)
    {
        var at = new Dictionary<BlockPath, int>();
        var done = new HashSet<BlockPath>();
        foreach (var page in layout.Pages)
            foreach (var p in page.Paragraphs)
            {
                if (p.Story.Kind != StoryKind.Body || p.Repeated) continue;
                foreach (var l in p.Lines)
                {
                    var expected = at.GetValueOrDefault(p.Path);
                    if (l.Start != expected) bad.Add($"page {page.Index + 1}: paragraph {p.Path} goes on at {l.Start} instead of {expected}: {Short(p)}");
                    if (done.Contains(p.Path)) bad.Add($"page {page.Index + 1}: paragraph {p.Path} shown again: {Short(p)}");
                    at[p.Path] = l.End;
                    if (l.IsLast) done.Add(p.Path);
                }
            }
        var blocks = layout.Document.Body.Blocks;
        for (var i = 0; i < blocks.Length; i++) Shown(blocks[i], BlockPath.Of(i));

        void Shown(Block b, BlockPath path)
        {
            if (b is Paragraph p)
            {
                if (!done.Contains(path)) bad.Add($"paragraph {path} is not shown to its end ({at.GetValueOrDefault(path)} of {p.Text.Length}): {p}");
            }
            else if (b is Table t)
                for (var r = 0; r < t.Rows.Length; r++)
                {
                    if (t.Rows[r].Props.Extra?.Contains("<w:del ", StringComparison.Ordinal) == true) continue;
                    for (var c = 0; c < t.Rows[r].Cells.Length; c++)
                        if (t.Rows[r].Cells[c].Props.Merge != VerticalMerge.Continue)
                            for (var k = 0; k < t.Rows[r].Cells[c].Blocks.Length; k++) Shown(t.Rows[r].Cells[c].Blocks[k], path.InCell(r, c, k));
                }
        }
    }

    /// <summary>Notes stand under the text of their page, in their order, and never on it.</summary>
    private static void Notes(DocumentLayout layout, List<string> bad)
    {
        foreach (var page in layout.Pages)
        {
            var notes = page.Lines.Where(l => l.Paragraph.Story.Kind == StoryKind.Footnote).ToList();
            foreach (var n in notes)
            {
                if (n.Bottom > page.Body.Bottom + 0.5) bad.Add($"page {page.Index + 1}: note {n.Paragraph.Story.Key} ends at {n.Bottom:0.0}, the page at {page.Body.Bottom:0.0}");
                if (page.Lines.FirstOrDefault(l => l.Paragraph is { Story.Kind: StoryKind.Body, Collapsed: false } && l.Top < n.Bottom - 0.5 && l.Bottom - (l.Height - l.Line.Needed) > n.Top + 0.5 && l.Left < n.Right && l.Right > n.Left) is { } on)
                    bad.Add($"page {page.Index + 1}: note {n.Paragraph.Story.Key} at {n.Top:0.0} stands on text at {on.Top:0.0}: {on}");
            }
        }
    }

    private static string Short(ParagraphBox p) => p.Paragraph.ToString();

    // ───────────── caret and clicks ─────────────

    private static void Carets(DocumentLayout layout, List<string> bad)
    {
        foreach (var page in layout.Pages)
            foreach (var l in page.Lines)
            {
                var p = l.Paragraph;
                if (p.Repeated || p.Collapsed || p.Story.Kind == StoryKind.TextBox || l.Height <= 0.01 || !l.HoldsCaret) continue;
                if (p.Cell is { } inside && p.Map is null && l.Top + l.Height / 2 > inside.Bounds.Bottom) continue; // cut off by an exact row height
                var scope = p.Story.Kind is StoryKind.Header or StoryKind.Footer ? HitScope.HeaderFooter : HitScope.Body;
                var step = Math.Max(1, (l.CaretEnd - l.Start) / 12);
                for (var o = l.Start; o <= l.CaretEnd; o += step)
                {
                    var end = o == l.End && !l.IsLast;
                    var at = p.At(o);
                    if (layout.CaretAt(at, end, page.Index) is not { } c)
                    {
                        bad.Add($"page {page.Index + 1}: no caret for {at}");
                        continue;
                    }
                    if (c.Page != page.Index || !ReferenceEquals(c.Line, l) && !Stacked(page, l))
                    {
                        bad.Add($"page {page.Index + 1}: caret for {at} is on page {c.Page + 1}, line {c.Line.Start}…{c.Line.End} instead of {l.Start}…{l.End}");
                        continue;
                    }
                    if (!double.IsFinite(c.Bounds.X) || !double.IsFinite(c.Bounds.Y) || c.Bounds.Height <= 0) bad.Add($"page {page.Index + 1}: caret for {at} at {c.Bounds}");
                    if (Stacked(page, l)) continue;
                    var click = Turned(p, new Point(c.Bounds.X + 0.01, l.Top + l.Height / 2));
                    var hit = layout.HitTest(page.Index, click, scope);
                    if (hit.Kind is HitKind.Float or HitKind.Object || hit.Position.Story.Kind == StoryKind.TextBox) continue;
                    if (hit.Position != at && layout.CaretAt(hit.Position, hit.LineEnd, page.Index) is var other && !(other is { } q && Math.Abs(q.Bounds.X - c.Bounds.X) < 0.75 && q.Line.Top < l.Bottom && q.Line.Bottom > l.Top))
                        bad.Add($"page {page.Index + 1}: click on {at} ({click.X:0.0}, {click.Y:0.0}) gives {hit.Position} in ({hit.Line!.Left:0.0}, {hit.Line.Top:0.0}) - ({hit.Line.Right:0.0}, {hit.Line.Bottom:0.0}): {l}");
                }
                var covered = layout.Cover(p.At(l.Start), p.At(l.CaretEnd), page.Index, page.Index).Where(r => ReferenceEquals(r.Line, l)).Sum(r => r.Bounds.Width);
                if (l.CaretEnd > l.Start && l.Line.Runs is null && Math.Abs(covered - (l.XOf(l.CaretEnd) - l.XOf(l.Start))) > 0.1 && !(l.IsLast && l.CaretEnd == l.End))
                    bad.Add($"page {page.Index + 1}: selecting line {p.At(l.Start)} covers {covered:0.0} instead of {l.XOf(l.CaretEnd) - l.XOf(l.Start):0.0}");
            }
    }

    /// <summary>Another line of text stands over this one (frames, text pushed by exact heights): a click cannot tell them apart.</summary>
    private static bool Stacked(PageLayout page, LineBox line)
    {
        double y = line.Top + line.Height / 2;
        foreach (var l in page.Lines)
            if (!ReferenceEquals(l, line) && !l.Paragraph.Collapsed && l.Top < y && l.Bottom > y && l.Paragraph.ColumnLeft < line.Paragraph.ColumnLeft + line.Paragraph.ColumnWidth && l.Paragraph.ColumnLeft + l.Paragraph.ColumnWidth > line.Paragraph.ColumnLeft
                && l.Paragraph.Cell == line.Paragraph.Cell && !(l.Left >= line.Right || l.Right <= line.Left)) return true;
        return false;
    }

    private static Point Turned(ParagraphBox p, Point at)
    {
        return p.Map is { } m ? m.Transform(at) : at;
    }

    // ───────────── arrow keys ─────────────

    private static void Arrows(DocumentLayout layout, List<string> bad)
    {
        if (!layout.Pages.Any(p => p.Lines.Any(l => l.Paragraph.Story.Kind == StoryKind.Body))) return;
        var lines = layout.Pages.Sum(p => p.Lines.Count(l => l.Paragraph.Story.Kind == StoryKind.Body));
        foreach (var down in new[] { true, false })
        {
            var from = down ? layout.Pages.SelectMany(p => p.Lines).First(l => l.Paragraph is { Story.Kind: StoryKind.Body, Repeated: false }) : layout.Pages.SelectMany(p => p.Lines).Last(l => l.Paragraph is { Story.Kind: StoryKind.Body, Repeated: false });
            var at = from.Paragraph.At(from.Start);
            var page = down ? 0 : layout.Pages.Count - 1;
            double? x = null;
            var end = false;
            var seen = new HashSet<(DocPosition, bool)>();
            var steps = 0;
            while (layout.Vertical(at, down, ref x, end, page) is { } next)
            {
                if (!seen.Add((next.Position, next.LineEnd)) || ++steps > lines + 5)
                {
                    bad.Add($"arrow {(down ? "down" : "up")} goes in a circle at {next.Position} on page {next.Page + 1}");
                    break;
                }
                (at, end, page) = (next.Position, next.LineEnd, next.Page);
            }
            var last = down ? layout.Pages.Count - 1 : 0;
            while (last > 0 && last < layout.Pages.Count && !layout.Pages[last].Lines.Any(l => l.Paragraph.Story.Kind == StoryKind.Body)) last += down ? -1 : 1;
            if (page != last) bad.Add($"arrow {(down ? "down" : "up")} stops on page {page + 1} at {at}");
        }
    }

    // ───────────── two layouts ─────────────

    /// <summary>The first difference between two layouts of the same document, null = the same pages.</summary>
    public static string? Difference(DocumentLayout a, DocumentLayout b)
    {
        if (a.Pages.Count != b.Pages.Count) return $"{a.Pages.Count} and {b.Pages.Count} pages";
        for (var i = 0; i < a.Pages.Count; i++)
        {
            PageLayout p = a.Pages[i], q = b.Pages[i];
            if (p.Index != q.Index || p.NumberText != q.NumberText || p.FirstBlock != q.FirstBlock || p.EndBlock != q.EndBlock) return $"page {i + 1}: {p.NumberText} with {p.FirstBlock}…{p.EndBlock} and {q.NumberText} with {q.FirstBlock}…{q.EndBlock}";
            if (p.Lines.Count != q.Lines.Count) return $"page {i + 1}: {p.Lines.Count} and {q.Lines.Count} lines";
            for (var k = 0; k < p.Lines.Count; k++)
            {
                LineBox l = p.Lines[k], m = q.Lines[k];
                if (l.Paragraph.Story != m.Paragraph.Story || l.Paragraph.Path != m.Paragraph.Path || l.Start != m.Start || l.End != m.End || l.Paragraph.Label != m.Paragraph.Label || !ReferenceEquals(l.Paragraph.Paragraph, m.Paragraph.Paragraph)
                    || Math.Abs(l.Top - m.Top) > 0.001 || Math.Abs(l.Left - m.Left) > 0.001 || Math.Abs(l.Right - m.Right) > 0.001)
                    return $"page {i + 1}: line {l.Paragraph.Path}:{l.Start}…{l.End} at {l.Left:0.00}, {l.Top:0.00} \"{l.Paragraph.Label}\" and {m.Paragraph.Path}:{m.Start}…{m.End} at {m.Left:0.00}, {m.Top:0.00} \"{m.Paragraph.Label}\"";
                if ((l.Paragraph.Cell is null) != (m.Paragraph.Cell is null) || l.Paragraph.Cell is { } c && m.Paragraph.Cell is { } d && (c.Path != d.Path || c.Bounds != d.Bounds)) return $"page {i + 1}: cells of {l.Paragraph.Path}";
            }
            if (p.Tables.Count != q.Tables.Count || p.Floats.Count != q.Floats.Count) return $"page {i + 1}: tables or drawings";
            for (var k = 0; k < p.Tables.Count; k++)
                if (p.Tables[k].Path != q.Tables[k].Path || !p.Tables[k].Bounds.Equals(q.Tables[k].Bounds)) return $"page {i + 1}: table {p.Tables[k].Path}";
            for (var k = 0; k < p.Floats.Count; k++)
                if (p.Floats[k].Anchor != q.Floats[k].Anchor || !p.Floats[k].Bounds.Equals(q.Floats[k].Bounds)) return $"page {i + 1}: drawing at {p.Floats[k].Anchor}";
        }
        return null;
    }
}
