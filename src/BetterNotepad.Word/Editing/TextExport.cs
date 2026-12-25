using System.Text;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

/// <summary>Blocks as plain text for the clipboard: lines end with CR LF, cells are divided by tabs, list numbers are written out, text of boxes follows the paragraph they hang on.</summary>
internal static class TextExport
{
    public static string Of(IReadOnlyList<Block> blocks, bool endsInside, IReadOnlyDictionary<Block, string> labels, WordDocument d)
    {
        var sb = new StringBuilder();
        foreach (var b in blocks)
            switch (b)
            {
                case Paragraph p:
                    if (labels.TryGetValue(p, out var label) && label.Length > 0) sb.Append(label).Append('\t');
                    Text(sb, p.Text);
                    sb.Append("\r\n");
                    foreach (var o in p.Objects)
                        if (o.Object is DrawingObject g)
                            for (var i = 0; i < g.Boxes.Length; i++)
                                if (g.HasText(i)) sb.Append(Of(g.Boxes[i].Blocks, false, LabelsOf(d, g.Boxes[i].Blocks), d));
                    break;
                case Table t:
                    foreach (var r in t.Rows)
                    {
                        for (var c = 0; c < r.Cells.Length; c++)
                        {
                            if (c > 0) sb.Append('\t');
                            // a cell is one line, or the columns would not match
                            var inside = Of(r.Cells[c].Blocks, true, labels, d);
                            sb.Append(inside.Replace("\r\n", " ", StringComparison.Ordinal).Replace('\t', ' '));
                        }
                        sb.Append("\r\n");
                    }
                    break;
            }
        if (endsInside && sb.Length >= 2) sb.Length -= 2;
        return sb.ToString();
    }

    /// <summary>List numbers in the text of a box, which are counted for themselves.</summary>
    internal static Dictionary<Block, string> LabelsOf(WordDocument d, IReadOnlyList<Block> blocks)
    {
        var known = new Dictionary<Block, string>(ReferenceEqualityComparer.Instance);
        var labels = ListLabels.Of(d, BlockTree.Paragraphs(blocks, BlockPath.Root));
        if (labels.Count > 0)
            foreach (var (path, p) in BlockTree.Paragraphs(blocks, BlockPath.Root))
                if (labels.TryGetValue(path, out var l)) known[p] = l;
        return known;
    }

    private static void Text(StringBuilder sb, string text)
    {
        foreach (var c in text)
            switch (c)
            {
                case Paragraph.Object or Paragraph.SoftHyphen: break;
                case Paragraph.LineBreak or Paragraph.PageBreak or Paragraph.ColumnBreak: sb.Append("\r\n"); break;
                case Paragraph.NoBreakHyphen: sb.Append('-'); break;
                case '\uF0B7': sb.Append('•'); break;
                default: sb.Append(c); break;
            }
    }
}
