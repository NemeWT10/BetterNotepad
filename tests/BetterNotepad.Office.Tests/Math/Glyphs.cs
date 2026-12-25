using System.Globalization;
using System.Text;
using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Wpf.Equations;

namespace BetterNotepad.Office.Tests.Equations;

/// <summary>Every glyph and bar of a laid out equation with its place, for comparing with other renderings.</summary>
internal static class Glyphs
{
    public static IEnumerable<(string Kind, ushort Glyph, double Size, double X, double Y, double W, double H)> Of(MathPiece piece)
    {
        foreach (var (row, x, y) in piece.Lines)
            foreach (var g in Walk(row, x, piece.Baseline + y)) yield return g;
    }

    private static IEnumerable<(string, ushort, double, double, double, double, double)> Walk(LayoutBox box, double x, double y)
    {
        switch (box)
        {
            case GlyphBox g: yield return ("g", g.Glyph, g.Size, x, y, g.Width, g.Height); break;
            case RuleBox r: yield return ("r", 0, 0, x, y - r.Ascent, r.Width, r.Ascent); break;
            case GroupBox g:
                foreach (var (b, bx, by) in g.Items)
                    foreach (var i in Walk(b, x + bx, y - by)) yield return i;
                break;
            case RowBox r:
                foreach (var a in r.Atoms)
                    foreach (var i in Walk(a.Box, x + a.X, y + r.LineY(a.Line))) yield return i;
                break;
        }
    }

    public static string Json(string name, MathPiece piece)
    {
        var sb = new StringBuilder();
        string N(double v) => v.ToString("0.###", CultureInfo.InvariantCulture);
        sb.Append("{\"name\":").Append(System.Text.Json.JsonSerializer.Serialize(name)).Append($",\"w\":{N(piece.ContentWidth)},\"left\":{N(piece.ContentLeft)},\"h\":{N(piece.Height)},\"base\":{N(piece.Baseline)},\"last\":{N(piece.Baseline + piece.Lines[^1].Y + piece.Lines[^1].Row.Lines.LastOrDefault().Y)},\"parts\":[");
        sb.AppendJoin(',', Of(piece).Select(p => $"[\"{p.Kind}\",{p.Glyph},{N(p.Size)},{N(p.X)},{N(p.Y)},{N(p.W)},{N(p.H)}]"));
        sb.Append("],\"d\":[").AppendJoin(',', Structures(piece).Where(s => s.Node is MathDelimiter or MathRadical).Select(s =>
        {
            var parts = s.Slots.Where(x => x.Row is not null && !(s.Node is MathRadical && ReferenceEquals(x.Row, s.Slots[0].Row))).Select(x => x.Row!).ToList();
            return $"[\"{s.Node.GetType().Name}\",{N(parts.Max(r => r.Ascent))},{N(parts.Max(r => r.Descent))},{N(parts[0].Atoms.FirstOrDefault()?.Box is GlyphBox g ? g.Size : 24)}]";
        }));
        return sb.Append("]}").ToString();
    }

    private static IEnumerable<StructureBox> Structures(MathPiece piece)
    {
        var all = new List<StructureBox>();
        void Walk(LayoutBox b)
        {
            if (b is StructureBox s) all.Add(s);
            if (b is GroupBox g) g.Items.ForEach(i => Walk(i.Box));
            if (b is RowBox r) r.Atoms.ForEach(a => Walk(a.Box));
        }
        foreach (var (row, _, _) in piece.Lines) Walk(row);
        return all;
    }
}
