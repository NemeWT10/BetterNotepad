using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.Layout;

/// <summary>
/// Finds the column widths of a table: fixed ones as written; fitted ones between the longest word and the longest line of every
/// column, all of them shrinking in the same proportion when the table would get wider than the text.
/// </summary>
internal sealed class ColumnFitter(LayoutContext x, FlowFiller filler, Table table, TableProps props, PlanCell[][] cells, int columns, double usable, double room)
{
    public double[] Widths()
    {
        var given = new double?[columns];
        foreach (var row in cells)
            foreach (var c in row)
                if (c.At.Span == 1 && c.At.Column < columns && given[c.At.Column] is null && WidthOf(c.Props.Width) is { } w) given[c.At.Column] = w;
        for (var i = 0; i < columns; i++)
            if (given[i] is null && i < table.Grid.Length && table.Grid[i] > 0 && Spanned(i)) given[i] = table.Grid[i] / 20.0;

        var total = props.Width is { Type: "dxa", Value: > 0 } t ? t.Value / 20.0 : props.Width is { Type: "pct", Value: > 0 } p ? usable * p.Value / 5000.0 : (double?)null;
        return props.FixedLayout == true ? Fixed(given, total) : Fitted(given, total);
    }

    /// <summary>Only cells over several columns say something about this one.</summary>
    private bool Spanned(int column)
    {
        foreach (var row in cells)
            foreach (var c in row)
                if (c.At.Column == column && c.At.Span == 1) return false;
        return true;
    }

    private double? WidthOf(WWidth? w) => w switch { { Type: "dxa", Value: > 0 } d => d.Value / 20.0, { Type: "pct", Value: > 0 } p => usable * p.Value / 5000.0, _ => null };

    private double[] Fixed(double?[] given, double? total)
    {
        var w = new double[columns];
        for (var i = 0; i < columns; i++) w[i] = given[i] ?? (i < table.Grid.Length && table.Grid[i] > 0 ? table.Grid[i] / 20.0 : 0);
        var missing = w.Count(v => v <= 0);
        if (missing > 0)
        {
            var rest = Math.Max(missing * 12.0, (total ?? usable) - w.Sum());
            for (var i = 0; i < columns; i++)
                if (w[i] <= 0) w[i] = rest / missing;
        }
        return w;
    }

    private double[] Fitted(double?[] given, double? total)
    {
        double[] least = new double[columns], most = new double[columns];
        var wide = new List<(PlanCell Cell, double Least, double Most)>();
        foreach (var row in cells)
            foreach (var c in row)
            {
                if (c.Covered) continue;
                var (lo, hi) = Measure(c);
                if (c.At.Span == 1 && c.At.Column < columns)
                {
                    least[c.At.Column] = Math.Max(least[c.At.Column], lo);
                    most[c.At.Column] = Math.Max(most[c.At.Column], hi);
                }
                else wide.Add((c, lo, hi));
            }
        for (var i = 0; i < columns; i++) most[i] = given[i] is { } g ? Math.Max(g, least[i]) : Math.Max(most[i], least[i]);
        // cells over several columns: what they need beyond their columns is shared out
        foreach (var (c, lo, hi) in wide)
        {
            Spread(least, c, lo);
            Spread(most, c, Math.Max(lo, WidthOf(c.Props.Width) ?? hi));
        }
        for (var i = 0; i < columns; i++) most[i] = Math.Max(most[i], least[i]);

        double sumLeast = least.Sum(), sumMost = most.Sum();
        var width = total is { } t ? Math.Max(t, sumLeast) : Math.Min(sumMost, Math.Max(usable, sumLeast));
        if (sumMost <= 0) return Fixed(given, total);
        var w = new double[columns];
        if (sumMost <= width)
            for (var i = 0; i < columns; i++) w[i] = most[i] * width / sumMost;
        else
        {
            var k = sumMost - sumLeast < 1e-9 ? 0 : (width - sumLeast) / (sumMost - sumLeast);
            for (var i = 0; i < columns; i++) w[i] = least[i] + (most[i] - least[i]) * k;
        }
        return w;
    }

    private static void Spread(double[] widths, PlanCell c, double need)
    {
        int from = c.At.Column, to = Math.Min(c.At.EndColumn, widths.Length);
        var have = 0.0;
        for (var i = from; i < to; i++) have += widths[i];
        if (have >= need || to <= from) return;
        for (var i = from; i < to; i++) widths[i] += have > 0 ? (need - have) * widths[i] / have : (need - have) / (to - from);
    }

    /// <summary>The longest unbreakable piece and the longest line of a cell, with its margins.</summary>
    private (double Least, double Most) Measure(PlanCell c)
    {
        double least = 0, most = 0;
        if (c.Props.TextDirection is "btLr" or "tbRl" or "tbRlV")
        {
            // turned text is as wide as its lines are high
            foreach (var b in c.Model.Blocks)
                if (b is Paragraph q) least += LineBreaker.Break(x, TextShaper.Shape(x, q, c.Context), 100000, Grid.None).Sum(l => l.Height);
            return (least + c.MarginLeft + c.MarginRight, least + c.MarginLeft + c.MarginRight);
        }
        foreach (var b in c.Model.Blocks)
        {
            if (b is Paragraph p)
            {
                var t = TextShaper.Shape(x, p, c.Context);
                var (lo, hi) = Extent(t);
                least = Math.Max(least, lo);
                most = Math.Max(most, hi);
            }
            else if (b is Table inner)
            {
                var plan = TablePlan.Of(x, filler, inner, room, c.Context);
                least = Math.Max(least, plan.Width);
                most = Math.Max(most, plan.Width);
            }
        }
        var margins = c.MarginLeft + c.MarginRight;
        // a cell with a width of its own keeps to it and wraps
        if (c.Props.NoWrap == true && c.Props.Width is not { Type: "dxa", Value: > 0 }) least = most;
        return (least + margins, most + margins);
    }

    private (double Least, double Most) Extent(ShapedText t)
    {
        var f = t.Format;
        var lines = LineBreaker.Break(x, t, 100000, Grid.None);
        double most = 0, least = 0, word = 0;
        foreach (var l in lines) most = Math.Max(most, (f.Align is ParaAlign.Left or ParaAlign.Justify ? l.Left : f.IndentStart + (l.First ? f.IndentFirst : 0)) + l.Width + f.IndentEnd);
        t.Broken = null; // that width was only for measuring
        var text = t.Text;
        HyphenRules.Word divided = default;
        for (var i = 0; i < text.Length; i++)
        {
            var ch = text[i];
            // a column gets as narrow as the parts its words may be divided into
            if (t.Hyphens is { } rules && word > 0 && HyphenRules.InWord(t, i) && HyphenRules.InWord(t, i - 1))
            {
                if (i >= divided.End) divided = rules.At(t, i, 0);
                if (divided.BreaksBefore(i))
                {
                    var p = t.Pieces[t.PieceIndexAt(i - 1)];
                    least = Math.Max(least, word + p.Face.Advance(p.Face.GlyphOf('-')) * p.Size * p.Format.Scale);
                    word = 0;
                }
            }
            if (ch is ' ' or '\t' or '\n' or '\f' or '\v')
            {
                word = 0;
                continue;
            }
            word += t.Advances[i];
            least = Math.Max(least, word);
            if (LineBreaker.MayEndAfter(ch)) word = 0;
        }
        return (least + f.IndentStart + Math.Min(0, f.IndentFirst) * (t.Label is null ? 1 : 0) + f.IndentEnd, most);
    }
}
