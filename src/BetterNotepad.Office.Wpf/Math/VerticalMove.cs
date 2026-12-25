using BetterNotepad.Office.Equations;

namespace BetterNotepad.Office.Wpf.Equations;

/// <summary>Up and down in an equation: from the denominator to the numerator, into a script, to the next line — by where things are drawn.</summary>
internal static class VerticalMove
{
    /// <param name="piece">The laid out equation.</param>
    /// <param name="start">Where the caret is.</param>
    /// <param name="step">−1 up, 1 down.</param>
    /// <param name="x">The x the caret keeps.</param>
    /// <returns>The new place, null when the caret leaves the equation.</returns>
    public static MathPlace? From(MathPiece piece, MathPlace start, int step, double x)
    {
        // next to a structure: into its script or limit on that side
        if (piece.Find(start) is var (row, rx, ry))
        {
            foreach (var at in new[] { start.Offset - 1, start.Offset })
            {
                if (at < 0 || row.AtomAt(at) is not { Box: StructureBox { Node: MathScript or MathNary or MathLimit } s } atom) continue;
                if (at == start.Offset - 1 && Math.Abs(rx + atom.End - x) > 2 || at == start.Offset && Math.Abs(rx + atom.X - x) > 2) continue;
                if (Slot(piece, s, start with { Offset = atom.Start }, -1, ry, step, x) is { } script) return script;
            }
        }
        for (var p = start; !p.Steps.IsEmpty; p = p.Out())
        {
            var outer = p.Out();
            if (piece.Find(outer) is not var (box, _, oy) || box.AtomAt(outer.Offset)?.Box is not StructureBox s) return null;
            var current = p.Steps[^1].Slot;
            if (Slot(piece, s, outer, current, piece.Find(p)!.Value.Y, step, x) is { } next) return next;
        }
        // lines of a broken equation, then the next equation
        var (line, lx, _) = piece.Lines[start.Line];
        var o = start.Steps.IsEmpty ? start.Offset : start.Steps[0].Offset;
        var own = line.StopLines[Math.Min(o, line.StopLines.Length - 1)] + step;
        if (own >= 0 && own < line.Lines.Count) return new MathPlace(start.Line, [], Nearest(line, own, x - lx));
        var next2 = start.Line + step;
        if (next2 < 0 || next2 >= piece.Lines.Count) return null;
        var (other, ox, _) = piece.Lines[next2];
        return new MathPlace(next2, [], Nearest(other, step > 0 ? 0 : other.Lines.Count - 1, x - ox));
    }

    /// <summary>The slot of a structure that is next above or below a height, nearest to x.</summary>
    private static MathPlace? Slot(MathPiece piece, StructureBox s, MathPlace place, int current, double y, int step, double x)
    {
        MathPlace? best = null;
        var distance = double.MaxValue;
        for (var i = 0; i < s.Slots.Length; i++)
        {
            if (i == current || s.Slots[i].Row is null) continue;
            var inner = place.Into(place.Offset, i);
            if (piece.Find(inner) is not var (row, rx, ry)) continue;
            var dy = (ry - y) * step;
            if (dy < 1) continue;
            var dx = Math.Max(0, Math.Max(rx - x, x - rx - row.Width));
            if (dy + dx * 2 >= distance) continue;
            distance = dy + dx * 2;
            best = piece.Nearest(inner, x);
        }
        return best;
    }

    private static int Nearest(RowBox row, int line, double x)
    {
        int best = -1;
        for (var i = 0; i < row.Stops.Length; i++)
        {
            if (row.StopLines[Math.Min(i, row.StopLines.Length - 1)] != line || row.AtomAt(i) is { } a && a.Start != i) continue;
            if (best < 0 || Math.Abs(row.Stops[i] - x) < Math.Abs(row.Stops[best] - x)) best = i;
        }
        return Math.Max(0, best);
    }
}
