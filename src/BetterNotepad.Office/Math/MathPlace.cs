using System.Collections.Immutable;

namespace BetterNotepad.Office.Equations;

/// <summary>One step down into an equation: the structure at a place of a row, and which of its slots.</summary>
public readonly record struct MathStep(int Offset, int Slot);

/// <summary>A place in an equation where the caret can stand: the line, the way down through the structures, the place in the innermost row.</summary>
public readonly record struct MathPlace(int Line, ImmutableArray<MathStep> Steps, int Offset) : IComparable<MathPlace>
{
    public static readonly MathPlace Start = new(0, [], 0);

    public MathPlace Into(int offset, int slot, int at = 0) => new(Line, Steps.Add(new MathStep(offset, slot)), at);

    /// <summary>The place in front of the structure this one is in.</summary>
    public MathPlace Out() => Steps.IsEmpty ? this : new MathPlace(Line, Steps.RemoveAt(Steps.Length - 1), Steps[^1].Offset);

    public bool SameRow(MathPlace other) => Line == other.Line && Steps.AsSpan().SequenceEqual(other.Steps.AsSpan());

    public bool Equals(MathPlace other) => Offset == other.Offset && SameRow(other);

    public override int GetHashCode()
    {
        var h = new HashCode();
        h.Add(Line);
        h.Add(Offset);
        foreach (var s in Steps) h.Add(s);
        return h.ToHashCode();
    }

    /// <summary>Reading order; a place in front of a structure comes before the ones inside it.</summary>
    public int CompareTo(MathPlace other)
    {
        if (Line != other.Line) return Line.CompareTo(other.Line);
        for (var i = 0; ; i++)
        {
            int a = i < Steps.Length ? Steps[i].Offset : Offset, b = i < other.Steps.Length ? other.Steps[i].Offset : other.Offset;
            if (a != b) return a.CompareTo(b);
            bool inA = i < Steps.Length, inB = i < other.Steps.Length;
            if (!inA || !inB) return inA.CompareTo(inB);
            if (Steps[i].Slot != other.Steps[i].Slot) return Steps[i].Slot.CompareTo(other.Steps[i].Slot);
        }
    }

    public override string ToString() => $"{Line}:{string.Concat(Steps.Select(s => $"{s.Offset}/{s.Slot}."))}{Offset}";
}

/// <summary>Finding and replacing rows of an equation by place.</summary>
public static class MathNavigation
{
    /// <summary>The row a place is in; null when the way there does not exist (any more).</summary>
    public static MathRow? RowAt(this MathEquation e, MathPlace place)
    {
        if (place.Line < 0 || place.Line >= e.Lines.Length) return null;
        var row = e.Lines[place.Line];
        foreach (var step in place.Steps)
        {
            if (row.StructureAt(step.Offset) is not { } s || step.Slot >= s.Slots.Length) return null;
            row = s.Slots[step.Slot];
        }
        return row;
    }

    /// <summary>The structure whose slot a place is in, null at the top level.</summary>
    public static MathStructure? StructureOf(this MathEquation e, MathPlace place) =>
        place.Steps.IsEmpty ? null : e.RowAt(place.Out())?.StructureAt(place.Steps[^1].Offset);

    public static MathEquation WithRow(this MathEquation e, MathPlace place, MathRow row) =>
        e with { Lines = e.Lines.SetItem(place.Line, Set(e.Lines[place.Line], place.Steps.AsSpan(), row)) };

    /// <summary>The structure a place is in replaced by another one.</summary>
    public static MathEquation WithStructure(this MathEquation e, MathPlace place, MathStructure s)
    {
        var outer = place.Out();
        return e.RowAt(outer) is { } row ? e.WithRow(outer, Swap(row, outer.Offset, s)) : e;
    }

    private static MathRow Set(MathRow row, ReadOnlySpan<MathStep> way, MathRow value)
    {
        if (way.Length == 0) return value;
        var s = row.StructureAt(way[0].Offset)!;
        return Swap(row, way[0].Offset, s.WithSlot(way[0].Slot, Set(s.Slots[way[0].Slot], way[1..], value)));
    }

    private static MathRow Swap(MathRow row, int offset, MathNode node)
    {
        var at = 0;
        for (var i = 0; i < row.Items.Length; i++)
        {
            if (at == offset) return row.With(row.Items.SetItem(i, node));
            at += row.Items[i].Length;
        }
        return row;
    }
}
