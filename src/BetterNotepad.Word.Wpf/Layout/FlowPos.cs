namespace BetterNotepad.Word.Wpf.Layout;

/// <summary>
/// A place in a flow of blocks where a page or column may begin: a block, and inside of it the character a line starts with, or
/// the row of a table with how far each of its cells got.
/// </summary>
internal sealed class FlowPos(int block, int offset = 0, int row = 0, FlowPos?[]? cells = null, FlowPos?[]? merged = null) : IEquatable<FlowPos>
{
    public static readonly FlowPos Start = new(0);

    public int Block { get; } = block;
    public int Offset { get; } = offset;
    /// <summary>The row of a table; in a paragraph the segment of an equation the line goes on with.</summary>
    public int Row { get; } = row;
    /// <summary>For a row cut by the page end: where each cell goes on, null = that cell is finished.</summary>
    public FlowPos?[]? Cells { get; } = cells;

    /// <summary>Where the text of cells merged with rows above goes on, by the cells of the row; null = nothing is left of it.</summary>
    public FlowPos?[]? Merged { get; } = merged;

    public bool AtBlockStart => Offset == 0 && Row == 0 && Cells is null;

    public FlowPos Shift(int blocks) => blocks == 0 ? this : new FlowPos(Block + blocks, Offset, Row, Cells, Merged);

    public bool Equals(FlowPos? o) =>
        o is not null && Block == o.Block && Offset == o.Offset && Row == o.Row && SameCells(Cells, o.Cells) && SameCells(Merged, o.Merged);

    private static bool SameCells(FlowPos?[]? a, FlowPos?[]? b)
    {
        if (a is null || b is null) return a is null && b is null;
        if (a.Length != b.Length) return false;
        for (var i = 0; i < a.Length; i++)
            if (!Equals(a[i], b[i])) return false;
        return true;
    }

    public override bool Equals(object? obj) => Equals(obj as FlowPos);
    public override int GetHashCode() => HashCode.Combine(Block, Offset, Row, Cells?.Length);
    public override string ToString() => $"{Block}+{Offset}r{Row}";
}

/// <summary>Where the whole document stands at the top of a page. Two passes that reach equal ones give equal pages from there on.</summary>
internal sealed record FlowCursor(int Section, FlowPos Pos, int PageNumber, int PageOfSection, int LineNumber, NoteRest? Notes)
{
    /// <summary>The place is one in the endnotes, not in the blocks of the body.</summary>
    public bool InEndnotes { get; init; }

    public FlowCursor Shift(int blocks) => blocks == 0 || InEndnotes ? this : this with { Pos = Pos.Shift(blocks) };
}

/// <summary>A footnote that goes on on the next page, and the ones after it that found no room at all.</summary>
internal sealed record NoteRest(int Id, FlowPos Pos, NoteRest? More = null);
