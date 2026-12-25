using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

/// <summary>
/// The way to a block inside a story: the block's index, and for text in a table: table index, row, cell, block index in that
/// cell — again and again for nested tables. A path without its last index names the container (the story or a cell).
/// </summary>
public readonly struct BlockPath : IEquatable<BlockPath>, IComparable<BlockPath>
{
    private readonly int[]? _i;

    private BlockPath(int[] indexes) => _i = indexes;

    /// <summary>The top level of a story, as a container.</summary>
    public static readonly BlockPath Root = new([]);

    public static BlockPath Of(params int[] indexes) => new([.. indexes]);

    public int Length => _i?.Length ?? 0;

    public int this[int at] => _i![at];

    /// <summary>The index of the block in its container.</summary>
    public int Last => _i![^1];

    /// <summary>The index of the top level block it is in.</summary>
    public int Top => _i![0];

    /// <summary>How many tables the block is nested in.</summary>
    public int Depth => Length / 3;

    public bool InTable => Length > 3;

    public bool IsContainer => Length % 3 == 0;

    /// <summary>The story level or cell the block is in.</summary>
    public BlockPath Container => new(_i![..^1]);

    /// <summary>The innermost table around the block.</summary>
    public BlockPath Table => new(_i![..^3]);

    /// <summary>Row and cell in the innermost table.</summary>
    public int Row => _i![^3];
    public int Cell => _i![^2];

    /// <summary>A block in this container.</summary>
    public BlockPath Block(int index) => new([.. _i ?? [], index]);

    /// <summary>A block of a cell of this table.</summary>
    public BlockPath InCell(int row, int cell, int block = 0) => new([.. _i ?? [], row, cell, block]);

    /// <summary>The cell of this table as a container.</summary>
    public BlockPath CellOf(int row, int cell) => new([.. _i ?? [], row, cell]);

    /// <summary>The same place with another last index.</summary>
    public BlockPath WithLast(int index)
    {
        int[] a = [.. _i!];
        a[^1] = index;
        return new BlockPath(a);
    }

    /// <summary>The first <paramref name="length"/> indexes.</summary>
    public BlockPath Take(int length) => new(_i![..length]);

    public bool StartsWith(BlockPath prefix) => prefix.Length <= Length && Span[..prefix.Length].SequenceEqual(prefix.Span);

    internal ReadOnlySpan<int> Span => _i;

    public int CompareTo(BlockPath other) => Span.SequenceCompareTo(other.Span);

    public bool Equals(BlockPath other) => Span.SequenceEqual(other.Span);

    public override bool Equals([NotNullWhen(true)] object? obj) => obj is BlockPath p && Equals(p);

    public override int GetHashCode()
    {
        var h = new HashCode();
        foreach (var i in Span) h.Add(i);
        return h.ToHashCode();
    }

    public static bool operator ==(BlockPath a, BlockPath b) => a.Equals(b);
    public static bool operator !=(BlockPath a, BlockPath b) => !a.Equals(b);

    public override string ToString() => string.Join('.', (_i ?? []).Select(i => i.ToString(CultureInfo.InvariantCulture)));
}

/// <summary>A place for the caret: in front of character <paramref name="Offset"/> of a paragraph (its length = at its end).</summary>
public readonly record struct DocPosition(StoryId Story, BlockPath Path, int Offset) : IComparable<DocPosition>
{
    /// <summary>In document order; only positions of one story can be compared.</summary>
    public int CompareTo(DocPosition other) => Path.CompareTo(other.Path) is var c && c != 0 ? c : Offset.CompareTo(other.Offset);

    public DocPosition At(int offset) => this with { Offset = offset };

    public static bool operator <(DocPosition a, DocPosition b) => a.CompareTo(b) < 0;
    public static bool operator >(DocPosition a, DocPosition b) => a.CompareTo(b) > 0;
    public static bool operator <=(DocPosition a, DocPosition b) => a.CompareTo(b) <= 0;
    public static bool operator >=(DocPosition a, DocPosition b) => a.CompareTo(b) >= 0;

    public override string ToString() => $"{(Story.Kind == StoryKind.Body ? "" : Story.Kind + " " + Story.Key + " ")}{Path}:{Offset}";
}

/// <summary>
/// A selection: where it began and where the caret is. With the ends in two different cells of one table it means the rectangle of
/// cells between them.
/// </summary>
public readonly record struct DocRange(DocPosition Anchor, DocPosition Focus)
{
    public DocRange(DocPosition at) : this(at, at)
    {
    }

    public DocPosition Start => Anchor <= Focus ? Anchor : Focus;
    public DocPosition End => Anchor <= Focus ? Focus : Anchor;
    public bool IsEmpty => Anchor == Focus;
    public StoryId Story => Anchor.Story;

    public override string ToString() => IsEmpty ? Anchor.ToString() : $"{Anchor} … {Focus}";
}
