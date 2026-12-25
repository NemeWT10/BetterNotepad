using System.Collections.Immutable;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Editing;

/// <summary>Names a flow of text: the text of a shape on a page, or of one cell of a table (row and column ≥ 0).</summary>
public readonly record struct TextRef(string Page, int Shape, int Row = -1, int Column = -1)
{
    public bool InCell => Row >= 0;

    public override string ToString() => $"{Page[(Page.LastIndexOf('/') + 1)..]} #{Shape}{(InCell ? $" [{Row},{Column}]" : "")}";
}

/// <summary>A place for the caret: in front of character <paramref name="Offset"/> of a paragraph (its length = at its end).</summary>
public readonly record struct TextPosition(TextRef Text, int Paragraph, int Offset) : IComparable<TextPosition>
{
    /// <summary>In reading order; only positions in one text can be compared.</summary>
    public int CompareTo(TextPosition other) => Paragraph.CompareTo(other.Paragraph) is var c && c != 0 ? c : Offset.CompareTo(other.Offset);

    public TextPosition At(int offset) => this with { Offset = offset };

    public static bool operator <(TextPosition a, TextPosition b) => a.CompareTo(b) < 0;
    public static bool operator >(TextPosition a, TextPosition b) => a.CompareTo(b) > 0;
    public static bool operator <=(TextPosition a, TextPosition b) => a.CompareTo(b) <= 0;
    public static bool operator >=(TextPosition a, TextPosition b) => a.CompareTo(b) >= 0;

    public override string ToString() => $"{Text} {Paragraph}:{Offset}";
}

/// <summary>Selected text: where it began and where the caret is. Both ends are in the same text.</summary>
public readonly record struct TextRange(TextPosition Anchor, TextPosition Focus)
{
    public TextRange(TextPosition at) : this(at, at)
    {
    }

    public TextPosition Start => Anchor <= Focus ? Anchor : Focus;
    public TextPosition End => Anchor <= Focus ? Focus : Anchor;
    public bool IsEmpty => Anchor == Focus;
    public TextRef Text => Anchor.Text;

    public override string ToString() => IsEmpty ? Anchor.ToString() : $"{Anchor} … {Focus}";
}

/// <summary>A rectangle of cells, ends included, first ≤ last.</summary>
public readonly record struct CellRange(int FirstRow, int FirstColumn, int LastRow, int LastColumn)
{
    public CellRange(int row, int column) : this(row, column, row, column)
    {
    }

    public bool Contains(int row, int column) => row >= FirstRow && row <= LastRow && column >= FirstColumn && column <= LastColumn;

    public static CellRange Between(int row1, int column1, int row2, int column2) => new(Math.Min(row1, row2), Math.Min(column1, column2), Math.Max(row1, row2), Math.Max(column1, column2));
}

/// <summary>
/// What is selected: slides in the panel, the page in front, shapes on it, and inside one shape text or cells. With <see cref="Text"/>
/// the caret stands in the only selected shape.
/// </summary>
public sealed record SlideSelection
{
    /// <summary>The part of the page shapes and text are selected on: a slide, its notes page, a layout or master.</summary>
    public required string Page { get; init; }

    /// <summary>Slides (or layouts and masters) selected in the panel; the page in front is among them.</summary>
    public ImmutableArray<string> Slides { get; init; } = [];

    /// <summary>Ids in the order they were selected; a member of a group stands here alone, without its group.</summary>
    public ImmutableArray<int> Shapes { get; init; } = [];

    public TextRange? Text { get; init; }

    /// <summary>Whole cells of the only selected shape, a table.</summary>
    public CellRange? Cells { get; init; }

    /// <summary>The place between two slides of the panel where a new or pasted one comes; null = after the selected ones.</summary>
    public int? InsertAt { get; init; }

    public TextPosition? Caret => Text?.Focus;

    public static SlideSelection Of(string page) => new() { Page = page, Slides = [page] };

    public bool Equals(SlideSelection? o) => o is not null && (ReferenceEquals(this, o) || (Page == o.Page && Text == o.Text && Cells == o.Cells && InsertAt == o.InsertAt && Slides.AsSpan().SequenceEqual(o.Slides.AsSpan())
        && Shapes.AsSpan().SequenceEqual(o.Shapes.AsSpan())));

    public override int GetHashCode() => HashCode.Combine(Page, Text, Cells, Shapes.Length, Slides.Length);
}
