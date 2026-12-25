using BetterNotepad.Office.Xml;

namespace BetterNotepad.Word.Model;

/// <summary>
/// The place of a block in the XML of its part. A block that still has it was not changed and is saved as exactly that slice.
/// </summary>
public readonly record struct SourceSpan(int Start, int End)
{
    public bool Exists => End > Start;
}

/// <summary>A paragraph, a table, or a marker between them. Immutable: an edit makes new blocks and keeps the others.</summary>
public abstract class Block
{
    private readonly SourceSpan _origin;

    public SourceSpan Source { get; init; }

    /// <summary>
    /// Where the block came from, kept when it is changed (<see cref="Source"/> is not): saving a changed table takes everything the
    /// change did not touch from there. A block has it at most once in a document — a copy starts without.
    /// </summary>
    public SourceSpan Origin
    {
        get => _origin.Exists ? _origin : Source;
        init => _origin = value;
    }

    /// <summary>Not in the file: an empty paragraph added while reading so that a story or cell ends with one.</summary>
    public bool Implied { get; init; }
}

/// <summary>
/// Something between blocks that takes no space: the start or end of a content control, a bookmark, a table of contents wrapper.
/// Written back as it is. Start / end pairs share <see cref="Pair"/>.
/// </summary>
public sealed class MarkerBlock : Block
{
    public required string Raw { get; init; }
    /// <summary>Links a start with its end; 0 = stands alone.</summary>
    public int Pair { get; init; }
    public bool IsEnd { get; init; }
    /// <summary>Bookmark or comment id of a marker that is one ("bookmarkStart", "commentRangeEnd"…).</summary>
    public int Id { get; init; }
    /// <summary>Bookmark name.</summary>
    public string? Name { get; init; }
    /// <summary>"sdt", "customXml", "bookmarkStart"…</summary>
    public required string Kind { get; init; }
}

/// <summary>
/// A paragraph. <see cref="Text"/> holds the characters the user can put the caret between; everything else hangs on it:
/// formatting spans cover it without gaps, every U+FFFC has its entry in <see cref="Objects"/>, zero-width marks (bookmarks,
/// links, fields, comments) sit at offsets.
/// </summary>
public sealed class Paragraph : Block
{
    public const char Object = '\uFFFC', Tab = '\t', LineBreak = '\n', PageBreak = '\f', ColumnBreak = '\v', NoBreakHyphen = '\u2011', SoftHyphen = '\u00AD';

    public required string Text { get; init; }

    /// <summary>Ascending ends; the last equals the text length. Empty for an empty paragraph.</summary>
    public required RunSpan[] Runs { get; init; }

    public ObjectAt[] Objects { get; init; } = [];

    /// <summary>Ordered by offset, equal offsets in document order.</summary>
    public MarkAt[] Marks { get; init; } = [];

    public ParaProps Props { get; init; } = ParaProps.Empty;

    /// <summary>Formatting of the paragraph mark (what typing into an empty paragraph uses; also colors a list number).</summary>
    public RunProps MarkProps { get; init; } = RunProps.Empty;

    /// <summary>The section that ends with this paragraph.</summary>
    public SectionProps? Section { get; init; }

    /// <summary>The paragraph's own attributes (ids, rsids) raw, written back when it is edited.</summary>
    public string? Attributes { get; init; }

    public RunProps PropsAt(int offset)
    {
        if (Runs.Length == 0) return MarkProps;
        int lo = 0, hi = Runs.Length - 1;
        while (lo < hi)
        {
            var mid = (lo + hi) / 2;
            if (Runs[mid].End > offset) hi = mid;
            else lo = mid + 1;
        }
        return Runs[lo].Props;
    }

    public InlineObject? ObjectAtOffset(int offset)
    {
        foreach (var o in Objects)
            if (o.Offset == offset) return o.Object;
        return null;
    }

    public override string ToString() => Text.Length > 60 ? Text[..60] + "…" : Text;
}

/// <summary>Text up to (not including) <see cref="End"/> with one formatting; it starts where the previous span ends.</summary>
public readonly record struct RunSpan(int End, RunProps Props);

public readonly record struct ObjectAt(int Offset, InlineObject Object);

public readonly record struct MarkAt(int Offset, InlineMark Mark);

/// <summary>Something that sits in the text like a character. Immutable; <see cref="Raw"/> = the XML written on save.</summary>
public abstract class InlineObject
{
    /// <summary>The element as it goes into the run (or, for equations, next to runs).</summary>
    public virtual required string Raw { get; init; }
}

/// <summary>An equation: m:oMath (in the line) or m:oMathPara (on a line of its own).</summary>
public sealed class MathObject : InlineObject
{
    private XElem? _xml;

    public XElem Xml => _xml ??= XmlParser.Parse(Fragment.Wrap(Raw)).Children[0];

    public bool Display { get; init; }
}

/// <summary>The number of a footnote or endnote in the text.</summary>
public sealed class NoteReference : InlineObject
{
    public required int Id { get; init; }
    public bool Endnote { get; init; }
    /// <summary>The mark is typed text following the reference instead of a number.</summary>
    public bool CustomMark { get; init; }
}

/// <summary>Inside a note: its own number.</summary>
public sealed class NoteNumber : InlineObject
{
    public bool Endnote { get; init; }
}

/// <summary>A tab that aligns to the margin or page whatever the tab stops (w:ptab).</summary>
public sealed class AbsoluteTab : InlineObject
{
    /// <summary>"left", "center", "right".</summary>
    public required string Align { get; init; }
    /// <summary>"margin" or "indent".</summary>
    public required string RelativeTo { get; init; }
    public string? Leader { get; init; }
}

/// <summary>Run content this app cannot show (kept in the file), or shows as a plain text such as a ruby base.</summary>
public sealed class UnknownObject : InlineObject
{
    public string Shown { get; init; } = "";
}

public enum MarkKind
{
    BookmarkStart, BookmarkEnd, CommentStart, CommentEnd, CommentReference,
    LinkStart, LinkEnd,
    FieldStart, FieldEnd,
    /// <summary>A wrapper around runs: an inserted revision, a content control, a smart tag. Start and end share a pair number.</summary>
    WrapStart, WrapEnd,
    /// <summary>Anything else without width: deleted text of a revision, permission marks. Written back as it is.</summary>
    Raw,
}

/// <summary>A zero-width mark in a paragraph. Immutable and shared between versions of the paragraph.</summary>
public sealed class InlineMark
{
    public required MarkKind Kind { get; init; }

    /// <summary>What is written: the whole element, or only the start / end tag of a wrapper. For a field start: everything up to its result.</summary>
    public required string Raw { get; init; }

    /// <summary>Bookmark or comment id, or the number linking a start with its end (links, fields, wrappers).</summary>
    public int Id { get; init; }

    /// <summary>Bookmark name; the web address or "#bookmark" of a link; the instruction of a field (" PAGE ").</summary>
    public string? Value { get; init; }

    /// <summary>A field whose result Word should bring up to date, or that is locked.</summary>
    public bool Locked { get; init; }

    /// <summary>The first word of a field's instruction in capitals: "PAGE", "TOC", "REF".</summary>
    public string FieldType => Kind == MarkKind.FieldStart && Value is { } v && v.AsSpan().Trim() is { Length: > 0 } t
        ? t[..(t.IndexOfAny(" \t\\") is > 0 and var i ? i : t.Length)].ToString().ToUpperInvariant() : "";
}

public sealed class Table : Block
{
    public TableProps Props { get; init; } = TableProps.Empty;

    /// <summary>Column widths in twips (w:tblGrid).</summary>
    public required int[] Grid { get; init; }

    public required TableRow[] Rows { get; init; }
}

public sealed class TableRow
{
    public RowProps Props { get; init; } = RowProps.Empty;
    private readonly SourceSpan _origin;

    public required TableCell[] Cells { get; init; }
    public string? Attributes { get; init; }
    public SourceSpan Source { get; init; }

    /// <summary>See <see cref="Block.Origin"/>.</summary>
    public SourceSpan Origin
    {
        get => _origin.Exists ? _origin : Source;
        init => _origin = value;
    }
}

public sealed class TableCell
{
    public CellProps Props { get; init; } = CellProps.Empty;

    /// <summary>At least one paragraph (Word demands the last block of a cell to be one).</summary>
    public required Block[] Blocks { get; init; }

    private readonly SourceSpan _origin;

    public SourceSpan Source { get; init; }

    /// <summary>See <see cref="Block.Origin"/>.</summary>
    public SourceSpan Origin
    {
        get => _origin.Exists ? _origin : Source;
        init => _origin = value;
    }
}

/// <summary>Raw XML stored without its namespace declarations: wrapped again to be parsed.</summary>
internal static class Fragment
{
    private static readonly string Open = MakeOpen();

    private static string MakeOpen()
    {
        var sb = new System.Text.StringBuilder("<bn");
        foreach (var p in new[] { "w", "r", "a", "m", "c", "mc", "wp", "pic", "v", "o", "w10", "w14", "w15", "wps", "wpg", "wpc", "wpi", "wp14", "a14", "a16", "asvg", "dgm", "cx", "x", "w16",
            "w16cid", "w16cex", "w16se", "w16du", "wne" })
            sb.Append(" xmlns:").Append(p).Append("=\"").Append(Namespaces.UriOf(p)).Append('"');
        return sb.Append('>').ToString();
    }

    public static string Wrap(string raw) => Open + raw + "</bn>";

    /// <summary>The elements in a raw string with their canonical names, each with its own slice.</summary>
    public static IEnumerable<(string Name, string Raw)> Split(string raw)
    {
        var text = Wrap(raw);
        foreach (var e in XmlParser.Parse(text).Children) yield return (e.Name, text[e.Start..e.End]);
    }
}
