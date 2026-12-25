using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Office.Wpf.Viewing;

/// <summary>
/// What was found on the clipboard, whatever format it came in: paragraphs and tables with the formatting worth keeping. Made by
/// <see cref="HtmlClip"/> and <see cref="RtfClip"/>; each kind of document makes its own paragraphs of it.
/// </summary>
internal sealed class ClipContent
{
    public List<ClipBlock> Blocks { get; } = [];

    /// <summary>The text began and ended inside one paragraph: it is put into the paragraph at the caret instead of making new ones.</summary>
    public bool Inline { get; set; }

    public bool IsEmpty => Blocks.Count == 0 || Blocks.All(b => b is ClipParagraph { Runs.Count: 0 });
}

internal abstract class ClipBlock;

internal enum ClipList { None, Bullet, Number }

internal enum ClipAlign { Left, Center, Right, Justify }

internal enum ClipVAlign { Top, Center, Bottom }

internal sealed class ClipParagraph : ClipBlock
{
    public List<ClipRun> Runs { get; } = [];
    /// <summary>1 … 9 = heading, 0 = text.</summary>
    public int Heading { get; set; }
    /// <summary>A heading of HTML that says it is not bold; the runs of headings do not repeat what a heading is by itself.</summary>
    public bool IsLight { get; set; }
    public bool Quote { get; set; }
    public ClipAlign? Align { get; set; }
    public ClipList List { get; set; }
    /// <summary>0-based depth of the list.</summary>
    public int Level { get; set; }
    /// <summary>Paragraphs with the same number count on together.</summary>
    public int ListId { get; set; }
    /// <summary>"decimal", "lowerLetter"…; the first paragraph of a level decides.</summary>
    public string? NumberFormat { get; set; }
    public int Start { get; set; } = 1;
    /// <summary>Points; null = not said.</summary>
    public double? Left { get; set; }
    public double? Right { get; set; }
    public double? First { get; set; }
    public double? Before { get; set; }
    public double? After { get; set; }
    /// <summary>Lines (1.5).</summary>
    public double? Line { get; set; }
    public Rgba? Shading { get; set; }
    public bool PageBreakBefore { get; set; }
}

/// <summary>Text with one look, or a picture.</summary>
internal sealed record ClipRun(string Text, ClipLook Look)
{
    public ClipPicture? Picture { get; init; }
}

/// <summary>Character formatting; null = not said.</summary>
internal sealed record ClipLook
{
    public static readonly ClipLook Plain = new();

    public bool Bold { get; init; }
    public bool Italic { get; init; }
    public bool Underline { get; init; }
    public bool Strike { get; init; }
    public bool Superscript { get; init; }
    public bool Subscript { get; init; }
    public bool Code { get; init; }
    public string? Font { get; init; }
    /// <summary>Points.</summary>
    public double? Size { get; init; }
    public Rgba? Color { get; init; }
    public Rgba? Background { get; init; }
    public string? Link { get; init; }
}

/// <summary>A picture's own file (PNG, JPEG…); the size in points when the source said one.</summary>
internal sealed record ClipPicture(byte[] Bytes, double? Width, double? Height, string Alt);

internal sealed class ClipTable : ClipBlock
{
    public List<ClipRow> Rows { get; } = [];
    /// <summary>Column widths in points as far as known; 0 = not.</summary>
    public List<double> Widths { get; } = [];
    /// <summary>The source showed lines around the cells.</summary>
    public bool Borders { get; set; }
}

internal sealed class ClipRow
{
    public List<ClipCell> Cells { get; } = [];
    public bool Header { get; set; }
}

internal sealed class ClipCell
{
    public List<ClipBlock> Blocks { get; } = [];
    public int Span { get; set; } = 1;
    public int Rows { get; set; } = 1;
    public double Width { get; set; }
    public Rgba? Fill { get; set; }
    public ClipVAlign? VAlign { get; set; }
    /// <summary>Continues the cell above (set while the rows are put together).</summary>
    public bool Merged { get; set; }
}
