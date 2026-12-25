using System.Collections.Immutable;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Word.Editing;

namespace BetterNotepad.Word.Model;

public enum StoryKind { Body, Header, Footer, Footnote, Endnote, Comment, TextBox }

/// <summary>Names a flow of text: the body, one header part, one footnote, the text of one text box…</summary>
public readonly record struct StoryId(StoryKind Kind, string Key)
{
    public static readonly StoryId Body = new(StoryKind.Body, "");

    public static StoryId Footnote(int id) => new(StoryKind.Footnote, id.ToString(System.Globalization.CultureInfo.InvariantCulture));
    public static StoryId Endnote(int id) => new(StoryKind.Endnote, id.ToString(System.Globalization.CultureInfo.InvariantCulture));
    public static StoryId Comment(int id) => new(StoryKind.Comment, id.ToString(System.Globalization.CultureInfo.InvariantCulture));

    /// <summary>The text of a box: the number of its drawing and which one of the drawing's boxes it is.</summary>
    internal static StoryId TextBox(long drawing, int box) => new(StoryKind.TextBox, string.Create(System.Globalization.CultureInfo.InvariantCulture, $"{drawing}.{box}"));
}

/// <summary>One flow of blocks. Immutable.</summary>
public sealed class Story
{
    public required StoryId Id { get; init; }

    /// <summary>The package part it lives in ("word/header1.xml"); relationship ids inside refer to it.</summary>
    public required string Part { get; init; }

    public required ImmutableArray<Block> Blocks { get; init; }

    /// <summary>Attributes of the wrapping element (w:footnote, w:comment: author, date, initials), raw.</summary>
    public string? Attributes { get; init; }

    /// <summary>Its place in the part, for notes and comments (which share one part).</summary>
    public SourceSpan Source { get; init; }

    /// <summary>Footnotes: "separator", "continuationSeparator"… null = an ordinary note.</summary>
    public string? NoteType { get; init; }
}

/// <summary>A comment's particulars (its text is a <see cref="Story"/>). The date is the local time of its author, whatever its kind says: that is how Word writes it.</summary>
public sealed record CommentInfo(int Id, string Author, string Initials, DateTime? Date, bool Resolved = false, int? ReplyTo = null);

/// <summary>A word divided at the end of a page: Word up to 2010 lets it be, Word 2013 took its line to the next page, later ones take the whole word there.</summary>
public enum PageEndHyphens { Stay, LineMoves, WordMoves }

/// <summary>Document-wide settings that change how things look (settings.xml).</summary>
public sealed record DocSettings
{
    public static readonly DocSettings Default = new();

    public bool EvenAndOddHeaders { get; init; }
    public bool MirrorMargins { get; init; }
    public bool GutterAtTop { get; init; }
    /// <summary>Twips.</summary>
    public int DefaultTab { get; init; } = 720;
    public bool AutoHyphenation { get; init; }
    /// <summary>Twips; 0.75 cm where the file does not say (Word on a metric system).</summary>
    public int HyphenationZone { get; init; } = 425;
    /// <summary>Hyphenated lines in a row, 0 = any number.</summary>
    public int ConsecutiveHyphenLimit { get; init; }
    public bool DoNotHyphenateCaps { get; init; }
    /// <summary>What becomes of a word divided at the end of a page or column (compatibility settings).</summary>
    public PageEndHyphens PageEndHyphens { get; init; }
    /// <summary>Word version the layout rules follow: 15 = Word 2013 and later, 14 = 2010, 12 = 2007, 11 = older.</summary>
    public int Compatibility { get; init; } = 12;
    /// <summary>Compatibility switches that are on, by element name ("doNotExpandShiftReturn", "useFELayout"…).</summary>
    public ImmutableHashSet<string> CompatFlags { get; init; } = [];
    public string DecimalSymbol { get; init; } = ".";
    public string ListSeparator { get; init; } = ",";
    /// <summary>Raw w:footnotePr / w:endnotePr.</summary>
    public string? FootnotePr { get; init; }
    public string? EndnotePr { get; init; }
    public bool TrackChanges { get; init; }
    /// <summary>Editing restrictions: "readOnly", "comments", "forms", "trackedChanges"; null = none enforced.</summary>
    public string? Protection { get; init; }
}

/// <summary>What was read from the file: the first version of the document and where its body lies in the main part.</summary>
public sealed class DocumentOrigin
{
    /// <summary>The document as read (its blocks are shared with later versions).</summary>
    public WordDocument Document { get; internal set; } = null!;

    /// <summary>The inside of w:body; empty when the body was written as one empty tag.</summary>
    public SourceSpan Body { get; internal init; }

    /// <summary>w:sectPr at the end of the body, if there is one.</summary>
    public SourceSpan LastSection { get; internal init; }

    /// <summary>w:background, if there is one.</summary>
    public SourceSpan Background { get; internal init; }
}

/// <summary>
/// A whole document at one moment. Immutable: every edit makes a new one that shares everything untouched, so undo is keeping
/// the old one and the layout can work on a snapshot in the background.
/// </summary>
public sealed record WordDocument
{
    public required Story Body { get; init; }

    /// <summary>The last section (w:sectPr at the end of the body).</summary>
    public required SectionProps LastSection { get; init; }

    /// <summary>Headers, footers, notes and comments by id.</summary>
    public ImmutableDictionary<StoryId, Story> Stories { get; init; } = ImmutableDictionary<StoryId, Story>.Empty;

    public ImmutableDictionary<int, CommentInfo> Comments { get; init; } = ImmutableDictionary<int, CommentInfo>.Empty;

    public required StyleSheet Styles { get; init; }
    public required Numbering Numbering { get; init; }
    public DocSettings Settings { get; init; } = DocSettings.Default;
    public Theme Theme { get; init; } = Theme.Default;

    /// <summary>Page color (w:background), null = white.</summary>
    public WColor? Background { get; init; }

    /// <summary>The document as it was read; saving compares with it. Null only for a document put together by hand.</summary>
    public DocumentOrigin? Origin { get; init; }

    /// <summary>The main part's name.</summary>
    public string Part { get; init; } = "word/document.xml";

    /// <summary>A text by its name. That of a text box lives in the drawing it belongs to and changes with it.</summary>
    public Story? Get(StoryId id) => id.Kind switch { StoryKind.Body => Body, StoryKind.TextBox => BoxTree.Find(this, id), _ => Stories.GetValueOrDefault(id) };

    /// <summary>Where the boxes of this version are, once somebody asked.</summary>
    internal BoxIndexCache BoxIndex { get; } = new();
}
