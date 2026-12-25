using System.Globalization;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Writing;

namespace BetterNotepad.Word.Editing;

/// <summary>The XML of marks and small objects made here: bookmarks, comments, links, fields, note numbers.</summary>
internal static class NewMarks
{
    public static InlineMark BookmarkStart(int id, string name) => new()
    {
        Kind = MarkKind.BookmarkStart, Id = id, Value = name, Raw = string.Create(CultureInfo.InvariantCulture, $"<w:bookmarkStart w:id=\"{id}\" w:name=\"{XmlText.Attr(name)}\"/>"),
    };

    public static InlineMark BookmarkEnd(int id) => new() { Kind = MarkKind.BookmarkEnd, Id = id, Raw = string.Create(CultureInfo.InvariantCulture, $"<w:bookmarkEnd w:id=\"{id}\"/>") };

    public static InlineMark CommentStart(int id) => new() { Kind = MarkKind.CommentStart, Id = id, Raw = string.Create(CultureInfo.InvariantCulture, $"<w:commentRangeStart w:id=\"{id}\"/>") };

    public static InlineMark CommentEnd(int id) => new() { Kind = MarkKind.CommentEnd, Id = id, Raw = string.Create(CultureInfo.InvariantCulture, $"<w:commentRangeEnd w:id=\"{id}\"/>") };

    public static InlineMark CommentReference(int id, WordDocument d) => new()
    {
        Kind = MarkKind.CommentReference, Id = id, Raw = "<w:r>" + StyleRun(d, "annotation reference") + string.Create(CultureInfo.InvariantCulture, $"<w:commentReference w:id=\"{id}\"/></w:r>"),
    };

    /// <summary>The invisible sign Word puts at the start of a comment's text.</summary>
    public static InlineMark CommentSign(WordDocument d) => new() { Kind = MarkKind.Raw, Value = "annotationRef", Raw = "<w:r>" + StyleRun(d, "annotation reference") + "<w:annotationRef/></w:r>" };

    private static string StyleRun(WordDocument d, string style) => d.Styles.ByName(style, StyleKind.Character) is { } s ? new PropsWriter().Run(new RunProps { Style = s.Id }) : "";

    public static NoteReference NoteReference(int id, bool endnote, bool customMark = false)
    {
        var name = endnote ? "endnoteReference" : "footnoteReference";
        return new NoteReference
        {
            Id = id, Endnote = endnote, CustomMark = customMark,
            Raw = string.Create(CultureInfo.InvariantCulture, $"<w:{name}{(customMark ? " w:customMarkFollows=\"1\"" : "")} w:id=\"{id}\"/>"),
        };
    }

    public static NoteNumber NoteNumber(bool endnote) => new() { Endnote = endnote, Raw = endnote ? "<w:endnoteRef/>" : "<w:footnoteRef/>" };

    /// <summary>A field made of separate characters; what stands between the marks is its result.</summary>
    public static (InlineMark Start, InlineMark End) Field(string instruction)
    {
        var id = ParaEdit.NewPair();
        instruction = " " + instruction.Trim() + " ";
        return (new InlineMark
        {
            Kind = MarkKind.FieldStart, Id = id, Value = instruction,
            Raw = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\">" + XmlText.Content(instruction)
                + "</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>",
        }, new InlineMark { Kind = MarkKind.FieldEnd, Id = id, Raw = "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>" });
    }

    /// <summary>A link to a bookmark or, by a link id of the part, to the outside.</summary>
    public static (InlineMark Start, InlineMark End) Link(int pair, string? relId, string? bookmark, string? tip)
    {
        var raw = "<w:hyperlink" + (relId is null ? "" : " r:id=\"" + XmlText.Attr(relId) + "\"") + (bookmark is null ? "" : " w:anchor=\"" + XmlText.Attr(bookmark) + "\"")
            + (string.IsNullOrEmpty(tip) ? "" : " w:tooltip=\"" + XmlText.Attr(tip) + "\"") + " w:history=\"1\">";
        return (new InlineMark { Kind = MarkKind.LinkStart, Id = pair, Raw = raw, Value = relId is null ? "#" + bookmark : "rel:" + relId + (bookmark is null ? "" : "#" + bookmark) },
            new InlineMark { Kind = MarkKind.LinkEnd, Id = pair, Raw = "</w:hyperlink>" });
    }

    /// <summary>A comment whose text was edited keeps its id: at its last paragraph, whichever that is now.</summary>
    public static Story KeepParaId(Story was, Story now)
    {
        if (was.Blocks[^1] is not Paragraph { Attributes: { } old } || WordWriter.ParaId(old) is not { } id) return now;
        if (now.Blocks[^1] is Paragraph { Attributes: { } a } && WordWriter.ParaId(a) == id) return now;
        var blocks = now.Blocks.Select(b => b is Paragraph { Attributes: { } x } p && WordWriter.ParaId(x) is not null ? p.WithAttributes(Without(x)) : b).ToArray();
        var last = (Paragraph)blocks[^1];
        blocks[^1] = last.WithAttributes((last.Attributes is null ? "" : last.Attributes + " ") + "w14:paraId=\"" + id + "\"");
        return now.With(blocks);

        static string? Without(string attributes) => System.Text.RegularExpressions.Regex.Replace(attributes, "\\s*\\w+:paraId=(\"[^\"]*\"|'[^']*')", "").Trim() is { Length: > 0 } rest ? rest : null;
    }

    /// <summary>Gives the last paragraph the id answers and the "resolved" sign of a comment are kept by.</summary>
    public static Block[] WithParaId(Block[] blocks)
    {
        if (blocks[^1] is not Paragraph p || (p.Attributes is { } a && WordWriter.ParaId(a) is not null)) return blocks;
        var id = Random.Shared.Next(0x10000000, 0x7FFFFFFF).ToString("X8", CultureInfo.InvariantCulture);
        return [.. blocks[..^1], p.WithAttributes((p.Attributes is null ? "" : p.Attributes + " ") + "w14:paraId=\"" + id + "\"")];
    }
}
