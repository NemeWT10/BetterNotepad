using System.Globalization;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;

namespace BetterNotepad.OpenDocument.Text;

internal sealed partial class OdtReader
{
    private readonly List<string> _footnotes = [], _endnotes = [], _comments = [];
    private readonly List<(string Paragraph, string? Parent, bool Resolved)> _commentStates = [];
    private readonly Dictionary<string, int> _commentIds = new(StringComparer.Ordinal);
    private readonly HashSet<int> _openComments = [];

    private sealed partial class Story
    {
        private void Note(XElem e, Look look)
        {
            if (e.Child("text:note-body") is not { } body) return;
            var end = e["text:note-class"] == "endnote";
            if (place != StoryPlace.Body)
            {
                // Word has notes in the text only
                reader._losses.Add(LossKind.Notes);
                return;
            }
            var kind = end ? "endnote" : "footnote";
            var list = end ? reader._endnotes : reader._footnotes;
            var id = list.Count + 1;
            list.Add(""); // its place, before notes in the note
            reader._styles.NotesConfiguration.TryGetValue(kind, out var configuration);
            var label = e.Child("text:note-citation")?["text:label"];

            var inText = reader._styles.Find("text", configuration?["text:citation-body-style-name"], scope);
            var outer = inText is null ? look : look.With(reader, inText);
            var mark = outer.Xml.Contains("<w:rStyle", StringComparison.Ordinal) || outer.Xml.Contains("superscript", StringComparison.Ordinal) ? outer.Xml : $"<w:rPr><w:rStyle w:val=\"{A(reader.UsualStyle(kind + " reference", end ? "EndnoteReference" : "FootnoteReference"))}\"/>{look.Direct}</w:rPr>";
            var name = e["text:id"] is { } noteId ? "note:" + noteId : null;
            CloseRun();
            if (name is not null && reader._noteReferences.Contains(name)) _text.Append(reader.BookmarkStart(name));
            var before = _inserted is null ? "" : $"<w:ins w:id=\"{++reader._ids}\" {_inserted.Attributes}>";
            _text.Append(before).Append($"<w:r>{mark}<w:{kind}Reference{(label is null ? "" : " w:customMarkFollows=\"1\"")} w:id=\"{id}\"/>{(label is null ? "" : $"<w:t>{XmlText.Content(label)}</w:t>")}</w:r>").Append(before.Length == 0 ? "" : "</w:ins>");
            if (name is not null && reader._noteReferences.Contains(name)) _text.Append(reader.BookmarkEnd(name));
            _afterBlank = false;

            var story = new Story(reader, $"word/{kind}s.xml", scope, StoryPlace.Note, depth + 1);
            var number = reader._styles.Find("text", configuration?["text:citation-style-name"], scope) is { } own && reader.StyleId("text", own.Name) is { } styleId ? $"<w:rPr><w:rStyle w:val=\"{A(styleId)}\"/></w:rPr>" : mark;
            var starts = reader._document.Content.PlainText(body) is { Length: > 0 } t && char.IsWhiteSpace(t[0]);
            var first = reader._styles.Find("paragraph", body.Children.FirstOrDefault()?["text:style-name"], scope);
            var hanging = OdfUnits.Points(reader._styles.Get(first, ParaGroup, "fo:text-indent")) < 0;
            story.FirstRun = (label is null ? $"<w:r>{number}<w:{kind}Ref/></w:r>" : $"<w:r>{number}<w:t>{XmlText.Content(label)}</w:t></w:r>") + (starts ? "" : hanging ? "<w:r><w:tab/></w:r>" : "<w:r><w:t xml:space=\"preserve\"> </w:t></w:r>");
            story.Blocks(body);
            story.Finish();
            list[id - 1] = $"<w:{kind} w:id=\"{id}\">{story.Xml}</w:{kind}>";
        }

        // ───────────── comments ─────────────

        private void Comment(XElem e, Look look)
        {
            if (place is StoryPlace.Header or StoryPlace.Comment)
            {
                reader._losses.Add(LossKind.Comments);
                return;
            }
            var id = reader._comments.Count;
            reader._comments.Add("");
            var who = e.Child("dc:creator")?.Text ?? "";
            var initials = (e.Child("meta:creator-initials") ?? e.Child("loext:sender-initials"))?.Text ?? string.Concat(who.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(w => w[0]));
            var date = OdfUnits.Date(e.Child("dc:date")?.Text);
            var name = e["office:name"];
            if (name is not null) reader._commentIds[name] = id;
            var story = new Story(reader, "word/comments.xml", scope, StoryPlace.Comment, depth + 1) { FirstRun = $"<w:r><w:rPr><w:rStyle w:val=\"{A(reader.UsualStyle("annotation reference", "CommentReference"))}\"/></w:rPr><w:annotationRef/></w:r>" };
            story.Blocks(e);
            story.Finish();
            // the last paragraph has a number by which answers and "resolved" find the comment
            var paragraph = (0x10000000 + id).ToString("X8", CultureInfo.InvariantCulture);
            var xml = story.Xml;
            var last = xml.LastIndexOf("<w:p>", StringComparison.Ordinal);
            if (last >= 0) xml = $"{xml[..last]}<w:p w14:paraId=\"{paragraph}\">{xml[(last + 5)..]}";
            reader._comments[id] = $"<w:comment w:id=\"{id}\" w:author=\"{A(who)}\"{(date is { } d ? $" w:date=\"{d.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture)}Z\"" : "")} w:initials=\"{A(initials)}\">{xml}</w:comment>";
            var parent = e["loext:parent-name"] ?? e["office:parent-name"];
            reader._commentStates.Add((paragraph, parent is not null && reader._commentIds.TryGetValue(parent, out var above) ? (0x10000000 + above).ToString("X8", CultureInfo.InvariantCulture) : null, e.Bool("loext:resolved") ?? e.Bool("office:resolved") ?? false));
            if (name is not null && reader.CommentEnds(name, scope))
            {
                reader._openComments.Add(id);
                BesideRuns($"<w:commentRangeStart w:id=\"{id}\"/>");
            }
            else BesideRuns(CommentMark(id));
        }

        private void CommentEnd(string? name, Look look)
        {
            if (name is null || !reader._commentIds.TryGetValue(name, out var id) || !reader._openComments.Remove(id)) return;
            BesideRuns($"<w:commentRangeEnd w:id=\"{id}\"/>" + CommentMark(id));
        }

        private string CommentMark(int id) => $"<w:r><w:rPr><w:rStyle w:val=\"{A(reader.UsualStyle("annotation reference", "CommentReference"))}\"/></w:rPr><w:commentReference w:id=\"{id}\"/></w:r>";
    }

    private HashSet<string>? _ends, _notes;

    private bool CommentEnds(string name, OdfScope scope) =>
        (_ends ??= [.. _document.ContentRoot.Descendants().Where(e => e.Name == "office:annotation-end").Select(e => e["office:name"] ?? "")]).Contains(name) && scope == OdfScope.Content;

    /// <summary>Notes something refers to.</summary>
    private HashSet<string> _noteReferences => _notes ??= [.. _document.ContentRoot.Descendants().Where(e => e.Name == "text:note-ref").Select(e => "note:" + e["text:ref-name"])];

    private void WriteNotes()
    {
        foreach (var (kind, list) in new[] { ("footnote", _footnotes), ("endnote", _endnotes) })
        {
            if (list.Count == 0) continue;
            const string flat = "<w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/><w:ind w:left=\"0\" w:firstLine=\"0\"/></w:pPr>";
            Part($"word/{kind}s.xml", kind + "s", kind + "s", $"<w:{kind}s {Names}><w:{kind} w:type=\"separator\" w:id=\"-1\"><w:p>{flat}<w:r><w:separator/></w:r></w:p></w:{kind}>"
                + $"<w:{kind} w:type=\"continuationSeparator\" w:id=\"0\"><w:p>{flat}<w:r><w:continuationSeparator/></w:r></w:p></w:{kind}>{string.Concat(list)}</w:{kind}s>");
        }
    }

    /// <summary>How notes are numbered and where they stand.</summary>
    private string NotesSettings(string kind, bool used)
    {
        var sb = new StringBuilder();
        _styles.NotesConfiguration.TryGetValue(kind, out var c);
        if (kind == "footnote" && c?["text:footnotes-position"] == "text") sb.Append("<w:pos w:val=\"beneathText\"/>");
        if (kind == "endnote" && c?["text:footnotes-position"] == "section") sb.Append("<w:pos w:val=\"sectEnd\"/>");
        var format = c?["style:num-format"] switch { "a" => "lowerLetter", "A" => "upperLetter", "i" => "lowerRoman", "I" => "upperRoman", "1" => "decimal", _ => null };
        if (format is not null && used) sb.Append($"<w:numFmt w:val=\"{format}\"/>");
        if (c?.Int("text:start-value") is > 0 and var start) sb.Append($"<w:numStart w:val=\"{start + 1}\"/>");
        if (kind == "footnote" && c?["text:start-numbering-at"] is ("page" or "chapter") and var restart) sb.Append($"<w:numRestart w:val=\"{(restart == "page" ? "eachPage" : "eachSect")}\"/>");
        if (used) sb.Append($"<w:{kind} w:id=\"-1\"/><w:{kind} w:id=\"0\"/>");
        return sb.Length == 0 ? "" : $"<w:{kind}Pr>{sb}</w:{kind}Pr>";
    }

    private void WriteComments()
    {
        if (_comments.Count == 0) return;
        Part("word/comments.xml", "comments", "comments", $"<w:comments {Names}>{string.Concat(_comments)}</w:comments>");
        if (!_commentStates.Exists(s => s.Resolved || s.Parent is not null)) return;
        const string part = "word/commentsExtended.xml";
        _package.SetText(part, $"{Head}<w15:commentsEx {Names}>{string.Concat(_commentStates.Select(s => $"<w15:commentEx w15:paraId=\"{s.Paragraph}\"{(s.Parent is null ? "" : $" w15:paraIdParent=\"{s.Parent}\"")} w15:done=\"{(s.Resolved ? 1 : 0)}\"/>"))}</w15:commentsEx>",
            Type + "commentsExtended+xml");
        _package.AddRel(Main, "http://schemas.microsoft.com/office/2011/relationships/commentsExtended", part);
    }
}
