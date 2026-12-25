using System.Text;
using BetterNotepad.Sheet.Editing;

namespace BetterNotepad.Sheet;

/// <summary>
/// Conversations at cells. Names are what the caller gives, nothing is taken from the system; a file needs some name, so without one
/// it is a neutral "Author" / "Autor".
/// </summary>
public sealed partial class WorkbookEditor
{
    /// <summary>Starts a conversation at a cell; where one is already, this is an answer to it. Not possible at a cell with a note.</summary>
    public ThreadedComment AddComment(Worksheet s, CellRef cell, string text, string author = "")
    {
        if (s.MergeAt(cell.Row, cell.Column) is { } m) cell = m.TopLeft;
        if (s.ThreadAt(cell.Row, cell.Column) is [var first, ..]) return Reply(s, first.Id, text, author);
        if (s.NoteAt(cell.Row, cell.Column) is { IsConversation: false }) throw new SheetEditException(EditError.HasNote);
        var comment = NewComment(cell, text, author, null);
        Edit("Edit.Comment", s, () =>
        {
            SetComments(s, s.Comments.Add(comment));
            FollowConversation(s, cell);
        });
        return comment;
    }

    /// <summary>Answers in the conversation a comment belongs to.</summary>
    public ThreadedComment Reply(Worksheet s, string commentId, string text, string author = "")
    {
        var first = FirstOf(s, Comment(s, commentId));
        var comment = NewComment(first.Cell, text, author, first.Id);
        Edit("Edit.Reply", s, () =>
        {
            // behind the last one of the same conversation
            var at = 1 + ((IEnumerable<ThreadedComment>)s.Comments).Select((c, i) => (c, i)).Last(x => x.c.Id == first.Id || x.c.ParentId == first.Id).i;
            SetComments(s, s.Comments.Insert(at, comment));
            FollowConversation(s, first.Cell);
        });
        return comment;
    }

    public void SetCommentText(Worksheet s, string commentId, string text)
    {
        var old = Comment(s, commentId);
        text = CommentText(text);
        if (text == old.Text) return;
        Edit("Edit.Comment", s, () =>
        {
            SetComments(s, s.Comments.Map(c => c == old ? c with { Text = text } : c));
            FollowConversation(s, old.Cell);
        });
    }

    /// <summary>Marks the whole conversation a comment belongs to as done, or opens it again.</summary>
    public void SetDone(Worksheet s, string commentId, bool done)
    {
        var first = FirstOf(s, Comment(s, commentId));
        if (first.Done == done) return;
        Edit(done ? "Edit.CommentDone" : "Edit.CommentReopen", s, () => SetComments(s, s.Comments.Map(c => c == first ? c with { Done = done } : c)));
    }

    /// <summary>Deletes an answer, or the whole conversation with its first comment.</summary>
    public void DeleteComment(Worksheet s, string commentId)
    {
        var old = Comment(s, commentId);
        Edit("Edit.DeleteComment", s, () =>
        {
            SetComments(s, s.Comments.Where(c => c != old && (old.ParentId is not null || c.ParentId != old.Id)));
            FollowConversation(s, old.Cell);
        });
    }

    private static ThreadedComment Comment(Worksheet s, string id)
    {
        foreach (var c in s.Comments)
            if (string.Equals(c.Id, id, StringComparison.OrdinalIgnoreCase)) return c;
        throw new SheetEditException(EditError.NothingToDo);
    }

    private static ThreadedComment FirstOf(Worksheet s, ThreadedComment c) => c.ParentId is { } p ? ((IEnumerable<ThreadedComment>)s.Comments).FirstOrDefault(x => x.Id == p) ?? c : c;

    private ThreadedComment NewComment(CellRef cell, string text, string author, string? parent)
    {
        var now = DateTime.UtcNow;
        now = new DateTime(now.Ticks - now.Ticks % (TimeSpan.TicksPerMillisecond * 10), DateTimeKind.Utc); // files count hundredths of a second
        return new ThreadedComment(cell, NewCommentId(), author.Trim() is { Length: > 0 } a ? a : _book.Culture.PolishTerms ? "Autor" : "Author", CommentText(text), now, parent, false);
    }

    private static string NewCommentId() => Guid.NewGuid().ToString("B").ToUpperInvariant();

    private static string CommentText(string text) => text.ReplaceLineEndings("\n").Trim() is { Length: > 0 } t ? t : throw new SheetEditException(EditError.NothingToDo);

    /// <summary>The note beside a conversation says the same as plain text; it goes with the last comment.</summary>
    private void FollowConversation(Worksheet s, CellRef cell)
    {
        var at = s.Notes.IndexOf(n => n.Cell == cell && n.IsConversation);
        var thread = s.ThreadAt(cell.Row, cell.Column);
        if (thread.Count == 0)
        {
            if (at >= 0) SetNotes(s, s.Notes.RemoveAt(at));
            return;
        }
        var note = PlainConversation(thread, at >= 0 ? s.Notes[at] : null);
        SetNotes(s, at >= 0 ? s.Notes.SetAt(at, note) : s.Notes.Add(note));
    }

    /// <summary>Word for word what Excel writes there, in the language of the workbook.</summary>
    private CellNote PlainConversation(IReadOnlyList<ThreadedComment> thread, CellNote? old)
    {
        var polish = _book.Culture.PolishTerms;
        var sb = new StringBuilder(polish
            ? "[Komentarz podzielony na wątki]\n\nUżywana wersja programu Excel umożliwia odczytanie tego komentarza podzielonego na wątki, jednak wszelkie wprowadzone w nim zmiany zostaną usunięte po otwarciu pliku w nowszej wersji programu Excel. Dowiedz się więcej: https://go.microsoft.com/fwlink/?linkid=870924\n\n"
            : "[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n\n");
        for (var i = 0; i < thread.Count; i++)
            sb.Append(i > 0 ? "\n" : "").Append(i == 0 ? polish ? "Komentarz:" : "Comment:" : polish ? "Odpowiedź:" : "Reply:").Append("\n    ").Append(thread[i].Text);
        var text = new RichText(new TextRun[] { new(sb.ToString(), null) });
        return old is null ? new CellNote(thread[0].Cell, "tc=" + thread[0].Id, text) : old with { Author = "tc=" + thread[0].Id, Text = text };
    }

    /// <summary>Copies of conversations at other cells: every comment gets a number of its own, or Excel would take two for one.</summary>
    private static ThreadedComment[] Renumbered(IEnumerable<ThreadedComment> comments, Func<CellRef, CellRef> to)
    {
        var ids = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        return [.. comments.Select(c => c with { Cell = to(c.Cell), Id = New(c.Id), ParentId = c.ParentId is { } p ? New(p) : null })];

        string New(string id) => ids.TryGetValue(id, out var now) ? now : ids[id] = NewCommentId();
    }
}
