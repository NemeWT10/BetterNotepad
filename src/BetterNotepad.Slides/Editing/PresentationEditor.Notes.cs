using System.Collections.Immutable;
using System.Globalization;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Slides.Editing;

// Speaker notes and comments.
public sealed partial class PresentationEditor
{
    private Slide SlideOf(string part) => Presentation.Page(part) switch
    {
        Slide s => s,
        NotesPage n when Presentation.OwnerOfNotes(n.Part) is { } owner => owner,
        _ => throw new SlideEditException(SlideEditProblem.NothingSelected),
    };

    private static PageContent ContentOf(string text)
    {
        var root = XmlParser.Parse(text);
        return PageContent.Read(new Fragment(text, root), prolog: text[..root.Start]);
    }

    // ───────────── notes ─────────────

    /// <summary>The text of a slide's notes; made (with the notes master) when there is none yet, joining what is typed next. The caret stands in it then.</summary>
    public TextRef EnsureNotes(string slide)
    {
        var s = SlideOf(slide);
        if (s.Notes is { Problem: null, Body: { } there } old) return new TextRef(old.Part, there.Id);
        if (s.Problem is not null || s.Notes?.Problem is not null) throw new SlideEditException(SlideEditProblem.DamagedPage);
        var d = WithNotesMaster(Presentation);
        NotesPage notes;
        if (s.Notes is { } page)
        {
            // notes without a place for text: it comes back
            var id = page.FreeId();
            notes = (NotesPage)page.With(page.Shapes.Add(ShapeReader.Read(PageXml.Placeholder(id, $"{Names.Notes} {id - 1}", PageXml.Ph("body", 1), "", "<a:bodyPr/>", "", $"<a:p><a:endParaRPr lang=\"{NewLanguage}\"/></a:p>"))));
        }
        else notes = new NotesPage(Reserve("ppt/notesSlides/notesSlide", ContentTypes.Notes), new PageLoader<PageContent>(ContentOf(NotesXml.Page(PlainLanguage))));
        d = d.With(s.With(s.Loaded with { Notes = notes }));
        var text = new TextRef(notes.Part, notes.Body!.Id);
        Apply(SlideEditKind.Notes, d, new SlideSelection { Page = notes.Part, Slides = Selection.Slides.Contains(s.Part) ? Selection.Slides : [s.Part], Shapes = [text.Shape], Text = new TextRange(new TextPosition(text, 0, 0)) }, $"type {text}");
        return text;
    }

    private string PlainLanguage => Language ?? Presentation.DefaultTextStyle?.Path("a:defPPr", "a:defRPr")?["lang"] ?? "en-US";

    private Presentation WithNotesMaster(Presentation d)
    {
        if (d.NotesMaster is not null) return d;
        string part = Reserve("ppt/notesMasters/notesMaster", ContentTypes.NotesMaster), theme = Reserve("ppt/theme/theme", ContentTypes.Theme);
        return d with { NotesMaster = new PrintMaster(part, PageKind.NotesMaster, new PageLoader<PrintMaster.Parts>(new PrintMaster.Parts(ContentOf(NotesXml.Master(PlainLanguage, d.NotesSize, d.SlideSize)), new ThemePart(theme, static () => NotesXml.Theme)))) };
    }

    // ───────────── comments ─────────────

    /// <summary>Comments of the kind the file has already; without any the kind PowerPoint writes today.</summary>
    private bool NewKind => Presentation.Authors.IsEmpty || Presentation.Authors.Any(static a => a.Modern);

    /// <summary>The author of a new comment, entered into the list when it is their first one.</summary>
    private static (Presentation, CommentAuthor) WithAuthor(Presentation d, string name, string initials, bool modern)
    {
        var known = d.Authors.FirstOrDefault(a => a.Modern == modern && a.Name == name);
        if (known is null)
        {
            var id = modern ? PageXml.NewGuid() : (d.Authors.Where(static a => !a.Modern).Select(static a => int.TryParse(a.Id, NumberStyles.None, CultureInfo.InvariantCulture, out var n) ? n : 0).DefaultIfEmpty(-1).Max() + 1).ToString(CultureInfo.InvariantCulture);
            known = new CommentAuthor(id, name, initials) { Modern = modern, ColorIndex = d.Authors.Count(static a => !a.Modern) % 9, UserId = modern ? name : "" };
            d = d with { Authors = d.Authors.Add(known) };
        }
        if (modern) return (d, known);
        // old comments are counted per author
        var next = known with { LastIndex = known.LastIndex + 1 };
        return (d with { Authors = d.Authors.Replace(known, next) }, next);
    }

    /// <summary>Comments know lines, but no other control characters.</summary>
    private static string CommentText(string text) => Clean(text).Replace('\r', '\n');

    private DateTime Now => DateTime.SpecifyKind(_clock.GetLocalNow().DateTime, DateTimeKind.Unspecified);

    private Presentation WithComments(Presentation d, Slide slide, ImmutableArray<SlideComment> comments) => d.With(slide.With(slide.Loaded with { Comments = comments }));

    /// <summary>A comment on a slide or one of its shapes; its id.</summary>
    /// <param name="at">Where its mark stands, EMU from the slide's corner.</param>
    public string AddComment(string slide, string text, string author, string initials, (long X, long Y)? at = null, int? shape = null)
    {
        var s = SlideOf(slide);
        if (s.Problem is not null) throw new SlideEditException(SlideEditProblem.DamagedPage);
        var modern = NewKind;
        var (d, who) = WithAuthor(Presentation, author, initials, modern);
        var id = modern ? PageXml.NewGuid() : PresentationReader.OldId(who.Id, who.LastIndex.ToString(CultureInfo.InvariantCulture));
        var made = new SlideComment(id, who.Id, Now, CommentText(text)) { Modern = modern, Index = who.LastIndex, Position = at ?? (modern ? null : ((long)(10 * PresentationReader.OldCommentUnit), (long)(10 * PresentationReader.OldCommentUnit))), Shape = modern ? shape : null };
        Apply(SlideEditKind.Comment, WithComments(d, s, s.Comments.Add(made)), Selection);
        return id;
    }

    public void ReplyToComment(string slide, string comment, string text, string author, string initials)
    {
        var s = SlideOf(slide);
        if (s.Comments.FirstOrDefault(c => c.Id == comment || c.Replies.Any(r => r.Id == comment)) is not { } c) return;
        var (d, who) = WithAuthor(Presentation, author, initials, c.Modern);
        var id = c.Modern ? PageXml.NewGuid() : PresentationReader.OldId(who.Id, who.LastIndex.ToString(CultureInfo.InvariantCulture));
        Apply(SlideEditKind.Comment, WithComments(d, s, s.Comments.Replace(c, c with { Replies = c.Replies.Add(new CommentReply(id, who.Id, Now, CommentText(text))), Raw = null })), Selection);
    }

    private void ChangeComment(string slide, string comment, Func<SlideComment, SlideComment?> change)
    {
        var s = SlideOf(slide);
        if (s.Comments.FirstOrDefault(c => c.Id == comment || c.Replies.Any(r => r.Id == comment)) is not { } c) return;
        var next = change(c);
        if (next is not null && next == c) return;
        Apply(SlideEditKind.Comment, WithComments(Presentation, s, next is null ? s.Comments.Remove(c) : s.Comments.Replace(c, next with { Raw = null })), Selection);
    }

    /// <summary>Another text for a comment or one of its answers.</summary>
    public void EditComment(string slide, string comment, string text) => ChangeComment(slide, comment, c => c.Id == comment ? c with { Text = CommentText(text) } : c with { Replies = [.. c.Replies.Select(r => r.Id == comment ? r with { Text = CommentText(text) } : r)] });

    /// <summary>Only the new kind of comments can be resolved.</summary>
    public void ResolveComment(string slide, string comment, bool resolved) => ChangeComment(slide, comment, c => c.Modern ? c with { Resolved = resolved } : c);

    /// <summary>Deletes a comment with its answers, or one answer.</summary>
    public void DeleteComment(string slide, string comment) => ChangeComment(slide, comment, c => c.Id == comment ? null : c with { Replies = [.. c.Replies.Where(r => r.Id != comment)] });
}
