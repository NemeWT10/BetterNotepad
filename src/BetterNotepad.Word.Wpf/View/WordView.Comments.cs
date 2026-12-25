using System.Collections.Immutable;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using BetterNotepad.Office;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;
using Grid = System.Windows.Controls.Grid;
using BetterNotepad.Word.Wpf.View.Parts;

namespace BetterNotepad.Word.Wpf.View;

// Comments: tinted text in the page, cards in a column beside it. The column only exists while there are comments.
public sealed partial class WordView : CommentCard.ICommentActions
{
    private sealed record Thread(int Id, DocRange Range, IReadOnlyList<CommentEntry> Entries, bool Resolved);

    private readonly Dictionary<int, CommentCard> _cards = [];
    private List<Thread> _threads = [];
    private ImmutableDictionary<int, CommentInfo>? _threadsOf;
    private WordDocument? _threadsFor;
    private CommentCard? _draft;
    private DocRange _draftRange;
    private int _chosenComment = -1;

    private bool HasCommentColumn => _options.Comments && !_options.Compact && (Document.Comments.Count > 0 || _draft is not null);

    /// <summary>Room kept free beside the pages.</summary>
    private double CommentRoom => HasCommentColumn ? CommentCard.CardWidth + 30 : 0;

    private void UpdateComments()
    {
        if (!ReferenceEquals(_threadsOf, Document.Comments) || _threadsFor != Document && Document.Comments.Count > 0) ReadThreads();
        if (_surface.Side != CommentRoom) BuildStack(null);
        if (!HasCommentColumn) ClearCards();
        ChooseComment();
        PlaceComments();
    }

    private void ReadThreads()
    {
        var d = Document;
        _threadsFor = d;
        _threadsOf = d.Comments;
        var threads = new List<Thread>();
        foreach (var c in d.Comments.Values.Where(static c => c.ReplyTo is null))
        {
            if (Editor.RangeOfComment(c.Id) is not { } range) continue;
            threads.Add(new Thread(c.Id, range, [Entry(c), .. d.Comments.Values.Where(r => r.ReplyTo == c.Id).OrderBy(static r => r.Date).ThenBy(static r => r.Id).Select(Entry)], c.Resolved));
        }
        threads.Sort(static (a, b) => a.Range.Story == b.Range.Story ? a.Range.Start.CompareTo(b.Range.Start) : a.Range.Story.Kind.CompareTo(b.Range.Story.Kind) is var c && c != 0 ? c : string.CompareOrdinal(a.Range.Story.Key, b.Range.Story.Key));
        // cards of threads that look the same stay (an answer being written in them too)
        foreach (var old in _threads)
            if (threads.FirstOrDefault(t => t.Id == old.Id) is not { } now || now.Resolved != old.Resolved || !now.Entries.SequenceEqual(old.Entries)) RemoveCard(old.Id);
        _threads = threads;

        CommentEntry Entry(CommentInfo c) => new(c.Id, c.Author, c.Initials, c.Date, d.Get(StoryId.Comment(c.Id)) is { } s ? string.Join('\n', BlockTree.Paragraphs(s.Blocks, BlockPath.Root).Select(static p => p.Paragraph.Text)) : "");
    }

    private void RemoveCard(int id)
    {
        if (_cards.Remove(id, out var card)) _overlay.Children.Remove(card);
    }

    private void ClearCards()
    {
        foreach (var id in _cards.Keys.ToList()) RemoveCard(id);
    }

    /// <summary>Cards stand next to their text; where several want the same place they line up below each other.</summary>
    private void PlaceComments()
    {
        if (!HasCommentColumn || Layout is not { } l || _surface.Stack.Count == 0) return;
        var (first, last) = _surface.Visible;
        var wanted = new List<(CommentCard Card, double Y, double X, bool Chosen)>();
        if (_threadsFor == Document || _threadsFor is not null && l.Document != Document)
            foreach (var t in _threads)
            {
                var page = l.PageOf(t.Range.End);
                // a little beyond the screen, so a long column above does not make the visible ones jump
                if (page < first - 1 || page > last + 1 || page < 0 || page >= _surface.Stack.Count || l.CaretAt(t.Range.End) is not { } at)
                {
                    if (_cards.TryGetValue(t.Id, out var gone) && !gone.IsKeyboardFocusWithin) RemoveCard(t.Id);
                    continue;
                }
                if (!_cards.TryGetValue(t.Id, out var card))
                {
                    _cards[t.Id] = card = new CommentCard(t.Entries, t.Resolved, CanEdit, Labels, this) { IsChosen = t.Id == _chosenComment };
                    // a card grows when it is chosen or something long is written in it: the others make room
                    card.SizeChanged += (_, _) => PlaceComments();
                    _overlay.Children.Insert(0, card);
                }
                var r = _surface.ToSurface(page, at.OnPage);
                wanted.Add((card, r.Y - 8, _surface.RectOf(page).Right + 16, t.Id == _chosenComment));
            }
        if (_draft is not null && l.CaretAt(_draftRange.End) is { } d && d.Page < _surface.Stack.Count) wanted.Add((_draft, _surface.ToSurface(d.Page, d.OnPage).Y - 8, _surface.RectOf(d.Page).Right + 16, true));
        if (wanted.Count == 0) return;
        wanted.Sort(static (a, b) => a.Y.CompareTo(b.Y));
        var heights = wanted.ConvertAll(static w =>
        {
            w.Card.Measure(new Size(CommentCard.CardWidth, double.PositiveInfinity));
            return w.Card.DesiredSize.Height;
        });
        const double gap = 8;
        // the chosen card stands exactly at its text, the others make room
        var fixedAt = Math.Max(0, wanted.FindIndex(static w => w.Chosen));
        var y = wanted.ConvertAll(static w => w.Y);
        for (var i = fixedAt + 1; i < y.Count; i++) y[i] = Math.Max(y[i], y[i - 1] + heights[i - 1] + gap);
        for (var i = fixedAt - 1; i >= 0; i--) y[i] = Math.Min(y[i], y[i + 1] - heights[i] - gap);
        for (var i = 0; i < wanted.Count; i++)
        {
            Canvas.SetLeft(wanted[i].Card, Math.Round(wanted[i].X));
            Canvas.SetTop(wanted[i].Card, Math.Round(y[i]));
        }
    }

    private void PaintCommentAreas(DrawingContext dc, PageLayout page, Skin skin)
    {
        if (!HasCommentColumn || Layout is not { } l || l.Document != Document) return;
        var tint = Skin.ColorOf(skin.Warning);
        foreach (var t in _threads)
        {
            if (t.Resolved && t.Id != _chosenComment) continue;
            Tint(t.Range, t.Id == _chosenComment);
        }
        if (_draft is not null) Tint(_draftRange, true);

        void Tint(DocRange range, bool strong)
        {
            var b = Skin.Solid(Color.FromArgb(strong ? (byte)0x5A : (byte)0x2C, tint.R, tint.G, tint.B));
            foreach (var r in l.Cover(range.Start, range.End, page.Index, page.Index)) In(dc, r.Line.Paragraph, () => dc.DrawRectangle(b, null, r.Bounds));
        }
    }

    /// <summary>The comment the caret is in.</summary>
    private void ChooseComment()
    {
        var at = Editor.Caret;
        var id = -1;
        foreach (var t in _threads)
            if (t.Range.Story == at.Story && at >= t.Range.Start && at <= t.Range.End) id = t.Id;
        SetChosen(id);
    }

    private void SetChosen(int id)
    {
        if (id == _chosenComment) return;
        // while an answer is being written the card stays open
        if (_cards.TryGetValue(_chosenComment, out var was))
        {
            if (was.IsKeyboardFocusWithin && id < 0) return;
            was.IsChosen = false;
        }
        _chosenComment = id;
        if (_cards.TryGetValue(id, out var now)) now.IsChosen = true;
        _surface.RedrawOver();
        PlaceComments();
    }

    // ───────────── what the cards and the ribbon do ─────────────

    void CommentCard.ICommentActions.Choose(int id)
    {
        if (_threads.FirstOrDefault(t => t.Id == id) is not { } thread) return;
        SetChosen(id);
        Select(new DocRange(thread.Range.Start, thread.Range.End));
    }

    void CommentCard.ICommentActions.Reply(int id, string text) => Signed(() => ChangeComments(() => Editor.ReplyToComment(id, text, _services.Author(), _services.Initials)));

    private async void Signed(Action write)
    {
        if (await _services.Sign() && !_disposed) write();
    }

    void CommentCard.ICommentActions.Change(int id, string text) => ChangeComments(() => Editor.EditComment(id, text));

    void CommentCard.ICommentActions.Resolve(int id, bool resolved) => ChangeComments(() => Editor.ResolveComment(id, resolved));

    void CommentCard.ICommentActions.Delete(int id) => ChangeComments(() => Editor.DeleteComment(id));

    void CommentCard.ICommentActions.FinishDraft(string? text)
    {
        if (_draft is null) return;
        _overlay.Children.Remove(_draft);
        _draft = null;
        if (text is not null)
        {
            Select(_draftRange);
            ChangeComments(() => Editor.AddComment(text, _services.Author(), _services.Initials));
        }
        else UpdateComments();
        _surface.RedrawOver();
        FocusDocument();
    }

    private void ChangeComments(Action change)
    {
        if (!Writable()) return;
        change();
        UpdateComments();
        FocusDocument();
    }

    /// <summary>Opens an empty card for the selection (or the word at the caret).</summary>
    public void StartComment()
    {
        if (Writable() && _draft is null) Signed(BeginDraft);
    }

    private void BeginDraft()
    {
        if (_draft is not null) return;
        var r = Editor.Selection;
        if (r.IsEmpty)
        {
            var (a, b) = TextNavigator.WordAt(Document.ParagraphAt(r.Focus).Text, r.Focus.Offset);
            r = new DocRange(r.Focus.At(a), r.Focus.At(b));
        }
        if (r.Story.Kind is not (StoryKind.Body or StoryKind.Footnote or StoryKind.Endnote))
        {
            _services.Notify(Labels[r.Story.Kind == StoryKind.TextBox ? "comment.notInBox" : "comment.notHere"], true);
            return;
        }
        if (!_options.Comments) Change(_options with { Comments = true });
        _draftRange = new DocRange(r.Start, r.End);
        _draft = CommentCard.Draft(_services.Author(), _services.Initials, Labels, this);
        _draft.SizeChanged += (_, _) => PlaceComments();
        _overlay.Children.Add(_draft);
        UpdateComments();
        _surface.RedrawOver();
        _draft.FocusField();
    }

    /// <summary>To the next (+1) or previous comment.</summary>
    private void StepComment(int by)
    {
        if (_threads.Count == 0) return;
        var at = Editor.Caret;
        var here = _threads.FindIndex(t => t.Id == _chosenComment);
        var i = here >= 0 ? here + by : by > 0 ? _threads.FindIndex(t => t.Range.Story == at.Story && t.Range.Start > at) : _threads.FindLastIndex(t => t.Range.Story == at.Story && t.Range.Start < at);
        var next = _threads[(i + _threads.Count) % _threads.Count];
        GoTo(new DocRange(next.Range.Start));
        SetChosen(next.Id);
    }

    private void DeleteAllComments() => ChangeComments(() => Editor.Group(EditKind.Comment, () =>
    {
        foreach (var t in _threads) Editor.DeleteComment(t.Id);
    }));
}
