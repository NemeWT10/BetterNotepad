using System.Windows;
using System.Windows.Controls;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View.Panels;

/// <summary>The comments of the slide in front, with their answers; a new one is written on top.</summary>
internal sealed class CommentsPane : SidePart, CommentCard.ICommentActions
{
    private readonly SlidesView _view;
    private readonly StackPanel _cards = new() { Margin = new Thickness(14, 0, 14, 18) };
    private Slide? _shown;
    private bool _built;
    private IReadOnlyList<SlideComment> _comments = [];
    private CommentCard? _draft;

    public CommentsPane(SlidesView view)
    {
        _view = view;
        Children.Add(_cards);
    }

    public override string Title => _view.Labels["comments.title"];

    internal IEnumerable<CommentCard> Cards => _cards.Children.OfType<CommentCard>();

    public override void Refresh()
    {
        var slide = _view.FrontSlide;
        if (!_built || !ReferenceEquals(slide, _shown))
        {
            // what is being written belongs to the slide it was begun on
            if (slide?.Part != _shown?.Part) _draft = null;
            _shown = slide;
            Rebuild();
        }
        foreach (var c in Cards)
            if (c != _draft) c.IsChosen = _draft is null && IdOf(c.Id) is { } id && id == _view.ChosenComment;
    }

    /// <summary>The cards speak of numbers: the place in the list.</summary>
    private string? IdOf(int card) => card >= 0 && card < _comments.Count ? _comments[card].Id : null;

    private void Rebuild()
    {
        _built = true;
        _cards.Children.Clear();
        _comments = _shown?.Comments ?? [];
        if (_draft is not null) Add(_draft);
        // open ones first, settled ones below them
        foreach (var (c, i) in _comments.Select(static (c, i) => (c, i)).OrderBy(static x => x.c.Resolved).ThenBy(static x => x.i))
            Add(new CommentCard([Entry(i, c.AuthorId, c.Time, c.Text), .. c.Replies.Select(r => Entry(i, r.AuthorId, r.Time, r.Text))], c.Resolved, _view.IsEditable, _view.Labels, this));
        if (_cards.Children.Count > 0) return;
        var none = Look.Text(_view.Labels["comments.none"], Txt.Label, "Brush.TextDim");
        none.TextWrapping = TextWrapping.Wrap;
        none.Margin = new Thickness(0, 6, 0, 0);
        _cards.Children.Add(none);

        void Add(CommentCard card)
        {
            card.Width = double.NaN;
            card.Margin = new Thickness(0, 0, 0, 9);
            _cards.Children.Add(card);
        }

        CommentEntry Entry(int id, string author, DateTime? time, string text)
        {
            var who = _view.Editor.Presentation.Authors.FirstOrDefault(a => a.Id == author);
            return new CommentEntry(id, who?.Name ?? _view.Labels["comments.someone"], who?.Initials ?? "?", time, text);
        }
    }

    /// <summary>A card to write a new comment in.</summary>
    public void StartDraft(string author, string initials)
    {
        _draft = CommentCard.Draft(author, initials, _view.Labels, this);
        Rebuild();
        Refresh();
        Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Input, () => _draft?.FocusField());
    }

    internal bool IsWriting => _draft is not null;

    public void Choose(int id)
    {
        if (IdOf(id) is { } c) _view.ChooseComment(c);
    }

    public void Reply(int id, string text)
    {
        if (IdOf(id) is { } c && _shown is { } s) _view.WriteComment(e => e.ReplyToComment(s.Part, c, text, _view.Author, _view.Initials));
    }

    public void Change(int id, string text)
    {
        if (IdOf(id) is { } c && _shown is { } s) _view.WriteComment(e => e.EditComment(s.Part, c, text), signs: false);
    }

    public void Resolve(int id, bool resolved)
    {
        if (IdOf(id) is { } c && _shown is { } s) _view.WriteComment(e => e.ResolveComment(s.Part, c, resolved), signs: false);
    }

    public void Delete(int id)
    {
        if (IdOf(id) is { } c && _shown is { } s) _view.WriteComment(e => e.DeleteComment(s.Part, c), signs: false);
    }

    public void FinishDraft(string? text)
    {
        _draft = null;
        if (text is { Length: > 0 } && _shown is { } s) _view.AddComment(s.Part, text);
        Rebuild();
        Refresh();
        _view.FocusDocument();
    }
}
