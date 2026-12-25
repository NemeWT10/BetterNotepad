using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View.Panels;

namespace BetterNotepad.Slides.Wpf.View;

// Comments: small marks on the slide, the texts in the panel at the right. Who writes one is asked by the host.
public sealed partial class SlidesView
{
    private readonly List<(Rect Box, string Id)> _commentMarks = [];

    /// <summary>The comment that is chosen in the panel or by its mark.</summary>
    internal string? ChosenComment { get; private set; }

    internal string Author => _services.Author();

    internal string Initials => _services.Initials;

    private CommentsPane? Comments => _sidePanel?.Part as CommentsPane;

    private void ConnectComments(RibbonCommands c)
    {
        Open("slides.comment.new", StartComment, () => OnSlides);
        Act("slides.comment.delete", () =>
        {
            if (FrontSlide is { } s && ChosenComment is { } id) Editor.DeleteComment(s.Part, id);
        }, () => FrontSlide?.Comments.Any(x => x.Id == ChosenComment) == true);
        Act("slides.comment.delete.slide", () => DeleteComments([FrontSlide!]), () => FrontSlide?.Comments.Length > 0);
        Act("slides.comment.delete.all", () => DeleteComments(Document.Slides), HasComments);
        c.Add("slides.comment.next", () => StepComment(1), HasComments).Add("slides.comment.prev", () => StepComment(-1), HasComments);
        c.Toggle("slides.comment.show", () => ToggleSide(SidePane.Comments), () => _side == SidePane.Comments);

        bool HasComments() => Document.Slides.Any(static s => s.IsLoaded && s.Comments.Length > 0) || Document.Slides.Any(static s => s.Comments.Length > 0);
    }

    private async void StartComment()
    {
        if (!await _services.Sign() || _disposed || !Writable()) return;
        if (_mode == SlidesViewMode.Sorter) Mode = SlidesViewMode.Normal;
        if (!_options.Comments) Change(_options with { Comments = true });
        ShowSide(SidePane.Comments);
        Comments?.StartDraft(Author, Initials);
    }

    /// <summary>At the selected object, else in the corner of the slide.</summary>
    internal void AddComment(string slide, string text)
    {
        if (!Writable()) return;
        var shape = Editor.Selection.Page == slide ? OnlyShape : null;
        (long, long)? at = shape is not null && Editor.BoxOnPage(shape.Id) is var b ? (b.X, b.Y) : null;
        Edit(() => ChosenComment = Editor.AddComment(slide, text, Author, Initials, at, shape?.Id));
    }

    /// <summary>An answer or a change; an answer needs a name.</summary>
    internal async void WriteComment(Action<PresentationEditor> change, bool signs = true)
    {
        var made = Document;
        if (signs && !await _services.Sign() || _disposed || !Writable() || !ReferenceEquals(made, Document)) return;
        Edit(() => change(Editor));
    }

    internal void ChooseComment(string id)
    {
        ChosenComment = id;
        UpdateSide();
        _surface.RedrawTop();
        RaiseState();
    }

    private void DeleteComments(IReadOnlyList<Slide> slides) => Editor.Group(SlideEditKind.Comment, () =>
    {
        foreach (var s in slides)
            foreach (var c in s.Comments) Editor.DeleteComment(s.Part, c.Id);
    });

    private void StepComment(int by)
    {
        var all = Document.Slides.SelectMany(static s => s.Comments.Select(c => (Slide: s, Comment: c))).ToList();
        if (all.Count == 0) return;
        var now = all.FindIndex(x => x.Comment.Id == ChosenComment && x.Slide.Part == FrontSlide?.Part);
        // without a chosen one: the first behind (or the last in front of) the slide in front
        var next = now >= 0 ? now + by : by > 0 ? all.FindIndex(x => Document.IndexOf(x.Slide.Part) >= FrontIndex) : all.FindLastIndex(x => Document.IndexOf(x.Slide.Part) <= FrontIndex);
        if (now < 0 && next < 0) next = by > 0 ? 0 : all.Count - 1;
        var (slide, comment) = all[(next % all.Count + all.Count) % all.Count];
        if (_mode == SlidesViewMode.Sorter) Mode = SlidesViewMode.Normal;
        if (FrontSlide?.Part != slide.Part) Editor.SelectPage(slide.Part);
        ShowSide(SidePane.Comments);
        ChooseComment(comment.Id);
    }

    private void PaintCommentMarks(DrawingContext dc, Skin skin, TextScale scale)
    {
        _commentMarks.Clear();
        if (!_options.Comments || _mode != SlidesViewMode.Normal || FrontSlide is not { } slide) return;
        var g = _surface.Geometry;
        var corner = 0;
        foreach (var c in slide.Comments)
        {
            // settled ones only while they are chosen in the panel
            if (c.Resolved && c.Id != ChosenComment) continue;
            var at = c.Shape is { } id && FrameOf(id) is { } f ? f.ToPage.Transform(new Point(f.Width, 0)) : c.Position is { } p ? new Point(p.X / 12700.0, p.Y / 12700.0) : new Point(4 + 26 / g.Scale * corner++, 4);
            var v = g.ToView(at);
            var box = new Rect(Math.Round(v.X) - 2, Math.Max(2, Math.Round(v.Y) - 18), 22, 18);
            // several at one place stand beside each other
            while (_commentMarks.Any(m => m.Box.IntersectsWith(box))) box.X += 24;
            _commentMarks.Add((box, c.Id));
            var chosen = c.Id == ChosenComment;
            var face = new Rect(box.X + 0.5, box.Y + 0.5, box.Width - 1, box.Height - 4);
            var (fill, line) = (chosen ? skin.AccentFill : skin.Surface, skin.Pen(skin.Accent, 1.25));
            var tip = new StreamGeometry();
            using (var s = tip.Open())
            {
                s.BeginFigure(new Point(face.X + 4, face.Bottom), true, false);
                s.LineTo(new Point(face.X + 4, face.Bottom + 4), true, true);
                s.LineTo(new Point(face.X + 9, face.Bottom), true, true);
            }
            tip.Freeze();
            dc.DrawRoundedRectangle(fill, line, face, 4, 4);
            dc.DrawGeometry(fill, line, tip);
            var t = Txt.Make((c.Replies.Length + 1).ToString(Labels.Culture), 10, chosen ? skin.OnAccent : skin.Text, scale, semi: true);
            Txt.Line(dc, t, box.X + (box.Width - t.Width) / 2, face.Y + face.Height / 2, scale);
        }
    }

    private bool IsOnCommentMark(Point at) => _commentMarks.Any(m => m.Box.Contains(at));

    private bool PressCommentMark(Point at, int clicks)
    {
        if (_commentMarks.LastOrDefault(m => m.Box.Contains(at)).Id is not { } id) return false;
        ShowSide(SidePane.Comments);
        ChooseComment(id);
        return true;
    }
}
