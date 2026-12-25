using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;
using Grid = System.Windows.Controls.Grid;
using BetterNotepad.Word.Wpf.View.Parts;

namespace BetterNotepad.Word.Wpf.View;

// Links with their card, jumps between a note and its number, headers and footers.
public sealed partial class WordView
{
    private Border? _linkCard;
    private DocRange _linkCardFor;
    private DispatcherTimer? _linkDelay;
    private DocPosition? _beforeHeader;

    // ───────────── links ─────────────

    private LinkInfo? LinkUnder(HitResult hit) => hit.Kind == HitKind.Text && hit.Character >= 0 && Document.IsValid(hit.Position) ? InsideLink(hit.Position.At(hit.Character)) : null;

    /// <summary>The link around a character; its edges alone do not count.</summary>
    private LinkInfo? InsideLink(DocPosition character)
    {
        // most paragraphs have no links: nothing is read for them
        if (!Array.Exists(Document.ParagraphAt(character).Marks, static m => m.Mark.Kind is MarkKind.LinkStart or MarkKind.FieldStart)) return null;
        return Editor.LinkAt(character) is { } l && character >= l.Range.Start && character < l.Range.End ? l : null;
    }

    /// <summary>Ctrl+click: web addresses open outside, bookmarks (and lines of a table of contents) are jumped to.</summary>
    private bool FollowLink(HitResult hit)
    {
        if (LinkUnder(hit) is not { } link) return false;
        Follow(link);
        return true;
    }

    private void Follow(LinkInfo link)
    {
        HideLinkCard();
        if (link.Address is { Length: > 0 } address)
        {
            _services.OpenLink(link.Bookmark is { Length: > 0 } part ? address + "#" + part : address);
            return;
        }
        if (link.Bookmark is null) return;
        if (link.Bookmark == "_top") GoTo(Document.Start(StoryId.Body));
        else if (Editor.Bookmarks(hidden: true).FirstOrDefault(b => string.Equals(b.Name, link.Bookmark, StringComparison.OrdinalIgnoreCase)) is { } mark)
        {
            GoTo(mark.Start);
            RevealTop(mark.Start);
        }
        else _services.Notify(Labels["link.lost"], true);
    }

    private void HoverLink(LinkInfo? link, int page, HitResult hit)
    {
        if (link is null)
        {
            // the way from the text to the card leads through empty space
            if (_linkCard is null || !_linkCard.IsMouseOver) HideLinkCard();
            return;
        }
        if (_linkCard is not null && _linkCardFor == link.Range) return;
        HideLinkCard();
        _linkCardFor = link.Range;
        _linkDelay = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromMilliseconds(420) };
        _linkDelay.Tick += (_, _) =>
        {
            _linkDelay?.Stop();
            _linkDelay = null;
            ShowLinkCard(link, page);
        };
        _linkDelay.Start();
    }

    internal void ShowLinkCard(LinkInfo link, int page)
    {
        if (Layout is not { } l || !Document.IsValid(link.Range.Start) || l.CaretAt(link.Range.Start, false, page) is not { } at || at.Page >= _surface.Stack.Count) return;
        var text = link.Address ?? (link.Bookmark is { } b ? b.StartsWith('_') ? Labels["link.inside"] : "# " + b : "");
        var row = new StackPanel { Orientation = Orientation.Horizontal };
        var address = Look.Text(text, Txt.Label, "Brush.AccentText");
        address.MaxWidth = 330;
        address.TextTrimming = TextTrimming.CharacterEllipsis;
        var open = Look.Row(address, () => Follow(link));
        open.ToolTip = link.Tip ?? Labels["link.open"];
        row.Children.Add(open);
        if (CanEdit)
        {
            row.Children.Add(Look.Line(true));
            row.Children.Add(Look.Tool("picture.edit", Labels["link.edit"], () =>
            {
                HideLinkCard();
                Select(new DocRange(link.Range.Start));
                OpenLinkForm();
            }, 28));
            row.Children.Add(Look.Tool("eraser", Labels["link.remove"], () =>
            {
                HideLinkCard();
                Select(new DocRange(link.Range.Start.At(Math.Min(link.Range.Start.Offset + 1, link.Range.End.Offset))));
                Edit(Editor.RemoveLink);
                FocusDocument();
            }, 28));
        }
        _linkCard = Look.Panel(row, 3, 9);
        _linkCard.MouseLeave += (_, _) => HideLinkCard();
        var r = _surface.ToSurface(at.Page, at.OnPage);
        _linkCard.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
        var y = r.Bottom + 3;
        if (y + _linkCard.DesiredSize.Height > _surface.ActualHeight - 4) y = r.Top - _linkCard.DesiredSize.Height - 3;
        Canvas.SetLeft(_linkCard, Math.Round(Math.Clamp(r.X, 4, Math.Max(4, _surface.ActualWidth - _linkCard.DesiredSize.Width - 4))));
        Canvas.SetTop(_linkCard, Math.Round(y));
        _overlay.Children.Add(_linkCard);
        ViewMotion.Appear(_linkCard, rise: 4, ms: 160);
    }

    private void HideLinkCard()
    {
        _linkDelay?.Stop();
        _linkDelay = null;
        if (_linkCard is null) return;
        _overlay.Children.Remove(_linkCard);
        _linkCard = null;
    }

    // ───────────── notes ─────────────

    /// <summary>From the number in the text to the note, and back.</summary>
    private void JumpNote(HitResult? hit = null)
    {
        if (hit?.Object is { Object: NoteReference n })
        {
            var note = n.Endnote ? StoryId.Endnote(n.Id) : StoryId.Footnote(n.Id);
            if (Document.Get(note) is null) return;
            GoTo(Document.End(note));
            return;
        }
        var story = hit?.Position.Story ?? Editor.Caret.Story;
        if (Editor.PlaceOfNote(story) is { } at) GoTo(at.At(at.Offset + 1));
        else if (story.Kind != StoryKind.Body) GoTo(Document.Start(StoryId.Body));
    }

    /// <summary>The next note number after the caret; from a note back to the text.</summary>
    private void StepNote()
    {
        if (Around != StoryKind.Body)
        {
            JumpNote();
            return;
        }
        var from = Document.Outside(Editor.Caret);
        DocPosition? first = null;
        foreach (var (path, p) in Document.Paragraphs(StoryId.Body))
            foreach (var o in p.Objects)
            {
                if (o.Object is not NoteReference) continue;
                var at = new DocPosition(StoryId.Body, path, o.Offset + 1);
                first ??= at;
                if (at <= from) continue;
                GoTo(at);
                return;
            }
        if (first is { } f) GoTo(f);
    }

    private void InsertNote(bool endnote)
    {
        if (!Writable()) return;
        if (Editor.Caret.Story.Kind != StoryKind.Body)
        {
            _services.Notify(Labels["note.notHere"], true);
            return;
        }
        Edit(() => Editor.InsertNote(endnote));
    }

    // ───────────── headers and footers ─────────────

    /// <summary>Puts the caret into the header or footer of a page; an empty one is made when there is none.</summary>
    internal void OpenHeader(int page, bool footer)
    {
        _host.WaitForPages();
        if (page < 0 || page >= _host.Pages.Count) return;
        var p = _host.Pages[page];
        var have = (footer ? p.Footer : p.Header) is { } shown && Document.Get(shown) is not null ? shown : (StoryId?)null;
        if (have is null && !Writable()) return;
        if (Around == StoryKind.Body) _beforeHeader = Editor.Caret;
        _page = page;
        if (have is { } story) Select(new DocRange(Document.Start(story)));
        else
        {
            var kind = p.HeaderKind switch { "first" => HeaderKind.First, "even" => HeaderKind.Even, _ => HeaderKind.Default };
            var at = p.FirstBlock < Document.Body.Blocks.Length ? new DocPosition(StoryId.Body, BlockPath.Of(p.FirstBlock), 0) : (DocPosition?)null;
            Editor.EditHeader(kind, footer, at);
            _page = page;
        }
        FollowCaret();
        _surface.RedrawOver();
    }

    /// <summary>Back to the text: to where the click was, or where the caret came from.</summary>
    internal void LeaveHeader(DocPosition? to = null)
    {
        if (!InHeader) return;
        var back = to ?? _beforeHeader ?? (_page < _host.Pages.Count ? new DocPosition(StoryId.Body, BlockPath.Of(_host.Pages[_page].FirstBlock), 0) : Document.Start(StoryId.Body));
        _beforeHeader = null;
        Select(new DocRange(back));
        FollowCaret();
        _surface.RedrawOver();
    }

    /// <summary>The kind and section of the header the caret is in.</summary>
    private (int Section, HeaderKind Kind, bool Footer)? HeaderHere()
    {
        var story = Document.Outside(Editor.Caret.Story);
        if (story.Kind is not (StoryKind.Header or StoryKind.Footer) || _page >= _host.Pages.Count) return null;
        var p = _host.Pages[_page];
        return (p.SectionIndex, p.HeaderKind switch { "first" => HeaderKind.First, "even" => HeaderKind.Even, _ => HeaderKind.Default }, story.Kind == StoryKind.Footer);
    }

    /// <summary>The header of the first page of the section before (−1) or after (+1).</summary>
    private void StepSection(int by)
    {
        if (HeaderHere() is not { } h) return;
        for (var i = 0; i < _host.Pages.Count; i++)
            if (_host.Pages[i].SectionIndex == h.Section + by)
            {
                OpenHeader(i, h.Footer);
                return;
            }
    }
}
