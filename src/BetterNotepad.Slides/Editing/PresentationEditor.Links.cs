using BetterNotepad.Office;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Editing;

// Links of texts and shapes: to addresses, to slides, to the next or last slide.
public sealed partial class PresentationEditor
{
    private const string ShowJump = "ppaction://hlinkshowjump?jump=", SlideJump = "ppaction://hlinksldjump";

    private static readonly (string Name, string Jump)[] Jumps = [("next", "nextslide"), ("previous", "previousslide"), ("first", "firstslide"), ("last", "lastslide"), ("end", "endshow"), ("viewed", "lastslideviewed")];

    /// <summary>a:hlinkClick for a page; the relationship is made there.</summary>
    private string LinkXml(string page, LinkSpec link)
    {
        var tip = link.Tip is { Length: > 0 } t ? $" tooltip=\"{XmlText.Attr(t)}\"" : "";
        if (link.Slide is { } slide) return $"<a:hlinkClick r:id=\"{XmlText.Attr(Package.AddRel(page, "slide", slide))}\" action=\"{SlideJump}\"{tip}/>";
        if (link.Jump is { } jump) return $"<a:hlinkClick r:id=\"\" action=\"{ShowJump}{Jumps.First(j => j.Name == jump).Jump}\"{tip}/>";
        return $"<a:hlinkClick r:id=\"{XmlText.Attr(Package.AddRel(page, "hyperlink", link.Address ?? "", external: true))}\"{tip}/>";
    }

    /// <summary>A link on the selected text (or the word at the caret), else on the selected shapes; null takes it off.</summary>
    /// <param name="text">What the linked text says from now on; null = as it is.</param>
    public void SetLink(LinkSpec? link, string? text = null)
    {
        var page = FrontPage;
        var xml = link is null ? null : LinkXml(page.Part, link);
        if (Selection.Text is not { } range || TextOf(range.Text) is not { } body)
        {
            ChangeShapes(SlideEditKind.Link, s => s.Change((e, x) =>
            {
                if (Shape.NamesOf(x) is { } names) e.Set(names, "a:hlinkClick", xml, Orders.Drawn);
            }), intoGroups: false);
            return;
        }
        if (range.IsEmpty) range = Around(body, range.Focus);
        // nothing to put it on: the address itself is written
        if (range.IsEmpty && link is not null) text ??= link.Address ?? link.Slide ?? link.Jump;
        if (text is not null && range.Start.Paragraph == range.End.Paragraph && body.Paragraphs[range.Start.Paragraph] is var p && p.Text[range.Start.Offset..range.End.Offset] != text)
        {
            text = Clean(text).Replace('\r', ' ');
            var props = range.IsEmpty ? TypingAt(body, range.Start) : p.PropsAt(range.Start.Offset);
            body = body.With(range.Start.Paragraph, ParagraphEdit.Insert(ParagraphEdit.Delete(p, range.Start.Offset, range.End.Offset), range.Start.Offset, text, props));
            range = new TextRange(range.Start, range.Start.At(range.Start.Offset + text.Length));
        }
        for (var i = range.Start.Paragraph; i <= range.End.Paragraph; i++)
        {
            var q = body.Paragraphs[i];
            body = body.With(i, ParagraphEdit.Map(q, i == range.Start.Paragraph ? range.Start.Offset : 0, i == range.End.Paragraph ? range.End.Offset : q.Length, r => PropsEdit.WithLink(r, xml), false));
        }
        Apply(SlideEditKind.Link, WithText(Presentation, range.Text, body), Selection with { Text = range });
    }

    /// <summary>The whole link a caret stands in, else the word around it.</summary>
    private static TextRange Around(TextBody body, TextPosition at)
    {
        var p = body.Paragraphs[at.Paragraph];
        var from = 0;
        var links = new List<(int Start, int End, LinkTarget Link)>();
        foreach (var s in p.Spans)
        {
            // spans of one link may differ in their look
            if (s.Props.Values.Click is { } link)
                if (links.Count > 0 && links[^1].End == from && links[^1].Link == link) links[^1] = links[^1] with { End = s.End };
                else links.Add((from, s.End, link));
            from = s.End;
        }
        foreach (var (start, end, _) in links)
            if (at.Offset >= start && at.Offset <= end) return new TextRange(at.At(start), at.At(end));
        var (a, b) = TextNavigator.WordAt(p.Text, at.Offset);
        return new TextRange(at.At(a), at.At(b));
    }

    /// <summary>What a link of a page means; null for one that leads nowhere we know.</summary>
    public LinkSpec? LinkOf(string page, LinkTarget? link)
    {
        if (link is null) return null;
        if (link.Action?.StartsWith(ShowJump, StringComparison.OrdinalIgnoreCase) == true) return Jumps.FirstOrDefault(j => string.Equals(j.Jump, link.Action[ShowJump.Length..], StringComparison.OrdinalIgnoreCase)).Name is { } jump ? new LinkSpec { Jump = jump, Tip = link.Tip } : null;
        if (Package.RelById(page, link.RelId) is not { } r) return null;
        return r.External ? new LinkSpec { Address = r.Target, Tip = link.Tip } : r.Kind == "slide" ? new LinkSpec { Slide = r.Target, Tip = link.Tip } : null;
    }
}
