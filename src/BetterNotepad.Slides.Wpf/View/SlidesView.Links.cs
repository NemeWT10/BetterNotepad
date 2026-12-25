using System.Windows;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View.Objects;

namespace BetterNotepad.Slides.Wpf.View;

// Links of text and of whole objects: to addresses, to slides, to the next or first one.
public sealed partial class SlidesView
{
    private static readonly string[] Jumps = ["next", "previous", "first", "last"];

    /// <summary>The link at the caret, or of the selected shape.</summary>
    private LinkSpec? LinkHere
    {
        get
        {
            if (Editor.Selection.Text is { } t && Editor.TextOf(t.Text) is { } body && t.Start.Paragraph < body.Paragraphs.Length)
            {
                var p = body.Paragraphs[t.Start.Paragraph];
                return LinkAt(t.Text.Page, p, t.IsEmpty ? t.Start.Offset : t.Start.Offset + 1);
            }
            return OnlyShape is { Click: { } link } && Front is { } page ? Editor.LinkOf(page.Part, link) : null;
        }
    }

    private LinkSpec? LinkAt(string page, TextParagraph p, int offset) => p.Length == 0 ? null : p.PropsAt(Math.Clamp(offset - 1, 0, p.Length - 1)).Values.Click is { } link ? Editor.LinkOf(page, link) : null;

    private void ConnectLinks(RibbonCommands c)
    {
        Open("slides.link", AskLink, () => Editor.Selection.Text is not null || OnlyShape is not null);
        c.Add("slides.link.open", () => { if (LinkHere is { } l) Follow(l); }, () => LinkHere is not null);
        Act("slides.link.remove", () => Editor.SetLink(null), () => LinkHere is not null);
    }

    private void AskLink()
    {
        var now = LinkHere;
        var selected = Editor.Selection.Text is { IsEmpty: false } t && t.Start.Paragraph == t.End.Paragraph && Editor.TextOf(t.Text) is { } body ? body.Paragraphs[t.Start.Paragraph].Text[t.Start.Offset..t.End.Offset] : null;
        // a caret alone has no text to carry the link: it is asked for
        var asksText = Editor.Selection.Text is { IsEmpty: true } && now is null;
        var slides = Document.Slides.Select((s, i) => $"{Document.NumberOf(i)}. {TitleOf(s)}").ToList();
        var address = new List<FormField> { new FormText("address", Labels["link.address"], now?.Address ?? (selected is not null && Uri.IsWellFormedUriString(selected, UriKind.Absolute) ? selected : "")) };
        var places = new FormChoice("jump", Labels["link.place"], [Labels["link.slide"], .. Jumps.Select(j => Labels["link." + j])], now?.Jump is { } jump ? Array.IndexOf(Jumps, jump) + 1 : 0);
        var number = new FormNumber("slide", Labels["link.number"], now?.Slide is { } s ? Document.NumberOf(Document.Slides.ToList().FindIndex(x => x.Part == s)) : Document.NumberOf(0), RibbonUnit.None, Document.NumberOf(0), Document.NumberOf(Math.Max(0, Document.Slides.Length - 1)));
        OpenForm(new FormSpec(Labels["link.title"], asksText ? [new FormText("text", Labels["link.text"])] : [], Labels["ok"], v => Edit(() => Editor.SetLink(LinkOf(v), asksText ? (string)v["text"] is { Length: > 0 } x ? x : null : null)))
        {
            Pages = [new FormPage(Labels["link.web"], address), new FormPage(Labels["link.inside"], [places, number])], Page = now is { Slide: not null } or { Jump: not null } ? 1 : 0,
            Check = v => LinkOf(v) is { Address: "" } ? Labels["link.empty"] : null, Other = now is null ? null : (Labels["slides.link.remove"], () => Edit(() => Editor.SetLink(null))),
        });

        LinkSpec LinkOf(IReadOnlyDictionary<string, object> v)
        {
            // an address wins: the second page always has values
            var a = ((string)v["address"]).Trim();
            if (a.Length > 0 && a != (now?.Address ?? "") || now is null && a.Length > 0) return new LinkSpec { Address = Whole(a) };
            var choice = (int)v["jump"];
            if (a.Length > 0) return new LinkSpec { Address = Whole(a) };
            if (choice > 0) return new LinkSpec { Jump = Jumps[choice - 1] };
            var index = (int)Math.Round((double)v["slide"]) - Document.NumberOf(0);
            return index >= 0 && index < Document.Slides.Length ? new LinkSpec { Slide = Document.Slides[index].Part } : new LinkSpec { Address = "" };
        }
    }

    /// <summary>"example.com" and "anna@example.com" as somebody types them.</summary>
    internal static string Whole(string address) => address.Contains("://", StringComparison.Ordinal) || address.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase) || address.StartsWith('\\') || address.Length > 1 && address[1] == ':' ? address
        : address.Contains('@') && !address.Contains('/') ? "mailto:" + address : "https://" + address;

    internal string TitleOf(Slide s) => s.Shapes.OfType<AutoShape>().FirstOrDefault(static x => x.Placeholder?.IsTitle == true)?.Text?.PlainText.Replace('\n', ' ').Trim() is { Length: > 0 } t ? t : Labels["slide.untitled"];

    /// <summary>The link under the pointer: of the letters first, then of the object.</summary>
    private LinkSpec? LinkUnder(ShapeHit hit, Point page)
    {
        if (_scene is not { } scene) return null;
        var text = hit.Piece.Shape switch { AutoShape { Text: not null } s => new TextRef(scene.Page.Part, s.Id), TableShape t when CellAt(t.Id, page) is { } c => new TextRef(scene.Page.Part, t.Id, c.Row, c.Column), _ => (TextRef?)null };
        if (text is { } r && IsOnText(hit) && TextAt(r, page) is { } at && Editor.TextOf(r) is { } body && at.Position.Paragraph < body.Paragraphs.Length && LinkAt(r.Page, body.Paragraphs[at.Position.Paragraph], at.Position.Offset) is { } inText) return inText;
        return hit.Piece.Shape.Click is { } link ? Editor.LinkOf(scene.Page.Part, link) : null;
    }

    /// <summary>Ctrl + click.</summary>
    private bool FollowLink(ShapeHit hit, Point page)
    {
        if (LinkUnder(hit, page) is not { } link) return false;
        Follow(link);
        return true;
    }

    private void Follow(LinkSpec link)
    {
        if (link.Slide is { } part) Editor.SelectPage(part);
        else if (link.Jump is { } jump) GoToSlide(jump switch { "first" => 0, "last" => Document.Slides.Length - 1, "previous" => Math.Max(0, FrontIndex - 1), "next" => Math.Min(Document.Slides.Length - 1, FrontIndex + 1), _ => FrontIndex });
        else if (link.Address is { Length: > 0 } address) _services.OpenLink(address);
    }
}
