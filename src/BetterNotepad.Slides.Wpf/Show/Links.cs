using System.Windows;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.Show;

internal enum LinkKind { None, Next, Previous, First, Last, LastViewed, End, Slide, Address, Media, Trigger }

/// <summary>Where a click on a shape or on words of a slide leads.</summary>
/// <param name="Target">The part of a slide, or an address.</param>
internal readonly record struct ShowLink(LinkKind Kind, string? Target = null)
{
    /// <summary>Reads a link; macros and programs are nothing to this app.</summary>
    public static ShowLink Of(OfficePackage package, string page, LinkTarget? link)
    {
        if (link is null) return default;
        var action = link.Action ?? "";
        var target = package.RelById(page, link.RelId);
        if (action.StartsWith("ppaction://hlinkshowjump", StringComparison.OrdinalIgnoreCase))
            return new ShowLink((action.IndexOf("jump=", StringComparison.OrdinalIgnoreCase) is >= 0 and var at ? action[(at + 5)..].ToLowerInvariant() : "") switch
            {
                "nextslide" => LinkKind.Next, "previousslide" => LinkKind.Previous, "firstslide" => LinkKind.First, "lastslide" => LinkKind.Last, "lastslideviewed" => LinkKind.LastViewed, "endshow" => LinkKind.End, _ => LinkKind.None,
            });
        if (action.StartsWith("ppaction://hlinksldjump", StringComparison.OrdinalIgnoreCase)) return target is { External: false } ? new ShowLink(LinkKind.Slide, target.Target) : default;
        if (action.StartsWith("ppaction://media", StringComparison.OrdinalIgnoreCase)) return new ShowLink(LinkKind.Media);
        if (action.Length > 0 && !action.StartsWith("ppaction://hlinkfile", StringComparison.OrdinalIgnoreCase) && !action.StartsWith("ppaction://hlinkpres", StringComparison.OrdinalIgnoreCase)) return default;
        return target is { External: true, Target.Length: > 0 } ? new ShowLink(LinkKind.Address, target.Target) : target is { Kind: "slide" } ? new ShowLink(LinkKind.Slide, target.Target) : default;
    }

    /// <summary>The link of a word under a point in the measures of the shape.</summary>
    public static LinkTarget? OfText(IShapePiece piece, Point at)
    {
        if (piece.Text is not { } flow || piece.Shape is not AutoShape { Text: { } text } || !piece.TextToShape.HasInverse) return null;
        var back = piece.TextToShape;
        back.Invert();
        var p = back.Transform(at);
        var hit = flow.HitTest(p);
        if (hit.Paragraph < 0 || hit.Paragraph >= text.Paragraphs.Length) return null;
        var paragraph = text.Paragraphs[hit.Paragraph];
        // the caret stands between two characters: one of them is under the pointer
        for (var i = Math.Max(0, hit.Offset - 1); i <= hit.Offset && i < paragraph.Length; i++)
            if (paragraph.PropsAt(i).Values.Click is { } link && flow.BoxesOf(new TextPoint(hit.Paragraph, i), new TextPoint(hit.Paragraph, i + 1)).Any(b => b.Contains(p))) return link;
        return null;
    }
}
