using System.Globalization;
using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;

namespace BetterNotepad.Slides.Writing;

/// <summary>Writes comments of both kinds.</summary>
internal static class CommentXml
{
    public static string Write(SlideComment c, Slide slide) => c.Modern ? Modern(c, slide) : Old(c);

    private static string Modern(SlideComment c, Slide slide)
    {
        const string pc = "xmlns:pc=\"http://schemas.microsoft.com/office/powerpoint/2013/main/command\"";
        var creation = slide.Element.Path("p:cSld", "p:extLst")?.Descendant("p14:creationId")?["val"] ?? "0";
        var place = string.Create(CultureInfo.InvariantCulture, $"<pc:docMk {pc}/><pc:sldMk {pc} cId=\"{creation}\" sldId=\"{slide.Id}\"/>");
        var sb = new StringBuilder($"<p188:cm id=\"{XmlText.Attr(c.Id)}\" authorId=\"{XmlText.Attr(c.AuthorId)}\"");
        if (c.Resolved) sb.Append(" status=\"resolved\"");
        sb.Append(" created=\"").Append(Time(c.Time)).Append("\">");
        if (c.Shape is { } shape && slide.Find(shape) is { } s)
        {
            var id = Shape.NamesOf(s.Element)?.Child("a:extLst")?.Descendant("a16:creationId")?["id"] ?? "{00000000-0000-0000-0000-000000000000}";
            sb.Append(CultureInfo.InvariantCulture, $"<ac:deMkLst xmlns:ac=\"http://schemas.microsoft.com/office/drawing/2013/main/command\">{place}<ac:spMk id=\"{shape}\" creationId=\"{id}\"/></ac:deMkLst>");
        }
        else sb.Append("<pc:sldMkLst ").Append(pc).Append('>').Append(place).Append("</pc:sldMkLst>");
        if (c.Position is { } at) sb.Append(CultureInfo.InvariantCulture, $"<p188:pos x=\"{at.X}\" y=\"{at.Y}\"/>");
        if (!c.Replies.IsEmpty)
        {
            sb.Append("<p188:replyLst>");
            foreach (var r in c.Replies) sb.Append($"<p188:reply id=\"{XmlText.Attr(r.Id)}\" authorId=\"{XmlText.Attr(r.AuthorId)}\" created=\"{Time(r.Time)}\">{Body(r.Text)}</p188:reply>");
            sb.Append("</p188:replyLst>");
        }
        return sb.Append(Body(c.Text)).Append("</p188:cm>").ToString();

        static string Body(string text) => "<p188:txBody><a:bodyPr/><a:lstStyle/>" + string.Concat(text.Replace("\r\n", "\n", StringComparison.Ordinal).Split('\n').Select(static l =>
            l.Length == 0 ? "<a:p/>" : "<a:p><a:r><a:rPr/><a:t>" + XmlText.Content(l) + "</a:t></a:r></a:p>")) + "</p188:txBody>";
    }

    private static string Old(SlideComment c)
    {
        var (x, y) = c.Position ?? (0, 0);
        var pos = (X: (int)Math.Round(x / PresentationReader.OldCommentUnit), Y: (int)Math.Round(y / PresentationReader.OldCommentUnit));
        var sb = new StringBuilder(One(c.AuthorId, c.Time, c.Index, c.Text, null));
        foreach (var r in c.Replies)
        {
            var index = r.Id[(r.Id.LastIndexOf('.') + 1)..];
            sb.Append(One(r.AuthorId, r.Time, int.TryParse(index, NumberStyles.None, CultureInfo.InvariantCulture, out var n) ? n : 0, r.Text, $"<p15:parentCm authorId=\"{XmlText.Attr(c.AuthorId)}\" idx=\"{c.Index.ToString(CultureInfo.InvariantCulture)}\"/>"));
        }
        return sb.ToString();

        string One(string author, DateTime? time, int index, string text, string? parent) => string.Create(CultureInfo.InvariantCulture,
            $"<p:cm authorId=\"{XmlText.Attr(author)}\" dt=\"{Time(time)}\" idx=\"{index}\"><p:pos x=\"{pos.X}\" y=\"{pos.Y}\"/><p:text>{XmlText.Content(text)}</p:text><p:extLst><p:ext uri=\"{{C676402C-5697-4E1C-873F-D02D1690AC5C}}\"><p15:threadingInfo xmlns:p15=\"http://schemas.microsoft.com/office/powerpoint/2012/main\" timeZoneBias=\"0\">{parent}</p15:threadingInfo></p:ext></p:extLst></p:cm>");
    }

    private static string Time(DateTime? t) => (t ?? DateTime.Now).ToString("yyyy-MM-dd'T'HH:mm:ss.fff", CultureInfo.InvariantCulture);
}
