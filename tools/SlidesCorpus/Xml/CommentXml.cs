using System.Text;

namespace SlidesCorpus.Xml;

/// <summary>Writes comments in both kinds: the classic list and the threads of newer versions.</summary>
public static class CommentXml
{
    private const string Time = "2026-12-{0:00}T{1:00}:15:00.000";

    private static string Initials(string name) => string.Concat(name.Split(' ').Select(w => w[0]));

    private static string AuthorId(int index) => $"{{A1B2C3D4-0000-4000-8000-00000000000{index + 1}}}";

    public static string ClassicAuthors(Deck deck) => $"{Ns.Head}<p:cmAuthorLst {Ns.Apr}>" + string.Concat(deck.Authors.Select((a, i) =>
        $"<p:cmAuthor id=\"{i + 1}\" name=\"{a}\" initials=\"{Initials(a)}\" lastIdx=\"{deck.Slides.Sum(s => s.Comments.Sum(c => (c.Author == i ? 1 : 0) + c.Replies.Count(r => r.Author == i)))}\" clrIdx=\"{i}\">{(deck.Legacy ? "" : $"<p:extLst><p:ext uri=\"{{19B8F6BF-5375-455C-9EA6-DF929625EA0E}}\"><p15:presenceInfo xmlns:p15=\"{Ns.P15}\" userId=\"{a}\" providerId=\"None\"/></p:ext></p:extLst>")}</p:cmAuthor>")) + "</p:cmAuthorLst>";

    public static string Classic(Deck deck, Slide slide, int slideIndex)
    {
        var used = new int[deck.Authors.Length];
        foreach (var before in deck.Slides.Take(slideIndex))
            foreach (var c in before.Comments) { used[c.Author]++; foreach (var r in c.Replies) used[r.Author]++; }
        var sb = new StringBuilder($"{Ns.Head}<p:cmLst {Ns.Apr}>");
        var hour = 8;
        void Write(int author, string text, double x, double y, string more)
        {
            sb.Append($"<p:cm authorId=\"{author + 1}\" dt=\"{string.Format(Time, 10 + slideIndex, hour++)}\" idx=\"{++used[author]}\"><p:pos x=\"{(int)(x * 8)}\" y=\"{(int)(y * 8)}\"/><p:text>{Xt.Esc(text)}</p:text>");
            if (!deck.Legacy) sb.Append($"<p:extLst><p:ext uri=\"{{C676402C-5697-4E1C-873F-D02D1690AC5C}}\"><p15:threadingInfo xmlns:p15=\"{Ns.P15}\" timeZoneBias=\"-60\">{more}</p15:threadingInfo></p:ext></p:extLst>");
            sb.Append("</p:cm>");
        }
        foreach (var c in slide.Comments)
        {
            Write(c.Author, c.Text, c.X, c.Y, "");
            var parent = $"<p15:parentCm authorId=\"{c.Author + 1}\" idx=\"{used[c.Author]}\"/>";
            foreach (var (author, text) in c.Replies) Write(author, text, c.X, c.Y, parent);
        }
        return sb.Append("</p:cmLst>").ToString();
    }

    public static string ModernAuthors(Deck deck) => $"{Ns.Head}<p188:authorLst xmlns:a=\"{Ns.A}\" xmlns:r=\"{Ns.R}\" xmlns:p188=\"{Ns.P188}\">" + string.Concat(deck.Authors.Select((a, i) =>
        $"<p188:author id=\"{AuthorId(i)}\" name=\"{a}\" initials=\"{Initials(a)}\" userId=\"{a}\" providerId=\"None\"/>")) + "</p188:authorLst>";

    public static string Modern(Deck deck, Slide slide, int slideId)
    {
        const string pc = "xmlns:pc=\"http://schemas.microsoft.com/office/powerpoint/2013/main/command\"";
        static string Body(string text) => $"<p188:txBody><a:bodyPr/><a:lstStyle/>{string.Concat(text.Split('\n').Select(t => $"<a:p><a:r><a:rPr lang=\"{Txt.Lang}\"/><a:t>{Xt.Esc(t)}</a:t></a:r></a:p>"))}</p188:txBody>";
        var sb = new StringBuilder($"{Ns.Head}<p188:cmLst xmlns:a=\"{Ns.A}\" xmlns:r=\"{Ns.R}\" xmlns:p188=\"{Ns.P188}\">");
        var hour = 8;
        foreach (var c in slide.Comments)
        {
            sb.Append($"<p188:cm id=\"{deck.NewGuid()}\" authorId=\"{AuthorId(c.Author)}\"{(c.Resolved ? " status=\"resolved\"" : "")} created=\"{string.Format(Time, 12, hour++)}\"{(c.Resolved ? " complete=\"100000\"" : "")}>");
            var place = $"<pc:docMk {pc}/><pc:sldMk {pc} cId=\"{slide.CreationValue}\" sldId=\"{slideId}\"/>";
            sb.Append(c.Shape == 0 ? $"<pc:sldMkLst {pc}><pc:docMk/><pc:sldMk cId=\"{slide.CreationValue}\" sldId=\"{slideId}\"/></pc:sldMkLst>"
                : $"<ac:deMkLst xmlns:ac=\"http://schemas.microsoft.com/office/drawing/2013/main/command\">{place}<ac:spMk id=\"{c.Shape}\" creationId=\"{slide.Guids[c.Shape]}\"/></ac:deMkLst>");
            if (c.Replies.Length > 0) sb.Append("<p188:replyLst>").Append(string.Concat(c.Replies.Select(r => $"<p188:reply id=\"{deck.NewGuid()}\" authorId=\"{AuthorId(r.Author)}\" created=\"{string.Format(Time, 13, hour++)}\">{Body(r.Text)}</p188:reply>"))).Append("</p188:replyLst>");
            sb.Append(Body(c.Text)).Append("</p188:cm>");
        }
        return sb.Append("</p188:cmLst>").ToString();
    }
}
