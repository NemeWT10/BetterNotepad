using BetterNotepad.Office.Legacy.Excel;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.ExcelBinary;

/// <summary>Texts: the shared ones of the workbook, and how a formatted one is written.</summary>
internal static class XlsbTexts
{
    public static byte[] SharedXml(byte[] data, XlsbStyles styles)
    {
        var r = new BrtReader(data);
        var items = new Utf8Xml();
        var count = 0;
        while (r.Next())
        {
            if (r.Type != Brt.SstItem) continue;
            count++;
            items.Raw("<si>"u8);
            Rich(r, items, styles);
            items.Raw("</si>"u8);
        }
        return new Utf8Xml().Raw(Utf8Xml.Head).Raw("<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" uniqueCount=\"").Int(count).Raw("\">").Raw(items.Written.Span).Raw("</sst>").ToArray();
    }

    /// <summary>A text with its fonts (flags, letters, places where another font starts) as the content of &lt;si&gt;, &lt;is&gt; or &lt;text&gt;.</summary>
    public static void Rich(BrtReader r, Utf8Xml to, XlsbStyles styles)
    {
        var flags = r.U8();
        r.Chars(out var text);
        if ((flags & 1) == 0 || r.Left < 4)
        {
            to.Letters(text);
            return;
        }
        var count = r.I32();
        if (count < 0 || count > r.Left / 4) throw new InvalidDataException("A text is cut short.");
        int from = 0, font = -1;
        for (var i = 0; i <= count; i++)
        {
            int next = i < count ? Math.Clamp(r.U16(), from, text.Length) : text.Length, nextFont = i < count ? r.U16() : -1;
            if (next > from)
            {
                to.Raw("<r>"u8);
                if (font >= 0 && styles.RunFont(font) is { Length: > 0 } look) to.Raw("<rPr>"u8).Raw(look).Raw("</rPr>"u8);
                to.Letters(text[from..next]).Raw("</r>"u8);
            }
            else if (count > 0 && text.Length == 0 && i == count) to.Letters(text);
            (from, font) = (next, nextFont);
        }
    }

    public static string CommentsXml(byte[] data, XlsbStyles styles)
    {
        var r = new BrtReader(data);
        var to = new Utf8Xml();
        to.Raw(Utf8Xml.Head).Raw("<comments xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:xr=\"http://schemas.microsoft.com/office/spreadsheetml/2014/revision\" mc:Ignorable=\"xr\"><authors>");
        var (id, open) = (Guid.Empty, false);
        while (r.Next())
        {
            switch (r.Type)
            {
                case Brt.CommentAuthor: to.Raw("<author>"u8).Text(r.Text()).Raw("</author>"u8); break;
                case Brt.BeginCommentList: to.Raw("</authors><commentList>"u8); open = true; break;
                // a conversation finds its comment by this
                case Brt.Uid: id = r.Guid(); break;
                case Brt.BeginComment when open:
                    var author = r.I32();
                    var place = BrtArea.Read(r);
                    if (r.Left >= 16 && r.Guid() is var own && own != Guid.Empty) id = own;
                    to.Raw("<comment ref=\""u8).Cell(place.Row1 & XlsXml.NewLastRow, place.Column1 & XlsXml.NewLastColumn).Raw("\" authorId=\""u8).Int(author).Raw("\" shapeId=\"0\"");
                    if (id != Guid.Empty) to.Raw($" xr:uid=\"{id.ToString("B").ToUpperInvariant()}\"");
                    to.Raw("><text>"u8);
                    id = Guid.Empty;
                    break;
                case Brt.CommentText when open: Rich(r, to, styles); break;
                case Brt.EndComment when open: to.Raw("</text></comment>"u8); break;
            }
        }
        return System.Text.Encoding.UTF8.GetString(to.Raw(open ? "</commentList></comments>"u8 : "</authors><commentList/></comments>"u8).Written.Span);
    }
}
