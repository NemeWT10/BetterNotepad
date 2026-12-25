using System.Text;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Slides.Model;

/// <summary>Writes parsed elements as text again, for pieces that are put together from several places (their source text is another one).</summary>
internal static class XmlWriting
{
    public static string Write(XElem e)
    {
        var sb = new StringBuilder();
        Write(sb, e);
        return sb.ToString();
    }

    private static void Write(StringBuilder sb, XElem e)
    {
        sb.Append('<').Append(e.Name);
        foreach (var a in e.Attrs) sb.Append(' ').Append(a.Name).Append("=\"").Append(XmlText.Attr(a.Value)).Append('"');
        if (e.Children.Count == 0 && e.Text.Length == 0)
        {
            sb.Append("/>");
            return;
        }
        sb.Append('>');
        if (e.Children.Count == 0) sb.Append(XmlText.Content(e.Text));
        else
            foreach (var c in e.Children) Write(sb, c);
        sb.Append("</").Append(e.Name).Append('>');
    }
}
