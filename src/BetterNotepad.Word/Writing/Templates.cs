using System.Text;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Word.Writing;

/// <summary>Empty parts for what a document did not have yet.</summary>
internal static class Templates
{
    public const string Declaration = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n";

    /// <summary>A part with nothing but its root; the prefixes most content needs are declared.</summary>
    public static string Root(string name, bool strict)
    {
        var sb = new StringBuilder(Declaration).Append('<').Append(name);
        foreach (var p in new[] { "mc", "o", "r", "m", "v", "wp14", "wp", "w10", "w", "w14", "w15", "wpg", "wps" })
            sb.Append(" xmlns:").Append(p).Append("=\"").Append((strict ? Namespaces.StrictUriOf(p) : null) ?? Namespaces.UriOf(p)).Append('"');
        return sb.Append(" mc:Ignorable=\"w14 w15 wp14\"></").Append(name).Append('>').ToString();
    }

    /// <summary>footnotes.xml or endnotes.xml with the two separator lines Word expects.</summary>
    public static string Notes(string element, bool strict)
    {
        const string p = "<w:p><w:pPr><w:spacing w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr><w:r>";
        var root = Root("w:" + element + "s", strict);
        return root.Insert(root.LastIndexOf("</", StringComparison.Ordinal),
            $"<w:{element} w:type=\"separator\" w:id=\"-1\">{p}<w:separator/></w:r></w:p></w:{element}><w:{element} w:type=\"continuationSeparator\" w:id=\"0\">{p}<w:continuationSeparator/></w:r></w:p></w:{element}>");
    }
}
