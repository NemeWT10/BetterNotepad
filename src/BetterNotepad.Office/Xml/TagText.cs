using System.Text.RegularExpressions;

namespace BetterNotepad.Office.Xml;

/// <summary>Changes single attributes in the text of an element; everything else of it stays letter for letter.</summary>
internal static partial class TagText
{
    [GeneratedRegex("""\s+xmlns(?::[\w.-]+)?\s*=\s*(?:"[^"]*"|'[^']*')""")]
    private static partial Regex Declaration();

    /// <summary>One past the ">" of the start tag an element begins with.</summary>
    public static int EndOfStart(string xml)
    {
        var quote = '\0';
        for (var i = 0; i < xml.Length; i++)
        {
            var c = xml[i];
            if (quote != 0)
            {
                if (c == quote) quote = '\0';
            }
            else if (c is '"' or '\'') quote = c;
            else if (c == '>') return i + 1;
        }
        return xml.Length;
    }

    /// <summary>An attribute without a prefix of the element <paramref name="xml"/> starts with; null takes it out.</summary>
    public static string Set(string xml, string name, string? value)
    {
        var end = EndOfStart(xml);
        var old = Regex.Match(xml[..end], $"""\s+{Regex.Escape(name)}\s*=\s*(?:"[^"]*"|'[^']*')""");
        var now = value is null ? "" : $" {name}=\"{XmlText.Attr(value)}\"";
        if (old.Success) return string.Concat(xml.AsSpan(0, old.Index), now, xml.AsSpan(old.Index + old.Length));
        if (value is null) return xml;
        var at = xml[end - 2] == '/' ? end - 2 : end - 1;
        while (char.IsWhiteSpace(xml[at - 1])) at--;
        return string.Concat(xml.AsSpan(0, at), now, xml.AsSpan(at));
    }

    /// <summary>The namespace declarations that are in force inside an element, as attributes of one start tag.</summary>
    public static string DeclarationsFor(string source, XElem root, XElem inner)
    {
        var all = new Dictionary<string, string>(StringComparer.Ordinal);
        for (XElem? e = root; e is not null; e = ReferenceEquals(e, inner) ? null : e.Children.FirstOrDefault(c => c.Start <= inner.Start && c.End >= inner.End))
            foreach (Match m in Declaration().Matches(source[e.Start..e.ContentStart])) all[m.Value[..m.Value.IndexOf('=')].Trim()] = m.Value;
        return string.Concat(all.Values);
    }
}
