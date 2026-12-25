using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>A piece of mixed content: either text or an element.</summary>
public readonly record struct OdfNode(string? Text, XElem? Element);

/// <summary>
/// One XML part with its text. OpenDocument mixes text and elements in one paragraph; <see cref="XElem"/> only knows the elements and where they
/// stand, so the text between them is taken from here (<see cref="Nodes"/>).
/// </summary>
public sealed class OdfXml
{
    /// <summary>Parts longer than this are refused: no document has them, a hostile archive may.</summary>
    public const int MaxLength = 1 << 29;

    private OdfXml(string source, XElem root) => (Source, Root) = (source, root);

    public string Source { get; }

    public XElem Root { get; }

    /// <summary>Reads a part. Nothing outside of it is ever looked up: a document type may be named (old files do), one with contents is refused.</summary>
    public static OdfXml Parse(byte[] bytes) => Parse(Decode(bytes));

    public static OdfXml Parse(string source) => new(source, XmlParser.Parse(source));

    /// <summary>The text of a part without a byte order mark and without the name of a document type.</summary>
    public static string Decode(ReadOnlySpan<byte> bytes)
    {
        if (bytes.Length > MaxLength) throw new ForeignException(ForeignProblem.Unsupported, "A part of the document is too large.");
        var text = bytes switch
        {
            [0xEF, 0xBB, 0xBF, ..] => Encoding.UTF8.GetString(bytes[3..]),
            [0xFF, 0xFE, ..] => Encoding.Unicode.GetString(bytes[2..]),
            [0xFE, 0xFF, ..] => Encoding.BigEndianUnicode.GetString(bytes[2..]),
            [0x3C, 0, ..] => Encoding.Unicode.GetString(bytes),
            [0, 0x3C, ..] => Encoding.BigEndianUnicode.GetString(bytes),
            _ => (IsLatin(bytes) ? Encoding.Latin1 : Encoding.UTF8).GetString(bytes),
        };
        return WithoutDocumentType(text);
    }

    private static bool IsLatin(ReadOnlySpan<byte> bytes)
    {
        var head = Encoding.Latin1.GetString(bytes[..Math.Min(bytes.Length, 120)]);
        var end = head.IndexOf("?>", StringComparison.Ordinal);
        return end > 0 && head.AsSpan(0, end).Contains("iso-8859-1", StringComparison.OrdinalIgnoreCase);
    }

    private static string WithoutDocumentType(string text)
    {
        // it can only stand before the root element
        for (var at = 0; at < text.Length;)
        {
            at = text.IndexOf('<', at);
            if (at < 0 || at + 1 >= text.Length) return text;
            if (text[at + 1] == '?') at = After("?>");
            else if (string.CompareOrdinal(text, at, "<!--", 0, 4) == 0) at = After("-->");
            else if (string.CompareOrdinal(text, at, "<!DOCTYPE", 0, 9) == 0)
            {
                var end = text.IndexOf('>', at);
                if (end < 0 || text.AsSpan(at, end - at).Contains('[')) throw new InvalidDataException("The document is damaged: a document type with contents is not allowed.");
                // blanks, so that places in the text stay
                return string.Concat(text.AsSpan(0, at), new string(' ', end + 1 - at), text.AsSpan(end + 1));
            }
            else return text;

            int After(string what) => text.IndexOf(what, at, StringComparison.Ordinal) is >= 0 and var n ? n + what.Length : text.Length;
        }
        return text;
    }

    /// <summary>The contents of an element in their order: texts and elements.</summary>
    public IEnumerable<OdfNode> Nodes(XElem e)
    {
        var at = e.ContentStart;
        foreach (var c in e.Children)
        {
            if (c.Start > at && Between(at, c.Start) is { Length: > 0 } before) yield return new OdfNode(before, null);
            yield return new OdfNode(null, c);
            at = c.End;
        }
        if (e.ContentEnd > at && Between(at, e.ContentEnd) is { Length: > 0 } rest) yield return new OdfNode(rest, null);
    }

    /// <summary>The text between two places where no element stands: comments and instructions are left out.</summary>
    private string Between(int from, int to)
    {
        var span = Source.AsSpan(from, to - from);
        if (span.IndexOf('<') < 0) return XmlText.Decode(span);
        var sb = new StringBuilder();
        while (span.IndexOf('<') is >= 0 and var tag)
        {
            sb.Append(XmlText.Decode(span[..tag]));
            span = span[tag..];
            if (span.StartsWith("<![CDATA["))
            {
                var end = span.IndexOf("]]>");
                sb.Append(span[9..end]);
                span = span[(end + 3)..];
            }
            else
            {
                var close = span.StartsWith("<!--") ? "-->" : ">";
                span = span[(span.IndexOf(close) + close.Length)..];
            }
        }
        return sb.Append(XmlText.Decode(span)).ToString();
    }

    /// <summary>An element as it stands in the file.</summary>
    public string Raw(XElem e) => Source[e.Start..e.End];

    /// <summary>All the text in an element, for names and titles: blanks as OpenDocument counts them, paragraphs on lines of their own.</summary>
    public string PlainText(XElem e)
    {
        var sb = new StringBuilder();
        var blank = true;
        Plain(e, sb, ref blank, 0);
        return sb.ToString();
    }

    private void Plain(XElem e, StringBuilder sb, ref bool blank, int depth)
    {
        if (depth > 200) return;
        foreach (var n in Nodes(e))
        {
            if (n.Text is not null)
            {
                var text = Collapse(n.Text, blank);
                sb.Append(text);
                if (text.Length > 0) blank = text[^1] == ' ';
                continue;
            }
            switch (n.Element!.Name)
            {
                case "text:s": sb.Append(' ', Math.Clamp(n.Element.Int("text:c") ?? 1, 0, 4096)); blank = false; break;
                case "text:tab": sb.Append('\t'); blank = false; break;
                case "text:line-break": sb.Append('\n'); blank = false; break;
                case "text:p" or "text:h":
                    if (sb.Length > 0 && sb[^1] != '\n') sb.Append('\n');
                    blank = true;
                    Plain(n.Element, sb, ref blank, depth + 1);
                    blank = true;
                    break;
                case "office:annotation" or "text:note" or "text:tracked-changes": break;
                default: Plain(n.Element, sb, ref blank, depth + 1); break;
            }
        }
    }

    /// <summary>
    /// Runs of blanks, tabs and line ends count as one blank, and as none after a blank or at the start of a paragraph
    /// (<paramref name="afterBlank"/>). Real ones are written as text:s, text:tab and text:line-break; a blank behind such an element counts.
    /// </summary>
    public static string Collapse(string text, bool afterBlank)
    {
        var clean = !(afterBlank && text.Length > 0 && IsBlank(text[0]));
        for (var i = 0; clean && i < text.Length; i++)
            if (text[i] is '\t' or '\r' or '\n' || (text[i] == ' ' && i > 0 && text[i - 1] == ' ')) clean = false;
        if (clean) return text;
        var sb = new StringBuilder(text.Length);
        foreach (var c in text)
        {
            if (!IsBlank(c)) sb.Append(c);
            else if (!afterBlank) sb.Append(' ');
            afterBlank = IsBlank(c);
        }
        return sb.ToString();
    }

    private static bool IsBlank(char c) => c is ' ' or '\t' or '\r' or '\n';

    /// <summary>The namespace declarations of a part we write.</summary>
    public static string Declare(params ReadOnlySpan<string> prefixes)
    {
        var sb = new StringBuilder();
        foreach (var p in prefixes) sb.Append(" xmlns:").Append(p).Append("=\"").Append(Namespaces.OpenDocument[p]).Append('"');
        return sb.ToString();
    }

    /// <summary>What content.xml, styles.xml and a flat file declare.</summary>
    public static readonly string AllNamespaces = Declare("office", "style", "text", "table", "draw", "fo", "xlink", "dc", "meta", "number", "svg", "chart", "dr3d", "math", "form", "script", "config", "presentation", "anim",
        "smil", "of", "ooo", "loext", "calcext", "drawooo", "tableooo", "officeooo", "field", "css3t");

    /// <summary>
    /// Text for the inside of a paragraph: blanks in a row, at its start and at its end become text:s, tabs and line ends their elements.
    /// <paramref name="afterBlank"/> says whether the text before it ended with a blank or this starts the paragraph; it is kept up to date.
    /// </summary>
    public static void AppendText(StringBuilder to, ReadOnlySpan<char> text, ref bool afterBlank)
    {
        var plain = 0;
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (c is not (' ' or '\t' or '\n' or '\r'))
            {
                afterBlank = false;
                continue;
            }
            if (c == ' ' && !afterBlank)
            {
                afterBlank = true;
                continue;
            }
            to.Append(XmlText.Content(text[plain..i].ToString()));
            if (c == ' ')
            {
                var n = 1;
                while (i + 1 < text.Length && text[i + 1] == ' ') { n++; i++; }
                to.Append(n == 1 ? "<text:s/>" : $"<text:s text:c=\"{n}\"/>");
                afterBlank = true;
            }
            else
            {
                if (c != '\r') to.Append(c == '\t' ? "<text:tab/>" : "<text:line-break/>");
                afterBlank = false;
            }
            plain = i + 1;
        }
        to.Append(XmlText.Content(text[plain..].ToString()));
    }
}
