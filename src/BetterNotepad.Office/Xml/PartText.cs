using System.Text;

namespace BetterNotepad.Office.Xml;

/// <summary>
/// The text of one XML part with the namespaces its root declares. Pieces cut out of it (<see cref="Cut"/>) mean the same
/// everywhere: where the file uses other prefixes than the usual ones, the piece carries their declarations along.
/// </summary>
public sealed class PartText
{
    private readonly Dictionary<string, string> _declared = new(StringComparer.Ordinal);
    private readonly bool _usual;

    public PartText(string text)
    {
        Text = text;
        var i = text.Length > 0 && text[0] == '\uFEFF' ? 1 : 0;
        while (i < text.Length)
        {
            i = text.IndexOf('<', i);
            if (i < 0) i = text.Length;
            else if (text.AsSpan(i).StartsWith("<?")) i = Skip(text, i, "?>");
            else if (text.AsSpan(i).StartsWith("<!--")) i = Skip(text, i, "-->");
            else break;
        }
        RootStart = i;
        RootTagEnd = XmlScan.TagEnd(text, i);
        foreach (var a in XmlScan.Attributes(text.AsMemory(i, RootTagEnd - i)))
            if (XmlScan.DeclaredPrefix(a.Name) is { } p) _declared[p] = XmlText.Decode(a.Value.Span);
        _usual = _declared.All(d => Namespaces.PrefixOf(d.Value, d.Key) == d.Key);

        static int Skip(string text, int from, string what) => text.IndexOf(what, from, StringComparison.Ordinal) is >= 0 and var n ? n + what.Length : text.Length;
    }

    public string Text { get; }

    /// <summary>The root's start tag.</summary>
    public int RootStart { get; }
    public int RootTagEnd { get; }

    public bool RootIsEmpty => RootTagEnd >= 2 && Text[RootTagEnd - 2] == '/';

    /// <summary>First character of the root's end tag.</summary>
    public int RootContentEnd => RootIsEmpty ? RootTagEnd : Text.LastIndexOf("</", StringComparison.Ordinal);

    /// <summary>Prefixes the root declares.</summary>
    public IReadOnlyDictionary<string, string> Declared => _declared;

    /// <summary>The element at a place known from an earlier reading.</summary>
    public XElem ElementAt(int start)
    {
        var p = new XmlParser(Text);
        p.EnterRoot();
        return p.ReadAt(start);
    }

    public string Cut(XElem e) => Cut(e.Start, e.End);

    public string Cut(int start, int end)
    {
        var raw = Text[start..end];
        if (_usual || raw.Length < 2 || raw[1] == '/') return raw;
        var used = new HashSet<string>(StringComparer.Ordinal);
        XmlScan.UsedPrefixes(raw, used);
        return XmlScan.Declare(raw, used.Where(p => _declared.TryGetValue(p, out var uri) && uri.Length > 0 && Namespaces.PrefixOf(uri, p) != p).Select(p => (p, _declared[p])));
    }
}

/// <summary>Looks at tags in XML text without building a tree.</summary>
public static class XmlScan
{
    public readonly record struct Attribute(string Name, ReadOnlyMemory<char> Value);

    /// <summary>One past the "&gt;" of the tag starting at <paramref name="start"/> (quotes may hold a "&gt;").</summary>
    public static int TagEnd(ReadOnlySpan<char> text, int start)
    {
        var quote = '\0';
        for (var i = start; i < text.Length; i++)
        {
            var c = text[i];
            if (quote != 0)
            {
                if (c == quote) quote = '\0';
            }
            else if (c is '"' or '\'') quote = c;
            else if (c == '>') return i + 1;
        }
        return text.Length;
    }

    /// <summary>The attributes of a start tag.</summary>
    public static List<Attribute> Attributes(ReadOnlyMemory<char> tag)
    {
        var list = new List<Attribute>();
        var s = tag.Span;
        var i = s.IndexOfAny(" \t\r\n");
        while (i >= 0 && i < s.Length)
        {
            while (i < s.Length && char.IsWhiteSpace(s[i])) i++;
            var from = i;
            while (i < s.Length && s[i] is not ('=' or '>' or '/') && !char.IsWhiteSpace(s[i])) i++;
            if (i == from) break;
            var name = s[from..i].ToString();
            while (i < s.Length && s[i] is not ('"' or '\'')) i++;
            if (i >= s.Length) break;
            var quote = s[i++];
            var end = s[i..].IndexOf(quote);
            if (end < 0) break;
            list.Add(new Attribute(name, tag.Slice(i, end)));
            i += end + 1;
        }
        return list;
    }

    /// <summary>"w" for "xmlns:w", "" for "xmlns", null for an ordinary attribute.</summary>
    public static string? DeclaredPrefix(string attribute) =>
        attribute == "xmlns" ? "" : attribute.StartsWith("xmlns:", StringComparison.Ordinal) ? attribute[6..] : null;

    /// <summary>Adds the prefixes a piece of XML uses without declaring them itself. "" = names without a prefix.</summary>
    public static void UsedPrefixes(string xml, HashSet<string> into)
    {
        List<(int Depth, string Prefix)>? own = null;
        var look = into.GetAlternateLookup<ReadOnlySpan<char>>();
        var depth = 0;
        var i = 0;
        while (true)
        {
            var lt = xml.IndexOf('<', i);
            if (lt < 0 || lt + 1 >= xml.Length) return;
            var c = xml[lt + 1];
            if (c == '/')
            {
                own?.RemoveAll(o => o.Depth >= depth);
                depth--;
                i = xml.IndexOf('>', lt);
                if (i < 0) return;
                continue;
            }
            if (c is '?' or '!')
            {
                var close = xml.AsSpan(lt).StartsWith("<!--") ? "-->" : xml.AsSpan(lt).StartsWith("<![CDATA[") ? "]]>" : ">";
                i = xml.IndexOf(close, lt, StringComparison.Ordinal);
                if (i < 0) return;
                i += close.Length;
                continue;
            }
            var end = TagEnd(xml, lt);
            depth++;
            var tag = xml.AsSpan(lt + 1, Math.Max(0, end - lt - 2));
            var empty = tag.Length > 0 && tag[^1] == '/';
            // declarations first: they count for the tag they stand in
            if (tag.IndexOf("xmlns") >= 0)
                foreach (var a in Attributes(xml.AsMemory(lt, end - lt)))
                    if (DeclaredPrefix(a.Name) is { } p) (own ??= []).Add((depth, p));
            var at = 0;
            while (at < tag.Length && tag[at] is not (' ' or '\t' or '\r' or '\n' or '/')) at++;
            Use(tag[..at], true);
            while (at < tag.Length)
            {
                while (at < tag.Length && (char.IsWhiteSpace(tag[at]) || tag[at] == '/')) at++;
                var from = at;
                while (at < tag.Length && tag[at] != '=') at++;
                if (at >= tag.Length) break;
                var name = tag[from..at].TrimEnd();
                while (at < tag.Length && tag[at] is not ('"' or '\'')) at++;
                if (at >= tag.Length) break;
                var quote = tag[at++];
                var len = tag[at..].IndexOf(quote);
                if (len < 0) break;
                if (!name.StartsWith("xmlns")) Use(name, false);
                if (name is "Requires" || name.EndsWith(":Ignorable"))
                    foreach (var p in tag.Slice(at, len).ToString().Split(' ', StringSplitOptions.RemoveEmptyEntries))
                        if (own is null || !own.Exists(o => o.Prefix == p)) into.Add(p);
                at += len + 1;
            }
            if (empty)
            {
                own?.RemoveAll(o => o.Depth >= depth);
                depth--;
            }
            i = end;
        }

        void Use(ReadOnlySpan<char> name, bool element)
        {
            var colon = name.IndexOf(':');
            if (colon < 0 && !element) return;
            var p = colon < 0 ? default : name[..colon];
            if (p is "xml" || look.Contains(p)) return;
            if (own is not null)
                foreach (var o in own)
                    if (p.SequenceEqual(o.Prefix)) return;
            into.Add(p.ToString());
        }
    }

    /// <summary>Adds namespace declarations to the first tag of a piece.</summary>
    public static string Declare(string xml, IEnumerable<(string Prefix, string Uri)> what)
    {
        StringBuilder? add = null;
        foreach (var (p, uri) in what) (add ??= new StringBuilder()).Append(p.Length == 0 ? " xmlns" : " xmlns:").Append(p).Append("=\"").Append(XmlText.Attr(uri)).Append('"');
        if (add is null) return xml;
        var at = 1;
        while (at < xml.Length && xml[at] is not (' ' or '>' or '/' or '\t' or '\r' or '\n')) at++;
        return xml.Insert(at, add.ToString());
    }
}
