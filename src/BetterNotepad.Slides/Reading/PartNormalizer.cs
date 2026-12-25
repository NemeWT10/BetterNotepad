using System.Text;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Slides.Reading;

/// <summary>
/// Pieces of a page are cut, moved and put together as text, so every part has to call the known namespaces by their usual prefixes.
/// Nearly all files do; the few that do not (default namespaces, other prefixes) are rewritten here when they are read. The part in
/// the package stays as it is until the page is changed.
/// </summary>
internal static class PartNormalizer
{
    public static string Normalize(string text)
    {
        if (IsUsual(text)) return text;
        var sb = new StringBuilder(text.Length + 512);
        var scopes = new Stack<Dictionary<string, string>?>();
        var rootEnd = -1;
        var used = new SortedDictionary<string, string>(StringComparer.Ordinal);
        var i = 0;
        while (true)
        {
            var lt = text.IndexOf('<', i);
            if (lt < 0 || lt + 1 >= text.Length) break;
            sb.Append(text, i, lt - i);
            var next = text[lt + 1];
            if (next is '?' or '!')
            {
                var close = text.AsSpan(lt).StartsWith("<!--") ? "-->" : text.AsSpan(lt).StartsWith("<![CDATA[") ? "]]>" : ">";
                var at = text.IndexOf(close, lt, StringComparison.Ordinal);
                i = at < 0 ? text.Length : at + close.Length;
                sb.Append(text, lt, i - lt);
                continue;
            }
            i = XmlScan.TagEnd(text, lt);
            if (next == '/')
            {
                var name = text[(lt + 2)..(i - 1)].Trim();
                sb.Append("</").Append(Name(name, true)).Append('>');
                if (scopes.Count > 0) scopes.Pop();
                continue;
            }
            var tag = text.AsMemory(lt, i - lt);
            var attributes = XmlScan.Attributes(tag);
            Dictionary<string, string>? declared = null;
            foreach (var a in attributes)
                if (XmlScan.DeclaredPrefix(a.Name) is { } p) (declared ??= new(StringComparer.Ordinal))[p] = XmlText.Decode(a.Value.Span);
            scopes.Push(declared);
            var end = text.AsSpan(lt + 1, i - lt - 1).IndexOfAny([' ', '>', '/', '\t', '\r', '\n']);
            sb.Append('<').Append(Name(text.Substring(lt + 1, end), true));
            foreach (var a in attributes)
            {
                if (XmlScan.DeclaredPrefix(a.Name) is { } p)
                {
                    // the usual ones are declared by the root; others stay, moved out of the way of a usual prefix
                    var uri = declared![p];
                    if (!IsKnown(uri)) sb.Append(p.Length == 0 ? " xmlns" : " xmlns:" + Own(p)).Append("=\"").Append(a.Value).Append('"');
                    continue;
                }
                sb.Append(' ').Append(Name(a.Name, false)).Append("=\"");
                if (a.Name is "Requires" || a.Name.EndsWith(":Ignorable", StringComparison.Ordinal))
                    sb.AppendJoin(' ', a.Value.ToString().Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(p => Lookup(p) is { } u && IsKnown(u) ? Use(u) : Own(p)));
                else sb.Append(a.Value.Span.Contains('"') ? a.Value.ToString().Replace("\"", "&quot;", StringComparison.Ordinal) : a.Value);
                sb.Append('"');
            }
            var empty = text[i - 2] == '/';
            if (rootEnd < 0) rootEnd = sb.Length;
            sb.Append(empty ? "/>" : ">");
            if (empty) scopes.Pop();
        }
        sb.Append(text, i, text.Length - i);
        if (rootEnd > 0) sb.Insert(rootEnd, string.Concat(used.Select(static u => $" xmlns:{u.Key}=\"{u.Value}\"")));
        return sb.ToString();

        string? Lookup(string prefix)
        {
            foreach (var s in scopes)
                if (s is not null && s.TryGetValue(prefix, out var uri)) return uri;
            return null;
        }

        string Name(string name, bool element)
        {
            var colon = name.IndexOf(':');
            if (colon < 0 && !element) return name;
            var prefix = colon < 0 ? "" : name[..colon];
            if (prefix == "xml") return name;
            var uri = Lookup(prefix);
            if (uri is not null && IsKnown(uri)) return Use(uri) + ":" + name[(colon + 1)..];
            return prefix.Length == 0 ? name : Own(prefix) + ":" + name[(colon + 1)..];
        }

        string Use(string uri)
        {
            var prefix = Namespaces.PrefixOf(uri, "");
            used.TryAdd(prefix, uri);
            return prefix;
        }

        static string Own(string prefix) => Namespaces.UriOf(prefix) is null ? prefix : prefix + "_";
    }

    private static bool IsKnown(string uri) => Namespaces.UriOf(Namespaces.PrefixOf(uri, "\u0001")) is not null;

    /// <summary>Does every declaration in the part use the fixed prefix of its namespace?</summary>
    private static bool IsUsual(string text)
    {
        var i = 0;
        while ((i = text.IndexOf("xmlns", i, StringComparison.Ordinal)) >= 0)
        {
            var at = i + 5;
            i = at;
            if (at >= text.Length) break;
            string prefix;
            if (text[at] == ':')
            {
                var end = text.IndexOf('=', at);
                if (end < 0) break;
                prefix = text[(at + 1)..end].Trim();
                at = end;
            }
            else if (text[at] is '=' or ' ') prefix = "";
            else continue;
            while (at < text.Length && text[at] is not ('"' or '\'')) at++;
            if (at >= text.Length) break;
            var close = text.IndexOf(text[at], at + 1);
            if (close < 0) break;
            var uri = text.AsSpan(at + 1, close - at - 1);
            i = close;
            if (prefix.Length > 0 && Namespaces.UriOf(prefix) is { } usual && uri.SequenceEqual(usual)) continue;
            // strict addresses have the same prefixes; an unknown namespace may have any prefix that is not taken
            var known = Namespaces.PrefixOf(uri.ToString(), "\u0001");
            if (known == "\u0001" ? prefix.Length > 0 && Namespaces.UriOf(prefix) is not null : known != prefix) return false;
        }
        return true;
    }
}
