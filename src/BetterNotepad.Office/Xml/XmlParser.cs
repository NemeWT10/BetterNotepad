using System.Globalization;
using System.Text;

namespace BetterNotepad.Office.Xml;

/// <summary>
/// A small, fast XML reader for document parts: no DTDs (a document type is refused, so there are no entity tricks), names made
/// canonical, the source place of every element kept. It can read a whole part or walk the children of the root one at a time —
/// a long document is turned into its model paragraph by paragraph without ever holding its whole tree.
/// </summary>
public ref struct XmlParser
{
    private readonly ReadOnlySpan<char> _s;
    private readonly string _source;
    private int _i;
    private Scope _scope;
    private int _depth;

    private const int MaxDepth = 512;

    private sealed class Scope(Scope? parent)
    {
        public readonly Scope? Parent = parent;
        public readonly Dictionary<string, string> Declared = new(StringComparer.Ordinal);
        private readonly Dictionary<string, string> _elements = new(StringComparer.Ordinal);
        private readonly Dictionary<string, string> _attributes = new(StringComparer.Ordinal);

        public int Names => _elements.Count + _attributes.Count;

        public string Element(ReadOnlySpan<char> raw)
        {
            var look = _elements.GetAlternateLookup<ReadOnlySpan<char>>();
            if (look.TryGetValue(raw, out var name)) return name;
            var colon = raw.IndexOf(':');
            var prefix = colon < 0 ? "" : raw[..colon].ToString();
            name = Join(Lookup(prefix), prefix, raw[(colon + 1)..]);
            _elements[raw.ToString()] = name;
            return name;
        }

        public string Attribute(ReadOnlySpan<char> raw)
        {
            var look = _attributes.GetAlternateLookup<ReadOnlySpan<char>>();
            if (look.TryGetValue(raw, out var name)) return name;
            var colon = raw.IndexOf(':');
            if (colon < 0) name = string.Intern(raw.ToString()); // no prefix: no namespace
            else
            {
                var prefix = raw[..colon].ToString();
                name = Join(Lookup(prefix), prefix, raw[(colon + 1)..]);
            }
            _attributes[raw.ToString()] = name;
            return name;
        }

        private string Lookup(string prefix)
        {
            for (var s = this; s is not null; s = s.Parent)
                if (s.Declared.TryGetValue(prefix, out var uri)) return uri;
            return prefix == "xml" ? "http://www.w3.org/XML/1998/namespace" : "";
        }

        private static string Join(string uri, string filePrefix, ReadOnlySpan<char> local)
        {
            var p = Namespaces.PrefixOf(uri, filePrefix);
            return string.Intern(p.Length == 0 ? local.ToString() : string.Concat(p, ":", local));
        }
    }

    public XmlParser(string source)
    {
        _source = source;
        _s = source;
        _scope = new Scope(null);
    }

    /// <summary>The whole part as a tree.</summary>
    public static XElem Parse(string source)
    {
        var p = new XmlParser(source);
        p.SkipProlog();
        return p.ReadElement();
    }

    /// <summary>
    /// An element cut out of a part without its namespace declarations: the fixed prefixes of <see cref="Namespaces"/> mean what
    /// they always mean here.
    /// </summary>
    public static XElem ParseFragment(string source)
    {
        var p = new XmlParser(source) { _scope = UsualScope() };
        p.SkipProlog();
        return p.ReadElement();
    }

    /// <summary>One per thread, so that the names of thousands of small pieces are put together only once.</summary>
    [ThreadStatic] private static Scope? _usual;

    private static Scope UsualScope()
    {
        if (_usual is { Names: < 8192 } s) return s;
        s = new Scope(null);
        foreach (var (prefix, uri) in Namespaces.Usual) s.Declared[prefix] = uri;
        return _usual = s;
    }

    /// <summary>
    /// Reads only the root's start tag; then <see cref="NextChild"/> gives its children one by one. The returned element has no
    /// children and its End is not known yet.
    /// </summary>
    public XElem EnterRoot()
    {
        SkipProlog();
        return Enter(out _);
    }

    /// <summary>
    /// The start tag of the next element inside an entered one, entered itself (its children come next): the way from
    /// w:document to the children of w:body. Null at the end tag of the parent, which is consumed.
    /// </summary>
    public XElem? EnterChild(out bool empty)
    {
        empty = false;
        return SkipToChild() ? Enter(out empty) : null;
    }

    /// <summary>The next child element with everything in it; null at the parent's end tag (which is consumed).</summary>
    public XElem? NextChild() => SkipToChild() ? ReadElement() : null;

    /// <summary>
    /// The element that starts at a known place (<see cref="XElem.Start"/> from an earlier reading of the same text), with everything
    /// in it. Prefixes are looked up in the elements entered so far, so enter the root first.
    /// </summary>
    public XElem ReadAt(int start)
    {
        _i = start;
        return ReadElement();
    }

    /// <summary>The name of the next child without reading it, null at the end of the parent.</summary>
    public string? PeekChild()
    {
        SkipMisc();
        if (_i + 1 >= _s.Length || _s[_i + 1] == '/') return null;
        var at = _i + 1;
        return _scope.Element(_s[at..NameEnd(at)]);
    }

    /// <summary>Where the reader is in the source.</summary>
    public readonly int Position => _i;

    private bool SkipToChild()
    {
        SkipMisc();
        if (_i + 1 >= _s.Length) throw Bad("the end of the file is missing");
        if (_s[_i + 1] != '/') return true;
        _i = IndexOf('>', _i) + 1;
        _depth--;
        return false;
    }

    /// <summary>To the next "&lt;" of an element or end tag: text, comments and processing instructions are skipped.</summary>
    private void SkipMisc()
    {
        while (true)
        {
            var next = _s[_i..].IndexOf('<');
            if (next < 0)
            {
                _i = _s.Length;
                return;
            }
            _i += next;
            if (_i + 1 >= _s.Length) return;
            var c = _s[_i + 1];
            if (c == '?') _i = After("?>");
            else if (c == '!')
            {
                if (_s[_i..].StartsWith("<!--")) _i = After("-->");
                else if (_s[_i..].StartsWith("<![CDATA[")) _i = After("]]>");
                else throw Bad("a document type is not allowed");
            }
            else return;
        }
    }

    private void SkipProlog()
    {
        _i = _s.Length > 0 && _s[0] == '\uFEFF' ? 1 : 0;
        SkipMisc();
        if (_i >= _s.Length) throw Bad("it is empty");
    }

    private readonly int After(string what)
    {
        var n = _s[_i..].IndexOf(what);
        return n < 0 ? throw Bad("a comment or section is not closed") : _i + n + what.Length;
    }

    private readonly int IndexOf(char c, int from)
    {
        var n = _s[from..].IndexOf(c);
        return n < 0 ? throw Bad("a tag is not closed") : from + n;
    }

    private readonly int NameEnd(int at)
    {
        while (at < _s.Length && _s[at] is not (' ' or '>' or '/' or '=' or '\t' or '\r' or '\n')) at++;
        return at;
    }

    private XElem Enter(out bool empty)
    {
        var e = ReadStartTag(out empty, out _);
        if (!empty) _depth++;
        else e.End = e.ContentStart = e.ContentEnd = _i;
        return e;
    }

    private XElem ReadStartTag(out bool empty, out bool newScope)
    {
        var start = _i;
        var nameAt = _i + 1;
        var nameEnd = NameEnd(nameAt);
        if (nameEnd == nameAt) throw Bad("a tag has no name");
        _i = nameEnd;
        newScope = false;
        // attributes: raw first, because an xmlns may come after a prefixed one
        Span<(int NameStart, int NameEnd, int ValueStart, int ValueEnd)> few = stackalloc (int, int, int, int)[24];
        List<(int NameStart, int NameEnd, int ValueStart, int ValueEnd)>? more = null;
        var count = 0;
        var attributes = 0;
        while (true)
        {
            while (_i < _s.Length && char.IsWhiteSpace(_s[_i])) _i++;
            if (_i >= _s.Length) throw Bad("a tag is not closed");
            var c = _s[_i];
            if (c == '>')
            {
                empty = false;
                _i++;
                break;
            }
            if (c == '/')
            {
                if (_i + 1 >= _s.Length || _s[_i + 1] != '>') throw Bad("a tag is not closed");
                empty = true;
                _i += 2;
                break;
            }
            var an = _i;
            var ane = NameEnd(an);
            if (ane == an) throw Bad("an attribute has no name");
            _i = ane;
            while (_i < _s.Length && char.IsWhiteSpace(_s[_i])) _i++;
            if (_i >= _s.Length || _s[_i] != '=') throw Bad("an attribute has no value");
            _i++;
            while (_i < _s.Length && char.IsWhiteSpace(_s[_i])) _i++;
            if (_i >= _s.Length || _s[_i] is not ('"' or '\'')) throw Bad("an attribute has no quotes");
            var quote = _s[_i++];
            var vs = _i;
            _i = IndexOf(quote, _i);
            var name = _s[an..ane];
            if (name.StartsWith("xmlns") && (name.Length == 5 || name[5] == ':'))
            {
                if (!newScope)
                {
                    newScope = true;
                    _scope = new Scope(_scope);
                }
                _scope.Declared[name.Length == 5 ? "" : name[6..].ToString()] = XmlText.Decode(_s[vs.._i]);
            }
            else
            {
                var a = (an, ane, vs, _i);
                if (count < few.Length) few[count] = a;
                else (more ??= []).Add(a);
                count++;
                attributes++;
            }
            _i++;
        }
        var e = new XElem { Name = _scope.Element(_s[nameAt..nameEnd]), Start = start, ContentStart = _i };
        if (attributes > 0)
        {
            var list = new XAttr[attributes];
            for (var k = 0; k < attributes; k++)
            {
                var a = k < few.Length ? few[k] : more![k - few.Length];
                list[k] = new XAttr(_scope.Attribute(_s[a.NameStart..a.NameEnd]), Value(_s[a.ValueStart..a.ValueEnd]));
            }
            e.Attrs = list;
        }
        return e;
    }

    /// <summary>Attribute values are short and repeat all the time ("auto", "0", "baseline"): the common ones share one string.</summary>
    private static string Value(ReadOnlySpan<char> raw)
    {
        if (raw.Length == 0) return "";
        if (raw.Length == 1 && raw[0] < 128) return Single[raw[0]];
        return XmlText.Decode(raw);
    }

    private static readonly string[] Single = Enumerable.Range(0, 128).Select(i => ((char)i).ToString()).ToArray();

    private XElem ReadElement()
    {
        if (++_depth > MaxDepth) throw Bad("it is nested too deep");
        var outer = _scope;
        var e = ReadStartTag(out var empty, out _);
        if (empty)
        {
            e.End = e.ContentStart = e.ContentEnd = _i;
        }
        else
        {
            string? text = null;
            while (true)
            {
                var next = _s[_i..].IndexOf('<');
                if (next < 0) throw Bad($"<{e.Name}> is not closed");
                if (next > 0) Append(ref text, XmlText.Decode(_s.Slice(_i, next)));
                _i += next;
                if (_i + 1 >= _s.Length) throw Bad($"<{e.Name}> is not closed");
                var c = _s[_i + 1];
                if (c == '/')
                {
                    e.ContentEnd = _i;
                    _i = IndexOf('>', _i) + 1;
                    break;
                }
                if (c == '?') _i = After("?>");
                else if (c == '!')
                {
                    if (_s[_i..].StartsWith("<![CDATA["))
                    {
                        var end = After("]]>");
                        Append(ref text, _s[(_i + 9)..(end - 3)].ToString());
                        _i = end;
                    }
                    else if (_s[_i..].StartsWith("<!--")) _i = After("-->");
                    else throw Bad("a document type is not allowed");
                }
                else (e.ChildList ??= []).Add(ReadElement());
            }
            e.End = _i;
            if (text is not null) e.Text = text;
        }
        _scope = outer;
        _depth--;
        return e;
    }

    private static void Append(ref string? text, string more) => text = text is null ? more : text + more;

    private readonly InvalidDataException Bad(string why)
    {
        var at = Math.Min(_i, _source.Length);
        return new InvalidDataException(string.Create(CultureInfo.InvariantCulture, $"The document is damaged: {why} (at character {at})."));
    }
}

/// <summary>Escaping and unescaping.</summary>
public static class XmlText
{
    public static string Decode(ReadOnlySpan<char> raw)
    {
        var amp = raw.IndexOf('&');
        if (amp < 0) return raw.ToString();
        var sb = new StringBuilder(raw.Length);
        while (amp >= 0)
        {
            sb.Append(raw[..amp]);
            raw = raw[amp..];
            var semi = raw.IndexOf(';');
            if (semi is < 2 or > 12 || !Entity(raw[1..semi], sb))
            {
                sb.Append('&'); // not an entity: as it is
                raw = raw[1..];
            }
            else raw = raw[(semi + 1)..];
            amp = raw.IndexOf('&');
        }
        return sb.Append(raw).ToString();
    }

    private static bool Entity(ReadOnlySpan<char> name, StringBuilder sb)
    {
        switch (name)
        {
            case "amp": sb.Append('&'); return true;
            case "lt": sb.Append('<'); return true;
            case "gt": sb.Append('>'); return true;
            case "quot": sb.Append('"'); return true;
            case "apos": sb.Append('\''); return true;
        }
        if (name[0] != '#') return false;
        var hex = name.Length > 2 && name[1] is 'x' or 'X';
        if (!int.TryParse(name[(hex ? 2 : 1)..], hex ? NumberStyles.AllowHexSpecifier : NumberStyles.None, CultureInfo.InvariantCulture, out var code)) return false;
        if (code is < 0 or > 0x10FFFF or (>= 0xD800 and <= 0xDFFF)) sb.Append('\uFFFD');
        else sb.Append(char.ConvertFromUtf32(code));
        return true;
    }

    /// <summary>Text content; characters XML cannot hold are dropped.</summary>
    public static string Content(string s) => Escape(s, false);

    /// <summary>An attribute's value (for double quotes).</summary>
    public static string Attr(string s) => Escape(s, true);

    private static string Escape(string s, bool attribute)
    {
        var clean = true;
        foreach (var c in s)
        {
            if (c is '&' or '<' or '>' || c < ' ' || (attribute && c == '"') || char.IsSurrogate(c) || c >= '\uFFFE')
            {
                clean = false;
                break;
            }
        }
        if (clean) return s;
        var sb = new StringBuilder(s.Length + 16);
        for (var i = 0; i < s.Length; i++)
        {
            var c = s[i];
            switch (c)
            {
                case '&': sb.Append("&amp;"); break;
                case '<': sb.Append("&lt;"); break;
                case '>': sb.Append("&gt;"); break;
                case '"' when attribute: sb.Append("&quot;"); break;
                case '\t' or '\n' or '\r' when attribute: sb.Append("&#").Append((int)c).Append(';'); break;
                case '\t' or '\n' or '\r': sb.Append(c); break;
                default:
                    if (char.IsHighSurrogate(c) && i + 1 < s.Length && char.IsLowSurrogate(s[i + 1])) sb.Append(c).Append(s[++i]);
                    else if (c >= ' ' && !char.IsSurrogate(c) && c < '\uFFFE') sb.Append(c);
                    break;
            }
        }
        return sb.ToString();
    }
}
