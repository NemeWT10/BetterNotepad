using System.Text;

namespace BetterNotepad.Office.Xml;

/// <summary>
/// Changes to one XML part as replaced places in its text; everything else stays character by character. Declares in the root what
/// the new pieces need, also where the file calls the usual namespaces by other names.
/// </summary>
public sealed class PartEdit(PartText part, bool strict)
{
    private readonly record struct Edit(int Start, int End, string With);

    private readonly List<Edit> _edits = [];

    public PartText Part => part;

    public HashSet<string> Used { get; } = new(StringComparer.Ordinal);

    public bool Any => _edits.Count > 0;

    /// <summary>Generated XML goes in here: its prefixes are declared.</summary>
    public string Made(string xml) => Made(part, xml, Used);

    /// <summary>Text made of <see cref="Made(string)"/> pieces and slices of the part.</summary>
    public void Replace(int start, int end, string with) => _edits.Add(new Edit(start, end, with));

    public void Remove(XElem e) => Replace(e.Start, e.End, "");

    public void Insert(int at, string what) => Replace(at, at, what);

    /// <summary>In front of the root's end tag (which is made when the root is one empty tag).</summary>
    public void Append(string what) => Insert(part.RootContentEnd, what);

    public static string Made(PartText part, string xml, HashSet<string> used)
    {
        if (xml.Length == 0) return xml;
        XmlScan.UsedPrefixes(xml, used);
        List<(string, string)>? clash = null;
        foreach (var p in used)
            if (part.Declared.TryGetValue(p, out var uri) && Namespaces.UriOf(p) is { } usual && Namespaces.PrefixOf(uri, p) != p) (clash ??= []).Add((p, usual));
        return clash is null || xml[1] == '/' ? xml : XmlScan.Declare(xml, clash);
    }

    /// <summary>The new text of the part. <paramref name="find"/> gives the address of a prefix only other parts of the file know.</summary>
    public string Finish(Func<string, string?> find)
    {
        var text = part.Text;
        var sb = new StringBuilder(text.Length + 1024);
        sb.Append(Prolog(text[..part.RootStart])).Append(Root(find));
        var at = part.RootTagEnd;
        foreach (var e in _edits.OrderBy(e => e.Start).ThenBy(e => e.End > e.Start)) // what is put in at a place comes before what is replaced there
        {
            sb.Append(text, at, e.Start - at).Append(e.With);
            at = e.End;
        }
        sb.Append(text, at, text.Length - at);
        if (part.RootIsEmpty && _edits.Count > 0) sb.Append("</").Append(RootName).Append('>');
        return sb.ToString();
    }

    private string RootName
    {
        get
        {
            var i = part.RootStart + 1;
            while (part.Text[i] is not (' ' or '>' or '/' or '\t' or '\r' or '\n')) i++;
            return part.Text[(part.RootStart + 1)..i];
        }
    }

    /// <summary>Parts are written as UTF-8 whatever they were.</summary>
    private static string Prolog(string s)
    {
        s = s.TrimStart('\uFEFF');
        var at = s.IndexOf("encoding=", StringComparison.Ordinal);
        if (at < 0 || at + 10 >= s.Length || s.IndexOf(s[at + 9], at + 10) is not (> 0 and var end)) return s;
        return s.AsSpan(at + 10, end - at - 10).Equals("utf-8", StringComparison.OrdinalIgnoreCase) ? s : string.Concat(s.AsSpan(0, at + 10), "UTF-8", s.AsSpan(end));
    }

    /// <summary>Extensions other programs may skip: a part using them must say so.</summary>
    private static bool IsExtension(string prefix) => prefix is "w14" or "w15" or "wp14" || prefix.StartsWith("w16", StringComparison.Ordinal);

    private string Root(Func<string, string?> find)
    {
        var tag = part.Text[part.RootStart..part.RootTagEnd];
        if (part.RootIsEmpty && _edits.Count > 0) tag = tag[..^2].TrimEnd() + ">";
        var need = Used.Where(p => p.Length > 0 && !part.Declared.ContainsKey(p)).ToList();
        var declare = new List<(string, string)>();
        foreach (var p in need)
            if (((strict ? Namespaces.StrictUriOf(p) : null) ?? Namespaces.UriOf(p) ?? find(p)) is { } uri) declare.Add((p, uri));
        var ignorable = Used.Where(IsExtension).ToList();
        if (ignorable.Count > 0)
        {
            var attr = XmlScan.Attributes(tag.AsMemory()).FirstOrDefault(a => a.Name.EndsWith(":Ignorable", StringComparison.Ordinal));
            if (attr.Name is null)
            {
                if (!part.Declared.ContainsKey("mc")) declare.Add(("mc", Namespaces.Mc));
                tag = tag.Insert(tag.EndsWith("/>", StringComparison.Ordinal) ? tag.Length - 2 : tag.Length - 1, " mc:Ignorable=\"" + string.Join(' ', ignorable) + "\"");
            }
            else
            {
                var has = attr.Value.ToString().Split(' ', StringSplitOptions.RemoveEmptyEntries);
                var missing = ignorable.Except(has).ToArray();
                if (missing.Length > 0)
                {
                    System.Runtime.InteropServices.MemoryMarshal.TryGetString(attr.Value, out _, out var start, out var length);
                    tag = tag.Insert(start + length, (length > 0 ? " " : "") + string.Join(' ', missing));
                }
            }
        }
        return XmlScan.Declare(tag, declare.DistinctBy(d => d.Item1));
    }
}
