using System.Text;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Charts;

/// <summary>
/// Changes places of an XML text and leaves everything else as it is, character for character. Places come from elements parsed
/// from the same text. New pieces are written with the prefixes "c:" and "a:"; where the file does not declare them they bring
/// their own declarations.
/// </summary>
/// <param name="charts">New pieces may hold "c:" elements.</param>
internal sealed class XmlPatch(string source, XElem root, bool charts = true)
{
    private readonly List<(int Start, int End, int Order, string Text)> _changes = [];
    private readonly bool _declaresC = !charts || Declares(source, root, "c"), _declaresA = Declares(source, root, "a");

    private static bool Declares(string source, XElem root, string prefix) => source.AsSpan(root.Start, root.ContentStart - root.Start).Contains($"xmlns:{prefix}=", StringComparison.Ordinal);

    public void Replace(XElem e, string xml) => _changes.Add((e.Start, e.End, _changes.Count, Fit(xml)));

    public void Remove(XElem e) => _changes.Add((e.Start, e.End, _changes.Count, ""));

    /// <summary>Other text between two places; it uses only prefixes that are declared there.</summary>
    public void Splice(int start, int end, string xml) => _changes.Add((start, end, _changes.Count, xml));

    /// <summary>
    /// Puts a child into its parent: in place of the one with the same name, else where <paramref name="order"/> (the names in the
    /// order the schema wants) says. Null removes it.
    /// </summary>
    public void Set(XElem parent, string name, string? xml, string[] order)
    {
        if (parent.Child(name) is { } old)
        {
            if (xml is null) Remove(old);
            else Replace(old, xml);
            return;
        }
        if (xml is null) return;
        var rank = Array.IndexOf(order, name);
        XElem? after = null;
        foreach (var c in parent.Children)
            if (Array.IndexOf(order, c.Name) is var r && r >= 0 && r <= rank) after = c;
        if (after is not null) _changes.Add((after.End, after.End, _changes.Count, Fit(xml)));
        else if (parent.ContentStart < parent.End || source[parent.End - 2] != '/') _changes.Add((parent.ContentStart, parent.ContentStart, _changes.Count, Fit(xml)));
        else
        {
            // <c:x/> gets an end tag
            var tag = source[(parent.Start + 1)..(parent.End - 2)];
            var end = tag.IndexOfAny([' ', '\t', '\r', '\n']);
            _changes.Add((parent.Start, parent.End, _changes.Count, $"<{tag.TrimEnd()}>{Fit(xml)}</{(end < 0 ? tag : tag[..end])}>"));
        }
    }

    public string Apply()
    {
        var sb = new StringBuilder(source.Length + 256);
        var at = 0;
        foreach (var (start, end, _, text) in _changes.OrderBy(c => c.Start).ThenBy(c => c.Order))
        {
            if (start < at) continue; // inside something already replaced
            sb.Append(source, at, start - at).Append(text);
            at = end;
        }
        return sb.Append(source, at, source.Length - at).ToString();
    }

    private string Fit(string xml)
    {
        if ((_declaresC && _declaresA) || xml.Length == 0) return xml;
        // every element that starts a new piece needs the declarations
        var sb = new StringBuilder();
        var depth = 0;
        for (var i = 0; i < xml.Length; i++)
        {
            if (xml[i] != '<') { sb.Append(xml[i]); continue; }
            var close = xml.IndexOf('>', i);
            var tag = xml[i..(close + 1)];
            var ends = tag.StartsWith("</", StringComparison.Ordinal);
            var empty = tag.EndsWith("/>", StringComparison.Ordinal);
            if (!ends && depth == 0) tag = tag.Insert(empty ? tag.Length - 2 : tag.Length - 1, (_declaresC ? "" : $" xmlns:c=\"{Namespaces.C}\"") + (_declaresA ? "" : $" xmlns:a=\"{Namespaces.A}\""));
            depth += ends ? -1 : empty ? 0 : 1;
            sb.Append(tag);
            i = close;
        }
        return sb.ToString();
    }
}
