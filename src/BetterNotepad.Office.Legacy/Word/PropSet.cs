using System.Text;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.Word;

/// <summary>Collects properties in any order and writes them in the one the format asks for; a later value replaces an earlier one.</summary>
internal sealed class PropSet(string[] order)
{
    public static readonly string[] RunOrder =
    [
        "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "vanish", "webHidden", "color", "spacing", "w", "kern", "position",
        "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "vertAlign", "rtl", "cs", "em", "lang", "specVanish",
    ];

    public static readonly string[] ParagraphOrder =
    [
        "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
        "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment", "outlineLvl",
    ];

    private readonly Dictionary<string, List<(string Name, string Value)>> _attributes = new(StringComparer.Ordinal);
    private readonly Dictionary<string, SortedDictionary<int, string>> _children = new(StringComparer.Ordinal);

    public bool Has(string element) => _attributes.ContainsKey(element) || _children.ContainsKey(element);

    public string? Value(string element, string attribute = "val") => _attributes.TryGetValue(element, out var list) && list.FindIndex(a => a.Name == attribute) is >= 0 and var i ? list[i].Value : null;

    public void Flag(string element, bool on)
    {
        _attributes[element] = on ? [] : [("val", "0")];
    }

    public void Val(string element, object value)
    {
        _attributes.Remove(element);
        Attr(element, "val", value);
    }

    public void Attr(string element, string attribute, object value)
    {
        if (!_attributes.TryGetValue(element, out var list)) _attributes[element] = list = [];
        list.RemoveAll(a => a.Name == attribute);
        list.Add((attribute, value as string ?? ((IFormattable)value).ToString(null, System.Globalization.CultureInfo.InvariantCulture)));
    }

    public void Drop(string element, string? attribute = null)
    {
        if (attribute is null) _attributes.Remove(element);
        else if (_attributes.TryGetValue(element, out var list) && list.RemoveAll(a => a.Name == attribute) > 0 && list.Count == 0) _attributes.Remove(element);
        if (attribute is null) _children.Remove(element);
    }

    /// <summary>A ready element inside another one; the number says where among its neighbours it stands.</summary>
    public void Child(string element, int place, string? xml)
    {
        if (!_children.TryGetValue(element, out var list)) _children[element] = list = [];
        if (xml is null) list.Remove(place);
        else list[place] = xml;
    }

    public string ToXml()
    {
        var sb = new StringBuilder();
        foreach (var name in order)
        {
            var has = _attributes.TryGetValue(name, out var list);
            var inner = _children.TryGetValue(name, out var children) && children.Count > 0 ? string.Concat(children.Values) : "";
            if (!has && inner.Length == 0) continue;
            sb.Append("<w:").Append(name);
            foreach (var (a, v) in list ?? []) sb.Append(" w:").Append(a).Append("=\"").Append(XmlText.Attr(v)).Append('"');
            sb.Append(inner.Length == 0 ? "/>" : ">" + inner + "</w:" + name + ">");
        }
        return sb.ToString();
    }
}
