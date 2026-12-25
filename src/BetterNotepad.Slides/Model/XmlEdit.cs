using System.Text;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Slides.Model;

/// <summary>
/// Changes of one element as replaced places in its text; what is not touched stays character by character. Several changes of the
/// same tag (attributes, children of an empty element) come together. New pieces use the usual prefixes.
/// </summary>
internal sealed class XmlEdit(Fragment of)
{
    private readonly record struct Change(int Start, int End, int Rank, int Order, string Text);

    private sealed class TagChange(XElem element)
    {
        public XElem Element => element;
        public readonly List<(string Name, string? Value)> Attributes = [];
        /// <summary>Children for an element that is one empty tag.</summary>
        public readonly List<(int Rank, string Xml)> Inside = [];
    }

    private readonly List<Change> _changes = [];
    private readonly Dictionary<int, TagChange> _tags = [];

    public Fragment Of => of;

    public bool Any => _changes.Count > 0 || _tags.Count > 0;

    public void Replace(XElem e, string xml) => Replace(e.Start, e.End, xml);

    /// <param name="last">An insertion comes after all others at the same place.</param>
    public void Replace(int start, int end, string xml, bool last = false) => _changes.Add(new Change(start, end, last ? int.MaxValue : 0, _changes.Count, xml));

    public void Remove(XElem e) => Replace(e, "");

    public void InsertBefore(XElem e, string xml) => Replace(e.Start, e.Start, xml);

    public void InsertAfter(XElem e, string xml) => Replace(e.End, e.End, xml);

    /// <summary>Sets an attribute (null removes it); its name as it is written.</summary>
    public void SetAttribute(XElem e, string name, string? value)
    {
        if (e[name] == value) return;
        Tag(e).Attributes.Add((name, value));
    }

    private TagChange Tag(XElem e) => _tags.TryGetValue(e.Start, out var t) ? t : _tags[e.Start] = new TagChange(e);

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
        }
        else if (xml is not null) Add(parent, xml, order, name);
    }

    /// <summary>The same for a choice: whichever of <paramref name="names"/> is there makes room for the new one.</summary>
    public void SetOne(XElem parent, string[] names, string? xml, string[] order)
    {
        var placed = false;
        foreach (var c in parent.Children)
        {
            if (!names.Contains(c.Name)) continue;
            Replace(c, placed || xml is null ? "" : xml);
            placed = true;
        }
        if (!placed && xml is not null) Add(parent, xml, order, NameOf(xml));
    }

    /// <summary>Adds a child after the last one that may stand before it.</summary>
    public void Add(XElem parent, string xml, string[] order, string? name = null)
    {
        var rank = Array.IndexOf(order, name ?? NameOf(xml));
        if (rank < 0) rank = order.Length;
        if (parent.ContentStart == parent.End)
        {
            Tag(parent).Inside.Add((rank, xml));
            return;
        }
        XElem? after = null;
        foreach (var c in parent.Children)
            if (Array.IndexOf(order, c.Name) is var r && r >= 0 && r <= rank) after = c;
        var at = after?.End ?? parent.ContentStart;
        _changes.Add(new Change(at, at, rank, _changes.Count, xml));
    }

    /// <summary>Adds a child as the last one.</summary>
    public void Append(XElem parent, string xml)
    {
        if (parent.ContentStart == parent.End) Tag(parent).Inside.Add((int.MaxValue, xml));
        else _changes.Add(new Change(parent.ContentEnd, parent.ContentEnd, int.MaxValue, _changes.Count, xml));
    }

    private static string NameOf(string xml) => xml[1..xml.IndexOfAny([' ', '>', '/', '\t', '\r', '\n'])];

    /// <summary>The element's new text.</summary>
    public string Apply() => Apply(of.Element.Start, of.Element.End);

    /// <summary>The new text of a stretch of the source that holds all changes.</summary>
    public string Apply(int from, int to)
    {
        if (!Any) return of.Source[from..to];
        foreach (var t in _tags.Values) _changes.Add(new Change(t.Element.Start, t.Element.ContentStart, 0, _changes.Count, Write(t)));
        _tags.Clear();
        var sb = new StringBuilder(to - from + 256);
        var at = from;
        // what is put in at a place comes before what is replaced there
        foreach (var c in _changes.OrderBy(static c => c.Start).ThenBy(static c => c.End > c.Start).ThenBy(static c => c.Rank).ThenBy(static c => c.Order))
        {
            if (c.Start < at) continue; // inside something already replaced
            sb.Append(of.Source, at, c.Start - at).Append(c.Text);
            at = c.End;
        }
        return sb.Append(of.Source, at, to - at).ToString();
    }

    private string Write(TagChange t)
    {
        var e = t.Element;
        var empty = e.ContentStart == e.End && of.Source[e.End - 2] == '/';
        var tag = of.Source.AsSpan(e.Start, e.ContentStart - e.Start - (empty ? 2 : 1)).TrimEnd().ToString();
        foreach (var (name, value) in t.Attributes) tag = WithAttribute(tag, name, value);
        if (!empty) return tag + ">";
        if (t.Inside.Count == 0) return tag + "/>";
        var end = tag.IndexOfAny([' ', '\t', '\r', '\n']);
        return tag + ">" + string.Concat(t.Inside.OrderBy(static i => i.Rank).Select(static i => i.Xml)) + "</" + (end < 0 ? tag[1..] : tag[1..end]) + ">";
    }

    /// <summary>A start tag without its end ("&lt;a:x b="1"") with one attribute changed.</summary>
    internal static string WithAttribute(string tag, string name, string? value)
    {
        var i = 1;
        while (i < tag.Length)
        {
            // the next attribute: [from, nameEnd) = "[valueStart, valueEnd)"
            while (i < tag.Length && !char.IsWhiteSpace(tag[i])) i++;
            var from = i;
            while (i < tag.Length && char.IsWhiteSpace(tag[i])) i++;
            var nameStart = i;
            while (i < tag.Length && tag[i] != '=' && !char.IsWhiteSpace(tag[i])) i++;
            var nameEnd = i;
            while (i < tag.Length && tag[i] is not ('"' or '\'')) i++;
            if (i >= tag.Length) break;
            var close = tag.IndexOf(tag[i], i + 1);
            if (close < 0) break;
            if (tag.AsSpan(nameStart, nameEnd - nameStart).SequenceEqual(name))
                return value is null ? string.Concat(tag.AsSpan(0, from), tag.AsSpan(close + 1)) : string.Concat(tag.AsSpan(0, i), "\"" + XmlText.Attr(value) + "\"", tag.AsSpan(close + 1));
            i = close + 1;
        }
        return value is null ? tag : $"{tag} {name}=\"{XmlText.Attr(value)}\"";
    }
}

/// <summary>The order in which the schema wants the children of elements that get changed.</summary>
internal static class Orders
{
    public static readonly string[] Fills = ["a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill"];
    public static readonly string[] Geometry = ["a:custGeom", "a:prstGeom"];
    public static readonly string[] Effects = ["a:effectLst", "a:effectDag"];
    public static readonly string[] ShapeProperties = ["a:xfrm", .. Geometry, .. Fills, "a:ln", .. Effects, "a:scene3d", "a:sp3d", "a:extLst"];
    public static readonly string[] Line = [.. Fills, "a:prstDash", "a:custDash", "a:round", "a:bevel", "a:miter", "a:headEnd", "a:tailEnd", "a:extLst"];
    public static readonly string[] Dashes = ["a:prstDash", "a:custDash"];
    public static readonly string[] Bullet = ["a:buNone", "a:buAutoNum", "a:buChar", "a:buBlip"];
    public static readonly string[] BulletColor = ["a:buClrTx", "a:buClr"];
    public static readonly string[] BulletSize = ["a:buSzTx", "a:buSzPct", "a:buSzPts"];
    public static readonly string[] BulletFont = ["a:buFontTx", "a:buFont"];
    public static readonly string[] Paragraph = ["a:lnSpc", "a:spcBef", "a:spcAft", .. BulletColor, .. BulletSize, .. BulletFont, .. Bullet, "a:tabLst", "a:defRPr", "a:extLst"];
    public static readonly string[] Run =
    [
        "a:ln", .. Fills, .. Effects, "a:highlight", "a:uLnTx", "a:uLn", "a:uFillTx", "a:uFill", "a:latin", "a:ea", "a:cs", "a:sym", "a:hlinkClick", "a:hlinkMouseOver", "a:rtl", "a:extLst",
    ];
    public static readonly string[] Autofit = ["a:noAutofit", "a:normAutofit", "a:spAutoFit"];
    public static readonly string[] Body = ["a:prstTxWarp", .. Autofit, "a:scene3d", "a:sp3d", "a:flatTx", "a:extLst"];
    public static readonly string[] TextBody = ["a:bodyPr", "a:lstStyle", "a:p"];
    public static readonly string[] ListStyle = ["a:defPPr", "a:lvl1pPr", "a:lvl2pPr", "a:lvl3pPr", "a:lvl4pPr", "a:lvl5pPr", "a:lvl6pPr", "a:lvl7pPr", "a:lvl8pPr", "a:lvl9pPr", "a:extLst"];
    public static readonly string[] Cell = ["a:lnL", "a:lnR", "a:lnT", "a:lnB", "a:lnTlToBr", "a:lnBlToTr", "a:cell3D", .. Fills, "a:headers", "a:extLst"];
    public static readonly string[] Table = [.. Fills, .. Effects, "a:tableStyle", "a:tableStyleId", "a:extLst"];
    public static readonly string[] BlipFill = ["a:blip", "a:srcRect", "a:tile", "a:stretch"];
    public static readonly string[] Drawn = ["a:hlinkClick", "a:hlinkHover", "a:extLst"];
    public static readonly string[] ShapeParts = ["p:nvSpPr", "p:nvPicPr", "p:nvCxnSpPr", "p:blipFill", "p:spPr", "p:style", "p:txBody", "p:extLst"];
    public static readonly string[] NonVisual = ["p:ph", "a:audioCd", "a:wavAudioFile", "a:audioFile", "a:videoFile", "a:quickTimeFile", "p:custDataLst", "p:extLst"];
    public static readonly string[] Common = ["p:bg", "p:spTree", "p:custDataLst", "p:controls", "p:extLst"];

    /// <summary>The root of a slide, layout, master, notes page: one list serves all.</summary>
    public static readonly string[] Page =
    [
        "p:cSld", "p:clrMap", "p:clrMapOvr", "p:sldLayoutIdLst", "p:transition", "mc:AlternateContent", "p:timing", "p:hf", "p:notesStyle", "p:txStyles", "p:extLst",
    ];

    public static readonly string[] Presentation =
    [
        "p:sldMasterIdLst", "p:notesMasterIdLst", "p:handoutMasterIdLst", "p:sldIdLst", "p:sldSz", "p:notesSz", "p:smartTags", "p:embeddedFontLst", "p:custShowLst", "p:photoAlbum", "p:custDataLst", "p:kinsoku",
        "p:defaultTextStyle", "p:modifyVerifier", "p:extLst",
    ];

    /// <summary>p:showPr.</summary>
    public static readonly string[] Show = ["p:present", "p:browse", "p:kiosk", "p:sldAll", "p:sldRg", "p:custShow", "p:penClr", "p:extLst"];
    public static readonly string[] PresentationProperties = ["p:htmlPubPr", "p:webPr", "p:prnPr", "p:showPr", "p:clrMru", "p:extLst"];
}
