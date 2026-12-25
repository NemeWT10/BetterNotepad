using System.Globalization;
using System.Text;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Drawing;

/// <summary>A color for an object: a slot of the theme ("accent1") with a tint from -1 to 1, or a fixed one. Without a color: none.</summary>
public readonly record struct ObjectColor(Rgba? Color, string? Slot = null, double Tint = 0);

/// <summary>What a picture, shape or group says about itself; sizes in EMU, angles in degrees clockwise.</summary>
public sealed record ObjectState
{
    public double Rotation { get; init; }
    public bool FlipH { get; init; }
    public bool FlipV { get; init; }
    public long Width { get; init; }
    public long Height { get; init; }
    /// <summary>Resizing keeps the proportions.</summary>
    public bool Locked { get; init; }
    /// <summary>What is cut off, as parts of the whole picture.</summary>
    public (double Left, double Top, double Right, double Bottom) Crop { get; init; }
    /// <summary>Points; null = the element names none of its own.</summary>
    public double? LineWidth { get; init; }
    public string? Dash { get; init; }

    /// <summary>
    /// Excel anchors an object turned by about a quarter to the cells its turned box covers. True when a box of this size (pixels at
    /// 100 %) is that turned one: the object itself is as wide as the box is high.
    /// </summary>
    public bool LiesIn(double boxWidth, double boxHeight)
    {
        if (!IsQuarter(Rotation) || Width <= 0 || Height <= 0) return false;
        double w = Width / (double)Units.EmuPerPixel, h = Height / (double)Units.EmuPerPixel;
        return Math.Abs(boxWidth - h) + Math.Abs(boxHeight - w) < Math.Abs(boxWidth - w) + Math.Abs(boxHeight - h);
    }

    /// <summary>Turned so far that its box lies on its side.</summary>
    public static bool IsQuarter(double rotation) => Math.Abs(rotation % 180) is >= 45 and < 135;
}

/// <summary>
/// Changes the DrawingML of a picture, shape, connector or group: fill, outline, turning, mirroring, cropping, size. Everything else
/// stays letter for letter. Works on any text the object stands in, as long as the namespaces are declared there.
/// </summary>
public sealed class ObjectEditor
{
    private static readonly string[] Fills = ["a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill"];
    private static readonly string[] Effects = ["a:effectLst", "a:effectDag", "a:scene3d", "a:sp3d"];
    private static readonly string[] Order = ["a:xfrm", "a:custGeom", "a:prstGeom", .. Fills, "a:ln", .. Effects, "a:extLst"];
    private static readonly string[] Kinds = ["pic", "sp", "cxnSp", "grpSp", "graphicFrame", "wsp", "wgp"];
    private readonly XElem _root, _object;

    public ObjectEditor(string xml)
    {
        Xml = xml;
        _root = XmlParser.Parse(xml);
        _object = Find(_root) ?? throw new System.IO.InvalidDataException("There is no drawing object.");
    }

    public string Xml { get; }

    /// <summary>The object's element.</summary>
    public XElem Object => _object;

    public ObjectState State => StateOf(_object);

    private static XElem? Find(XElem e)
    {
        if (Kinds.Contains(e.Local)) return e;
        foreach (var c in e.Children)
            if (Find(c) is { } found) return found;
        return null;
    }

    private static XElem? Named(XElem o, string local) => o.Children.FirstOrDefault(c => c.Local == local);

    private static XElem? Properties(XElem o) => o.Children.FirstOrDefault(static c => c.Local is "spPr" or "grpSpPr");

    /// <summary>The object, or everything drawn in a group.</summary>
    private static IEnumerable<XElem> Drawn(XElem o) => o.Local is "grpSp" or "wgp" ? o.Children.Where(static c => Kinds.Contains(c.Local)).SelectMany(Drawn) : [o];

    public static ObjectState StateOf(XElem o)
    {
        var p = Properties(o);
        var x = p?.Child("a:xfrm") ?? Named(o, "xfrm");
        var ext = x?.Child("a:ext");
        var crop = Named(o, "blipFill")?.Child("a:srcRect");
        var ln = p?.Child("a:ln");
        double Part(string side) => (crop?.Double(side) ?? 0) / 100000;
        return new ObjectState
        {
            Rotation = ((x?.Double("rot") ?? 0) / 60000 % 360 + 360) % 360, FlipH = x?.Bool("flipH") == true, FlipV = x?.Bool("flipV") == true,
            Width = ext?.Long("cx") ?? 0, Height = ext?.Long("cy") ?? 0, Locked = Locks(o)?.Bool("noChangeAspect") == true, Crop = (Part("l"), Part("t"), Part("r"), Part("b")),
            LineWidth = ln?.Double("w") is { } w ? w / Units.EmuPerPoint : null, Dash = ln?.Child("a:prstDash")?["val"],
        };
    }

    private ObjectEditor Change(Action<XmlPatch> change)
    {
        var p = new XmlPatch(Xml, _root, charts: false);
        change(p);
        var next = p.Apply();
        return next == Xml ? this : new ObjectEditor(next);
    }

    // ───────────── fill and outline ─────────────

    /// <summary>The fill of a shape (or of all in a group); no color = see-through.</summary>
    public ObjectEditor SetFill(ObjectColor color) => Change(p =>
    {
        foreach (var o in Drawn(_object))
            if (o.Local != "cxnSp" && Properties(o) is { } props) PutFill(p, props, FillXml(color), Order);
    });

    /// <summary>The outline; what is null stays as it is. <paramref name="width"/> in points, <paramref name="dash"/> by its DrawingML name ("sysDash").</summary>
    public ObjectEditor SetLine(ObjectColor? color = null, double? width = null, string? dash = null) => Change(p =>
    {
        foreach (var o in Drawn(_object))
            if (Properties(o) is { } props) p.Set(props, "a:ln", LineXml(Xml, props.Child("a:ln"), Named(o, "style") is not null, color, width, dash), Order);
    });

    internal static void PutFill(XmlPatch p, XElem props, string xml, string[] order)
    {
        if (props.Children.FirstOrDefault(static c => Fills.Contains(c.Name)) is { } old) p.Replace(old, xml);
        else p.Set(props, xml[1..xml.IndexOfAny([' ', '>', '/'])], xml, order);
    }

    /// <summary>a:solidFill or a:noFill.</summary>
    internal static string FillXml(ObjectColor c)
    {
        if (c.Color is not { } rgb) return "<a:noFill/>";
        if (c.Slot is not { } slot) return $"<a:solidFill><a:srgbClr val=\"{(rgb.Value & 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture)}\"/></a:solidFill>";
        // drawings name ground and text by their use
        slot = slot switch { "lt1" => "bg1", "dk1" => "tx1", "lt2" => "bg2", "dk2" => "tx2", _ => slot };
        static string Part(double v) => ((int)Math.Round(v * 100000)).ToString(CultureInfo.InvariantCulture);
        var change = c.Tint > 0 ? $"<a:lumMod val=\"{Part(1 - c.Tint)}\"/><a:lumOff val=\"{Part(c.Tint)}\"/>" : c.Tint < 0 ? $"<a:lumMod val=\"{Part(1 + c.Tint)}\"/>" : "";
        return change.Length == 0 ? $"<a:solidFill><a:schemeClr val=\"{slot}\"/></a:solidFill>" : $"<a:solidFill><a:schemeClr val=\"{slot}\">{change}</a:schemeClr></a:solidFill>";
    }

    /// <summary>An a:ln made of the old one and what is new; joins, caps and arrow heads stay.</summary>
    /// <param name="styled">The object's style gives a line where its own element says nothing.</param>
    internal static string LineXml(string source, XElem? ln, bool styled, ObjectColor? color, double? width, string? dash)
    {
        string Keep(params string[] names) => ln?.Children.FirstOrDefault(c => names.Contains(c.Name)) is { } c ? source[c.Start..c.End] : "";
        var fill = color is { } k ? FillXml(k) : Keep(Fills);
        // a width or dash alone would show nothing on an object without a line
        if (color is null && (fill.Length == 0 && !styled || fill.StartsWith("<a:noFill", StringComparison.Ordinal))) fill = FillXml(new ObjectColor(Rgba.Black, "dk1"));
        var tag = new StringBuilder("<a:ln");
        var w = width is { } v ? Units.PtToEmu(v).ToString(CultureInfo.InvariantCulture) : ln?["w"] ?? (styled ? null : "9525");
        if (w is not null) tag.Append(" w=\"").Append(w).Append('"');
        foreach (var a in new[] { "cap", "cmpd", "algn" })
            if (ln?[a] is { } value) tag.Append(' ').Append(a).Append("=\"").Append(XmlText.Attr(value)).Append('"');
        tag.Append('>').Append(fill).Append(dash is null ? Keep("a:prstDash", "a:custDash") : $"<a:prstDash val=\"{XmlText.Attr(dash)}\"/>");
        return tag.Append(Keep("a:round", "a:bevel", "a:miter")).Append(Keep("a:headEnd")).Append(Keep("a:tailEnd")).Append("</a:ln>").ToString();
    }

    // ───────────── place ─────────────

    /// <summary>Turned to an angle, in degrees clockwise.</summary>
    public ObjectEditor SetRotation(double degrees) => Frame(rotation: degrees);

    /// <summary>Mirrored as it is seen: a turned object turns to the other side as well.</summary>
    public ObjectEditor Flip(bool vertical)
    {
        var s = State;
        return Frame(-s.Rotation, vertical ? s.FlipH : !s.FlipH, vertical ? !s.FlipV : s.FlipV);
    }

    /// <summary>Its own size, as it is without being turned.</summary>
    public ObjectEditor SetSize(long width, long height) => Frame(size: (width, height));

    private ObjectEditor Frame(double? rotation = null, bool? flipH = null, bool? flipV = null, (long Width, long Height)? size = null) => Change(p =>
    {
        if (Properties(_object) is not { } props) return;
        var s = State;
        var x = props.Child("a:xfrm");
        string Kept(string name) => x?.Child(name) is { } c ? Xml[c.Start..c.End] : "";
        var turned = ((rotation ?? s.Rotation) % 360 + 360) % 360;
        var rot = (int)Math.Round(turned * 60000) % 21600000;
        var tag = new StringBuilder("<a:xfrm");
        if (rot != 0) tag.Append(CultureInfo.InvariantCulture, $" rot=\"{rot}\"");
        if (flipH ?? s.FlipH) tag.Append(" flipH=\"1\"");
        if (flipV ?? s.FlipV) tag.Append(" flipV=\"1\"");
        var (w, h) = size ?? (s.Width, s.Height);
        var off = Kept("a:off");
        tag.Append('>').Append(off.Length > 0 ? off : "<a:off x=\"0\" y=\"0\"/>").Append(CultureInfo.InvariantCulture, $"<a:ext cx=\"{w}\" cy=\"{h}\"/>");
        p.Set(props, "a:xfrm", tag.Append(Kept("a:chOff")).Append(Kept("a:chExt")).Append("</a:xfrm>").ToString(), Order);
    });

    /// <summary>xdr:cNvPicPr and the like: what kind of object it is, with its locks.</summary>
    private static XElem? Nature(XElem o) =>
        o.Children.FirstOrDefault(static c => c.Local.StartsWith("nv", StringComparison.Ordinal))
            ?.Children.FirstOrDefault(static c => c.Local.StartsWith("cNv", StringComparison.Ordinal) && c.Local != "cNvPr");

    private static XElem? Locks(XElem o) => Nature(o)?.Children.FirstOrDefault(static c => c.Local.EndsWith("Locks", StringComparison.Ordinal));

    /// <summary>Resizing keeps the proportions, or not.</summary>
    public ObjectEditor SetLock(bool on) => Change(p =>
    {
        if (Nature(_object) is not { } holder) return;
        var old = Locks(_object);
        var name = old?.Name ?? holder.Local switch
        { "cNvPicPr" => "a:picLocks", "cNvSpPr" => "a:spLocks",
            "cNvCxnSpPr" => "a:cxnSpLocks", "cNvGrpSpPr" => "a:grpSpLocks", _ => "a:graphicFrameLocks" };
        var others = old?.Attrs.Where(static a => a.Name != "noChangeAspect" && !a.Name.StartsWith("xmlns", StringComparison.Ordinal))
            .Select(static a => $" {a.Name}=\"{XmlText.Attr(a.Value)}\"") ?? [];
        var xml = $"<{name}{(on ? " noChangeAspect=\"1\"" : "")}{string.Concat(others)}/>";
        if (old is not null) p.Replace(old, xml);
        else if (on) p.Set(holder, name, xml, [name, "a:stCxn", "a:endCxn", "a:extLst"]);
    });

    // ───────────── text ─────────────

    /// <summary>What an object that has or can take text is called by: the numbers of the children that lead to it from the object (none = the object itself).</summary>
    public static IEnumerable<int[]> TextPlaces(XElem o)
    {
        if (o.Local is "sp") return [[]];
        return o.Local is not "grpSp" ? [] : o.Children.SelectMany(static (c, i) => TextPlaces(c).Select(inner => (int[])[i, .. inner]));
    }

    public static XElem? At(XElem o, IReadOnlyList<int> path)
    {
        XElem? e = o;
        foreach (var i in path) e = e is not null && i < e.Children.Count ? e.Children[i] : null;
        return e;
    }

    public static XElem? TextBodyOf(XElem shape) => Named(shape, "txBody");

    /// <summary>The text of a shape; one without any has an empty paragraph as Office begins it.</summary>
    /// <param name="language">Of new text ("pl-PL").</param>
    public DrawingText TextOf(IReadOnlyList<int> path, string language = "en-US")
    {
        var shape = At(_object, path) ?? _object;
        if (TextBodyOf(shape) is { } body) return DrawingText.Read(Xml, _root, body);
        var box = Nature(shape)?.Bool("txBox") == true;
        var xml = $"<w xmlns:a=\"{Namespaces.A}\">{ShapeBuilder.TextBody("a:txBody", "", box, language)}</w>";
        var root = XmlParser.Parse(xml);
        return DrawingText.Read(xml, root, root.Children[0]);
    }

    /// <summary>Another text in a shape: only paragraphs that are different are written anew.</summary>
    public ObjectEditor SetText(IReadOnlyList<int> path, DrawingText text) => Change(p =>
    {
        if (At(_object, path) is not { Local: "sp" } shape) return;
        var now = text.Paragraphs;
        if (TextBodyOf(shape) is not { } body)
        {
            var tag = Xml[(shape.Start + 1)..(shape.Start + 1 + Xml.AsSpan(shape.Start + 1).IndexOfAny(" >/\r\n\t"))];
            var name = tag[..(tag.IndexOf(':') + 1)] + "txBody";
            var made = ShapeBuilder.TextBody(name, "", Nature(shape)?.Bool("txBox") == true);
            made = string.Concat(made.AsSpan(0, made.IndexOf("<a:p>", StringComparison.Ordinal)), string.Concat(now.Select(text.Write)), $"</{name}>");
            var after = Named(shape, "style") ?? Properties(shape);
            if (after is not null) p.Splice(after.End, after.End, made.Insert(name.Length + 1, Declared(shape) ? "" : $" xmlns:a=\"{Namespaces.A}\""));
            return;
        }
        var old = body.Children.Where(static c => c.Name == "a:p").ToArray();
        string Slice(XElem e) => Xml[e.Start..e.End];
        int head = 0, tail = 0, least = Math.Min(old.Length, now.Count);
        while (head < least && text.Write(now[head]) == Slice(old[head])) head++;
        while (tail < least - head && text.Write(now[^(tail + 1)]) == Slice(old[^(tail + 1)])) tail++;
        if (head + tail == old.Length && old.Length == now.Count) return;
        var start = head < old.Length - tail ? old[head].Start : head > 0 ? old[head - 1].End : old.Length > 0 ? old[0].Start : body.ContentEnd;
        var end = head < old.Length - tail ? old[^(tail + 1)].End : start;
        var last = now.Count - tail - 1;
        p.Splice(start, end, string.Concat(now.Take(now.Count - tail).Skip(head).Select((x, i) => text.Write(x) + (head + i < last ? x.After : ""))));
    });

    private bool Declared(XElem inner) => TagText.DeclarationsFor(Xml, _root, inner).Contains("xmlns:a=", StringComparison.Ordinal);

    /// <summary>Text at the top ("t"), in the middle ("ctr") or at the bottom ("b") of a shape.</summary>
    public ObjectEditor SetTextAnchor(IReadOnlyList<int> path, string how) => ChangeBody(path, (p, b) => p.Splice(b.Start, b.End, TagText.Set(Xml[b.Start..b.End], "anchor", how)));

    /// <summary>The shape follows the height of its text, or keeps its size.</summary>
    public ObjectEditor SetAutoFit(IReadOnlyList<int> path, bool on) => ChangeBody(path, (p, b) =>
    {
        var xml = on ? "<a:spAutoFit/>" : "<a:noAutofit/>";
        if (b.Children.FirstOrDefault(static c => c.Name is "a:noAutofit" or "a:normAutofit" or "a:spAutoFit") is { } old) p.Replace(old, xml);
        else p.Set(b, "a:spAutoFit", xml, ["a:prstTxWarp", "a:spAutoFit"]);
    });

    private ObjectEditor ChangeBody(IReadOnlyList<int> path, Action<XmlPatch, XElem> change) => Change(p =>
    {
        if (At(_object, path) is { } shape && TextBodyOf(shape)?.Child("a:bodyPr") is { } b) change(p, b);
    });

    // ───────────── pictures ─────────────

    private XElem? Blip => Named(_object, "blipFill")?.Child("a:blip");

    /// <summary>The parts of the whole picture that are cut off at its sides.</summary>
    public ObjectEditor SetCrop(double left, double top, double right, double bottom) => Change(p =>
    {
        if (Named(_object, "blipFill") is not { } fill) return;
        static string Side(string name, double v) => Math.Round(v * 100000) is var n && n != 0 ? string.Create(CultureInfo.InvariantCulture, $" {name}=\"{n}\"") : "";
        var sides = Side("l", left) + Side("t", top) + Side("r", right) + Side("b", bottom);
        p.Set(fill, "a:srcRect", sides.Length == 0 ? null : $"<a:srcRect{sides}/>", ["a:blip", "a:srcRect", "a:tile", "a:stretch"]);
    });

    /// <summary>Another picture in the same frame; <paramref name="relId"/> is its link in the part the object stands in.</summary>
    public ObjectEditor SetPicture(string relId) => Change(p =>
    {
        if (Blip is { } blip) p.Replace(blip, $"<a:blip xmlns:r=\"{Namespaces.R}\" r:embed=\"{XmlText.Attr(relId)}\"/>");
    });

    /// <summary>The picture as it is in its file: uncropped, upright, without outline, shadow and recoloring.</summary>
    public ObjectEditor ResetPicture() => SetCrop(0, 0, 0, 0).Frame(0, false, false).Plain();

    private ObjectEditor Plain() => Change(p =>
    {
        foreach (var c in Properties(_object)?.Children ?? [])
            if (Fills.Contains(c.Name) || Effects.Contains(c.Name) || c.Name == "a:ln") p.Remove(c);
        if (Named(_object, "style") is { } style) p.Remove(style);
        foreach (var c in Blip?.Children ?? [])
        {
            if (c.Name != "a:extLst") p.Remove(c);
            else
                foreach (var ext in c.Children)
                    if (Named(ext, "imgProps") is not null) p.Remove(ext); // recolored by Office
        }
    });
}
