using System.Text;
using BetterNotepad.Office.Legacy.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.PowerPoint;

/// <summary>A box in EMU.</summary>
internal readonly record struct PptBox(long X, long Y, long Width, long Height)
{
    public bool Near(PptBox o) => Math.Abs(X - o.X) < 2400 && Math.Abs(Y - o.Y) < 2400 && Math.Abs(Width - o.Width) < 2400 && Math.Abs(Height - o.Height) < 2400;

    public long Distance(PptBox o) => Math.Abs(X - o.X) + Math.Abs(Y - o.Y) + Math.Abs(X + Width - o.X - o.Width) + Math.Abs(Y + Height - o.Y - o.Height);
}

/// <summary>A placeholder of a layout or master: what one on a slide gets from it.</summary>
/// <param name="Type">As in p:ph, "" for content of any kind.</param>
/// <param name="Levels">Nine levels of text, everything under them included.</param>
/// <param name="Body">Attributes of a:bodyPr.</param>
internal sealed record PptPlace(string Type, uint Index, bool Upright, PptBox Box, PptLook[] Levels, Dictionary<string, string> Body)
{
    public const uint None = uint.MaxValue;

    public string Xml(string? size = null) => $"<p:ph{(Type.Length == 0 ? "" : $" type=\"{Type}\"")}{(Upright ? " orient=\"vert\"" : "")}{(size is null ? "" : $" sz=\"{size}\"")}{(Index == 0 ? "" : FormattableString.Invariant($" idx=\"{Index}\""))}/>";

    public static bool IsTitle(string type) => type is "title" or "ctrTitle";

    public static bool IsFooter(string type) => type is "dt" or "ftr" or "sldNum" or "hdr";

    /// <summary>Whether a placeholder of one type can stand for one of the other.</summary>
    public bool Suits(string type) => IsTitle(type) ? IsTitle(Type) : IsFooter(type) || type == "sldImg" ? Type == type : !IsTitle(Type) && !IsFooter(Type) && Type != "sldImg";

    /// <summary>The type of an old placeholder by its number, and whether its text runs down.</summary>
    public static (string? Type, bool Upright) Of(int number) => number switch
    {
        1 or 13 => ("title", false), 3 or 15 => ("ctrTitle", false), 4 or 16 => ("subTitle", false), 2 or 14 or 6 or 12 => ("body", false), 5 or 11 => ("sldImg", false), 7 => ("dt", false), 8 => ("sldNum", false),
        9 => ("ftr", false), 10 => ("hdr", false), 17 => ("title", true), 18 => ("body", true), 19 => ("", false), 20 => ("chart", false), 21 => ("tbl", false), 22 => ("clipArt", false), 23 => ("dgm", false),
        24 => ("media", false), 25 => ("", true), 26 => ("pic", false), _ => (null, false),
    };
}

/// <summary>Writes the shapes of a page as elements of p:spTree.</summary>
internal sealed class PptShapes(PptPage page, Func<string, bool, PptBox, PptPlace?> placeOf, Func<int, List<EscherRecord>?> outline)
{
    private const int MaxShapes = 100_000;

    private readonly PptInk _ink = new(page);

    /// <summary>For masters and layouts: their placeholders as they become, for the pages that stand on them. Null on slides.</summary>
    public List<PptPlace>? Making { get; init; }

    private int _count;

    /// <summary>EMU for one unit of the group being written.</summary>
    private double _unit = Unit;

    private const double Unit = 1587.5;

    /// <summary>The placeholders written, in their order.</summary>
    public List<(string Type, bool Upright, PptBox Box)> Written { get; } = [];

    /// <summary>A place without text, for the picture of the slide on notes: only where it is.</summary>
    private void Keep(PptPlace? place, PptBox box)
    {
        if (place?.Type == "sldImg") Making?.Add(place with { Box = box });
    }

    /// <summary>All shapes of a drawing. The first one is the group around them all.</summary>
    public string Write(EscherRecord? drawing)
    {
        var sb = new StringBuilder();
        var tree = drawing?.Child(EscherRecord.Drawing);
        foreach (var root in tree?.All(EscherRecord.Group) ?? [])
        {
            Number(root);
            foreach (var r in root.Children.Skip(1)) sb.Append(One(r, tree!.Child(0xF005)));
        }
        return sb.ToString();
    }

    /// <summary>Shapes get their numbers before any is written: connectors and animations name others that come later.</summary>
    private void Number(EscherRecord group)
    {
        foreach (var r in group.Children)
        {
            var head = Head(r);
            if (head is null || ReferenceEquals(r, group.Children[0]) || page.Shapes.Count >= MaxShapes) continue;
            var old = head.Child(EscherRecord.ShapeInfo)?.Int(0) ?? 0;
            var wanted = head.Child(EscherRecord.ClientData)?.Child(Ppt.NewShapeId)?.Int(0) ?? old & 0x3FF;
            page.Shapes.TryAdd(old, new PptShape(page.NewId(wanted is > 1 and < 1 << 24 ? wanted : 0), null));
            if (r.Type == EscherRecord.Group) Number(r);
        }
    }

    public static EscherRecord? Head(EscherRecord r) => r.Type == EscherRecord.Shape ? r : r.Type == EscherRecord.Group && r.Children.Count > 0 && r.Children[0].Type == EscherRecord.Shape ? r.Children[0] : null;

    private int IdOf(EscherRecord head) => page.Shapes.TryGetValue(head.Child(EscherRecord.ShapeInfo)?.Int(0) ?? 0, out var s) ? s.Id : page.NewId();

    /// <summary>Where a shape stands: on the page, or in the units of the group around it.</summary>
    public static PptBox BoxOf(EscherRecord shape, double unit = Unit)
    {
        int l, t, r, b;
        if (shape.Child(EscherRecord.ChildAnchor) is { } child) (l, t, r, b) = (child.Int(0), child.Int(4), child.Int(8), child.Int(12));
        else if (shape.Child(EscherRecord.ClientAnchor) is { } anchor)
            (t, l, r, b) = anchor.Data.Length >= 16 ? (anchor.Int(0), anchor.Int(4), anchor.Int(8), anchor.Int(12)) : (anchor.I16(0), anchor.I16(2), anchor.I16(4), anchor.I16(6));
        else return default;
        long Of(long v) => (long)Math.Round(Math.Clamp(v * unit, -int.MaxValue, int.MaxValue));
        return new(Of(Math.Min(l, r)), Of(Math.Min(t, b)), Of(Math.Abs((long)r - l)), Of(Math.Abs((long)b - t)));
    }

    /// <summary>The place of a shape as a:xfrm. A mirrored one turns the other way round in the old format.</summary>
    public static string Transform((long X, long Y, long W, long H) box, EscherOptions options, int flags, string inner = "")
    {
        var b = ShapeLook.Frame(box, options);
        var angle = options.Get(4) / 65536.0 * ((flags & 0xC0) is 0x40 or 0x80 ? -1 : 1);
        var turn = ((long)Math.Round(angle * 60000) % 21600000 + 21600000) % 21600000;
        return $"<a:xfrm{(turn != 0 ? $" rot=\"{turn.S()}\"" : "")}{((flags & 0x40) != 0 ? " flipH=\"1\"" : "")}{((flags & 0x80) != 0 ? " flipV=\"1\"" : "")}><a:off x=\"{b.X.S()}\" y=\"{b.Y.S()}\"/><a:ext cx=\"{b.W.S()}\" cy=\"{b.H.S()}\"/>{inner}</a:xfrm>";
    }

    private string One(EscherRecord r, EscherRecord? rules)
    {
        if (++_count > MaxShapes || Head(r) is not { } head) return "";
        var options = new EscherOptions(head);
        var info = head.Child(EscherRecord.ShapeInfo);
        if (info is null || (info.Int(4) & 0x408) != 0) return "";
        return r.Type == EscherRecord.Group ? Group(r, head, options, info, rules) : Single(r, options, info, rules);
    }

    // ───────────── groups ─────────────

    private string Group(EscherRecord r, EscherRecord head, EscherOptions options, EscherRecord info, EscherRecord? rules)
    {
        var id = IdOf(head);
        var (x, y, w, h) = BoxOf(head, _unit);
        var place = PlaceXml(head, options);
        if (PptModern.Read(options.Data(0x3A9)) is { } modern)
        {
            // a shape with effects older versions do not know is a group for them: its picture and its text
            if ((modern.Frame(page, id, Names(head, options, id, "Object"), place)
                ?? modern.Shape(page, id, Names(head, options, id, "Shape"), place, r.Children.Skip(1).Select(TextOf).FirstOrDefault(static t => t is not null), new PptBox(x, y, w, h), options)) is { } whole) return whole;
        }
        if ((options.Get(0x39F) & 1) != 0 && new PptTable(_ink, this).Write(r, new PptBox(x, y, w, h), id, Names(head, options, id, "Table"), place) is { } table) return table;
        var box = head.Child(EscherRecord.GroupBox);
        // a group may count in units of its own; since 2007 those are often EMU already
        var around = _unit;
        _unit = Enumerable.Range(0, 4).Any(i => Math.Abs((long)(box?.Int(i * 4) ?? 0)) > 300_000) ? 1 : Unit;
        long Of(int at) => (long)Math.Round((box?.Int(at) ?? 0) * _unit);
        long left = Of(0), top = Of(4), right = Of(8), bottom = Of(12);
        var inner = $"<a:chOff x=\"{left.S()}\" y=\"{top.S()}\"/><a:chExt cx=\"{Math.Max(0, right - left).S()}\" cy=\"{Math.Max(0, bottom - top).S()}\"/>";
        var sb = new StringBuilder($"<p:grpSp><p:nvGrpSpPr>{Names(head, options, id, "Group")}<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>{Transform((x, y, w, h), options, info.Int(4), inner)}</p:grpSpPr>");
        foreach (var c in r.Children.Skip(1)) sb.Append(One(c, rules));
        _unit = around;
        return sb.Append("</p:grpSp>").ToString();
    }

    // ───────────── names, places ─────────────

    public string Names(EscherRecord shape, EscherOptions options, int id, string kind)
    {
        var name = options.Text(0x380) is { Length: > 0 } n ? n : $"{kind} {(id - 1).S()}";
        var about = options.Text(0x381);
        var actions = new StringBuilder();
        foreach (var a in shape.Child(EscherRecord.ClientData)?.All(Ppt.Action) ?? []) actions.Append(page.Deck.Links.Write(a, page, false));
        return $"<p:cNvPr id=\"{id.S()}\" name=\"{XmlText.Attr(name)}\"{(about.Length > 0 ? $" descr=\"{XmlText.Attr(about)}\"" : "")}{(options.Flag(0x3BF, 2, false) ? " hidden=\"1\"" : "")}{(actions.Length == 0 ? "/>" : $">{actions}</p:cNvPr>")}";
    }

    private static (string? Type, bool Upright) TypeOf(EscherRecord shape)
    {
        var data = shape.Child(EscherRecord.ClientData);
        if (data?.Child(Ppt.Placeholder) is { } atom && PptPlace.Of(atom.Byte(4)) is { Type: not null } p) return p;
        // since 2007 dates, footers and numbers of slides are ordinary boxes for older versions
        return data?.Child(Ppt.NewFooterPlace) is { } footer && PptPlace.Of(footer.Byte(0)) is { Type: { } f } && PptPlace.IsFooter(f) ? (f, false) : (null, false);
    }

    private PptPlace? Place(EscherRecord shape, EscherOptions options, out string size)
    {
        size = "";
        var (type, upright) = TypeOf(shape);
        if (type is null) return null;
        var box = BoxOf(shape, _unit);
        var place = placeOf(type, upright, box);
        if (place is null) return null;
        Written.Add((type, upright, box));
        size = shape.Child(EscherRecord.ClientData)?.Child(Ppt.Placeholder).Byte(5) switch { 1 => "half", 2 => "quarter", _ => "" };
        return place;
    }

    private string PlaceXml(EscherRecord shape, EscherOptions options) => Place(shape, options, out _)?.Xml() ?? "";

    // ───────────── single shapes ─────────────

    private string Single(EscherRecord r, EscherOptions own, EscherRecord info, EscherRecord? rules)
    {
        int type = info.Instance, flags = info.Int(4), id = IdOf(r);
        var data = r.Child(EscherRecord.ClientData);
        var box = BoxOf(r, _unit);
        var place = Place(r, own, out _);
        var options = own.Over((place is not null || own.Has(0x301)) && page.Master?.ShapeOptions.GetValueOrDefault(own.Get(0x301)) is { } above ? above : null);
        var text = TextOf(r);
        page.Shapes[info.Int(0)] = new PptShape(id, text);

        if (PptModern.Read(own.Data(0x3A9)) is { } modern && modern.Shape(page, id, Names(r, own, id, "Shape"), place?.Xml(), text, box, own) is { } better)
        {
            // dates, footers and numbers of a master are stored like this: layouts and slides have to find them all the same
            if (Making is not null && place is not null) Make(text, options, place, box);
            return better;
        }

        var number = own.Get(0x104);
        if (type == 75 || (number > 0 && data?.Child(Ppt.ObjectRef) is not null)) return PictureXml(r, own, info, id, box, number, place, data);
        var line = type is 20 or (>= 32 and <= 40);
        if (line && text is not { IsEmpty: false })
        {
            return $"<p:cxnSp><p:nvCxnSpPr>{Names(r, own, id, "Line")}<p:cNvCxnSpPr>{Glue(info.Int(0), rules)}</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr>{Transform((box.X, box.Y, box.Width, box.Height), own, flags)}"
                + $"{PptGeometry.Write(type, own, box.Width, box.Height)}{_ink.Line(options)}{_ink.Shadow(options)}</p:spPr></p:cxnSp>";
        }

        Keep(place, box);
        var upside = PptGeometry.IsUpsideDown(type);
        if (upside) flags ^= 0x80;
        var sb = new StringBuilder($"<p:sp><p:nvSpPr>{Names(r, own, id, place is null ? type == 202 ? "TextBox" : "Shape" : "Placeholder")}<p:cNvSpPr{(type == 202 ? " txBox=\"1\"" : "")}>{(place is null ? "" : "<a:spLocks noGrp=\"1\"/>")}</p:cNvSpPr>"
            + $"<p:nvPr>{place?.Xml()}</p:nvPr></p:nvSpPr><p:spPr>");
        if (place is null || Making is not null || !box.Near(place.Box) || (flags & 0xC0) != 0 || own.Get(4) != 0) sb.Append(Transform((box.X, box.Y, box.Width, box.Height), own, flags));
        if (PptGeometry.Warp(type) is { } warp && own.Text(0xC0) is { Length: > 0 } letters)
            return sb.Append("<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>").Append(Letters(letters, warp, own)).Append("</p:sp>").ToString();
        if (place is null || type is not (0 or 1 or 202)) sb.Append(PptGeometry.Write(type, own, box.Width, box.Height));
        var look = place is null ? options : own;
        sb.Append(_ink.Fill(look, place is not null)).Append(_ink.Line(look, place is not null)).Append(_ink.Shadow(look)).Append("</p:spPr>");
        if ((text is not null || place is not null) && place?.Type != "sldImg") sb.Append("<p:txBody>").Append(Making is not null && place is not null ? Make(text, options, place, box) : TextXml(text, options, place, upside)).Append("</p:txBody>");
        return sb.Append("</p:sp>").ToString();
    }

    /// <summary>The text in a shape; it may stand in the outline of the presentation instead.</summary>
    public PptTextBox? TextOf(EscherRecord shape)
    {
        if (shape.Child(EscherRecord.TextBox) is not { } box) return null;
        IReadOnlyList<EscherRecord> records = box.Children;
        if (box.Child(Ppt.OutlineText) is { } reference && outline(reference.Int(0)) is { } there) records = [.. there, .. box.Children.Where(static c => c.Type != Ppt.OutlineText)];
        return new PptTextBox(records, shape.Child(EscherRecord.ClientData)?.Added("___PPT9").Find(static c => c.Type == Ppt.TextStyle9) ?? AddedOutline(box));
    }

    private EscherRecord? AddedOutline(EscherRecord box) => box.Child(Ppt.OutlineText) is { } reference ? page.Deck.AddedToOutline(page.Number, reference.Int(0)) : null;

    /// <summary>The content of a text body: how text stands in the shape, no styles of its own, paragraphs.</summary>
    public string TextXml(PptTextBox? text, EscherOptions options, PptPlace? place, bool upside = false)
    {
        return $"{BodyXml(Body(options, upside && text is { IsEmpty: false }), place?.Body)}<a:lstStyle/>{Paragraphs(text, place)}";
    }

    /// <summary>The text of a placeholder others follow: what it adds to the styles of the master stands in styles of its own.</summary>
    private string Make(PptTextBox? text, EscherOptions options, PptPlace place, PptBox box)
    {
        var styles = page.Deck.StylesOf(page.Master, text?.Type ?? PptTextType.Other);
        var levels = page.Deck.LevelsOf(styles, page);
        if (PptPlace.IsFooter(place.Type) && text is not null) levels[0] = levels[0].With(text.First(page));
        var own = new PptLook[9];
        for (var i = 0; i < 9; i++) own[i] = levels[i].Without(place.Levels[i]);
        var body = Body(options);
        var made = place with { Box = box, Body = body, Levels = [.. place.Levels.Select((l, i) => l.With(own[i]))] };
        Making!.Add(made);
        var list = string.Concat(own.Select(static (l, i) => l.Level(i)));
        return $"{BodyXml(body, place.Body)}{(list.Length == 0 ? "<a:lstStyle/>" : $"<a:lstStyle>{list}</a:lstStyle>")}{(text ?? new PptTextBox([], null)).Write(page, styles, made.Levels)}";
    }

    public string Paragraphs(PptTextBox? text, PptPlace? place) =>
        (text ?? new PptTextBox([], null)).Write(page, page.Deck.StylesOf(page.Master, text?.Type ?? PptTextType.Other), place?.Levels ?? page.Deck.DefaultLevels);

    private static readonly Dictionary<string, string> UsualBody = new(StringComparer.Ordinal)
    {
        ["lIns"] = "91440", ["tIns"] = "45720", ["rIns"] = "91440", ["bIns"] = "45720", ["anchor"] = "t", ["anchorCtr"] = "0", ["vert"] = "horz", ["wrap"] = "square", ["rot"] = "0", ["fit"] = "",
    };

    /// <summary>How text stands in a shape, as attributes of a:bodyPr; "fit" is the element inside.</summary>
    public static Dictionary<string, string> Body(EscherOptions o, bool upside = false)
    {
        var anchor = o.Get(0x87);
        var all = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["lIns"] = o.Get(0x81, 91440).S(), ["tIns"] = o.Get(0x82, 45720).S(), ["rIns"] = o.Get(0x83, 91440).S(), ["bIns"] = o.Get(0x84, 45720).S(),
            ["anchor"] = anchor switch { 1 or 4 => "ctr", 2 or 5 or 7 or 9 => "b", _ => "t" }, ["anchorCtr"] = anchor is 3 or 4 or 5 or 8 or 9 ? "1" : "0",
            ["vert"] = o.Get(0x88) switch { 1 => "eaVert", 2 => "vert270", 3 => "vert", 5 => "wordArtVert", _ => "horz" }, ["wrap"] = o.Get(0x85) == 2 ? "none" : "square",
            ["rot"] = (((o.Get(0x89) & 3) * 5400000 + (upside ? 10800000 : 0)) % 21600000).S(), ["fit"] = o.Flag(0xBF, 2, false) ? "<a:spAutoFit/>" : "",
        };
        return all;
    }

    public static string BodyXml(Dictionary<string, string> body, Dictionary<string, string>? inherited)
    {
        var sb = new StringBuilder("<a:bodyPr");
        foreach (var name in new[] { "rot", "vert", "wrap", "lIns", "tIns", "rIns", "bIns", "anchor", "anchorCtr" })
            if (body.TryGetValue(name, out var v) && v != (inherited?.GetValueOrDefault(name) ?? UsualBody[name])) sb.Append($" {name}=\"{v}\"");
        // text shrunk by its layout is stored with the sizes it has: nothing to say
        var fit = body.GetValueOrDefault("fit") is { Length: > 0 } f && f != inherited?.GetValueOrDefault("fit") ? f : "";
        return sb.Append(fit.Length == 0 ? "/>" : $">{fit}</a:bodyPr>").ToString();
    }

    public static Dictionary<string, string> ReadBody(XElem? body, Dictionary<string, string>? under)
    {
        var all = under is null ? new Dictionary<string, string>(StringComparer.Ordinal) : new Dictionary<string, string>(under, StringComparer.Ordinal);
        if (body is null) return all;
        foreach (var name in UsualBody.Keys)
            if (body[name] is { } v) all[name] = v;
        if (body.Children.FirstOrDefault(static c => c.Name.EndsWith("utofit", StringComparison.Ordinal) || c.Name.EndsWith("utoFit", StringComparison.Ordinal)) is { } fit) all["fit"] = fit.Name == "a:noAutofit" ? "" : $"<{fit.Name}/>";
        return all;
    }

    private string Letters(string text, string warp, EscherOptions o)
    {
        var align = o.Get(0xC2) switch { 2 => "l", 3 => "r", 4 or 5 or 6 => "just", _ => "ctr" };
        var font = o.Text(0xC5);
        bool Switch(int bit) => o.Flag(0xFF, bit, false);
        var fill = _ink.Fill(o);
        var line = o.Flag(0x1FF, 8, true) ? _ink.Line(o) : "";
        var props = $"<a:rPr sz=\"{(Math.Clamp(o.Get(0xC3, 36 << 16) >> 16, 1, 4000) * 100).S()}\"{(Switch(0x20) ? " b=\"1\"" : "")}{(Switch(0x10) ? " i=\"1\"" : "")}{(Switch(8) ? " u=\"sng\"" : "")}>{line}{fill}{_ink.Shadow(o)}"
            + (font.Length == 0 ? "" : $"<a:latin typeface=\"{XmlText.Attr(font)}\"/><a:cs typeface=\"{XmlText.Attr(font)}\"/>") + "</a:rPr>";
        var sb = new StringBuilder($"<p:txBody><a:bodyPr wrap=\"none\" lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\" fromWordArt=\"1\"><a:prstTxWarp prst=\"{warp}\"><a:avLst/></a:prstTxWarp></a:bodyPr><a:lstStyle/>");
        foreach (var p in text.Replace("\r\n", "\r", StringComparison.Ordinal).Replace('\n', '\r').Split('\r'))
            sb.Append($"<a:p><a:pPr algn=\"{align}\"/><a:r>{props}<a:t>{XmlText.Content(p)}</a:t></a:r></a:p>");
        return sb.Append("</p:txBody>").ToString();
    }

    // ───────────── pictures ─────────────

    private string PictureXml(EscherRecord r, EscherOptions o, EscherRecord info, int id, PptBox box, int number, PptPlace? place, EscherRecord? data)
    {
        var look = o.Over(null);
        var frame = $"{Transform((box.X, box.Y, box.Width, box.Height), o, info.Int(4))}";
        // a line around a picture is only there when somebody asked for it
        var line = o.Flag(0x1FF, 8, false) ? _ink.Line(look) : "";
        var picture = number > 0 ? page.Deck.Picture(number, page) : null;
        if (picture is null)
        {
            // a picture of a kind nobody else reads, or one that is not in the file: its place is kept
            return $"<p:sp><p:nvSpPr>{Names(r, o, id, "Picture")}<p:cNvSpPr/><p:nvPr>{place?.Xml()}</p:nvPr></p:nvSpPr><p:spPr>{frame}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/>"
                + "<a:ln w=\"9525\"><a:solidFill><a:srgbClr val=\"A6A6A6\"/></a:solidFill><a:prstDash val=\"dash\"/></a:ln></p:spPr></p:sp>";
        }
        var changes = _ink.PictureChanges(o);
        var media = data?.Child(Ppt.ObjectRef) is { } reference ? page.Deck.Media.Write(reference.Int(0), info.Int(0), page) : "";
        var fill = o.Flag(0x1BF, 0x10, false) ? _ink.Fill(look) : "";
        return $"<p:pic><p:nvPicPr>{Names(r, o, id, "Picture")}<p:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></p:cNvPicPr><p:nvPr>{place?.Xml()}{media}</p:nvPr></p:nvPicPr>"
            + $"<p:blipFill><a:blip r:embed=\"{picture}\"{(changes.Length == 0 ? "/>" : $">{changes}</a:blip>")}{ShapeLook.Crop(o)}<a:stretch><a:fillRect/></a:stretch></p:blipFill>"
            + $"<p:spPr>{frame}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>{fill}{line}{_ink.Shadow(o)}</p:spPr></p:pic>";
    }

    // ───────────── connectors ─────────────

    /// <summary>What the ends of a connector are glued to.</summary>
    private string Glue(int connector, EscherRecord? rules)
    {
        foreach (var rule in rules?.All(0xF012) ?? [])
        {
            if (rule.Int(12) != connector) continue;
            string End(string name, int shape, int site) => page.Shapes.TryGetValue(shape, out var s) && site is >= 0 and < 1000 ? $"<a:{name} id=\"{s.Id.S()}\" idx=\"{site.S()}\"/>" : "";
            return End("stCxn", rule.Int(4), rule.Int(16)) + End("endCxn", rule.Int(8), rule.Int(20));
        }
        return "";
    }
}
