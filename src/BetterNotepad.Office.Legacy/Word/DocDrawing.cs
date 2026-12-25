using System.Globalization;
using System.Text;
using BetterNotepad.Office.Legacy.Drawing;

namespace BetterNotepad.Office.Legacy.Word;

/// <summary>Where a floating object stands: its frame in twips and how text goes around it.</summary>
internal readonly record struct DocAnchor(int Shape, int Left, int Top, int Right, int Bottom, int Flags)
{
    public static DocAnchor Read(ReadOnlySpan<byte> d) => new(DocFile.I32(d, 0), DocFile.I32(d, 4), DocFile.I32(d, 8), DocFile.I32(d, 12), DocFile.I32(d, 16), DocFile.U16(d, 20));
}

/// <summary>Pictures and shapes of a .doc, inside the text and floating over it, as DrawingML.</summary>
internal sealed class DocDrawing
{
    private const long EmuPerTwip = 635;
    private const string Names = "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"";
    private const string PictureUri = "http://schemas.openxmlformats.org/drawingml/2006/picture", ShapeUri = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape", GroupUri = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";

    private readonly DocFile? _file;
    private readonly List<EscherPicture?> _pictures = [];
    private readonly Dictionary<int, (EscherRecord Record, int Order)> _shapes = [];
    private readonly Func<EscherPicture, string> _add;
    private readonly Func<int, string?> _boxText;
    private readonly ShapeLook _look;
    private readonly DocIds _ids;

    private int NextId() => ++_ids.Last;

    /// <param name="add">Stores a picture and gives its relationship in the part being written.</param>
    /// <param name="boxText">The text of a box by its number, as paragraphs.</param>
    public DocDrawing(DocFile file, Func<EscherPicture, string> add, Func<int, string?> boxText, DocIds ids)
    {
        (_file, _add, _boxText, _ids) = (file, add, boxText, ids);
        _look = new ShapeLook(_ => null, n => PictureAt(n) is { } p ? _add(p) : null);
        var data = file.Entry(DocFile.DrawingInfo);
        var group = EscherRecord.Read(data, one: true).FirstOrDefault();
        if (group is null) return;
        _pictures = EscherPicture.Store(group, file.Main);
        var at = 8 + DocFile.I32(data.Span, 4);
        // the drawings of the document and of its headers, each with a byte in front
        while (at > 0 && at + 9 <= data.Length)
        {
            var drawing = EscherRecord.Read(data[(at + 1)..], one: true).FirstOrDefault();
            if (drawing is not { Type: EscherRecord.Drawing }) break;
            at += 9 + DocFile.I32(data.Span, at + 5);
            foreach (var root in drawing.Children.Where(c => c.Type == EscherRecord.Group))
                foreach (var shape in root.Children)
                    if (Head(shape)?.Child(EscherRecord.ShapeInfo) is { } info) _shapes.TryAdd(info.Int(0), (shape, _shapes.Count));
        }
    }

    /// <summary>For shapes that come from somewhere else than a .doc: RTF describes the same ones in words.</summary>
    /// <param name="add">Stores a picture and gives its relationship in the part being written.</param>
    /// <param name="boxText">The text of a box by its number, as paragraphs.</param>
    public DocDrawing(Func<EscherPicture, string> add, Func<int, string?> boxText, DocIds ids)
    {
        (_add, _boxText, _ids) = (add, boxText, ids);
        _look = new ShapeLook(_ => null, n => PictureAt(n) is { } p ? _add(p) : null);
    }

    /// <summary>A picture shapes may name by the number it gets.</summary>
    public int Store(EscherPicture picture)
    {
        _pictures.Add(picture);
        return _pictures.Count;
    }

    private EscherPicture? PictureAt(int number) => number >= 1 && number <= _pictures.Count ? _pictures[number - 1] : null;

    private static EscherRecord? Head(EscherRecord r) => r.Type == EscherRecord.Shape ? r : r.Type == EscherRecord.Group ? r.Children.FirstOrDefault(c => c.Type == EscherRecord.Shape) : null;

    // ───────────── in the text ─────────────

    /// <summary>A picture that stands in the text like a character; null when there is nothing that can be shown.</summary>
    public string? Inline(int place) => Stored(place) is { } p ? Frame(p.Width, p.Height, p.Options, p.Body, p.Uri) : null;

    /// <summary>The same picture for a bullet, which has to be written in the older drawing language.</summary>
    public string? Bullet(int place)
    {
        return Stored(place) is { Picture: { } picture } p ? Bullet(place, p.Width, p.Height, _add(picture)) : null;
    }

    public static string Bullet(int number, long width, long height, string rel)
    {
        string Points(long emu) => (emu / 12700.0).ToString("0.##", CultureInfo.InvariantCulture);
        return $"<w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" id=\"bullet{number}\" style=\"width:{Points(width)}pt;height:{Points(height)}pt\" o:bullet=\"t\"><v:imagedata {ShapeLook.RelNames} r:id=\"{rel}\" o:title=\"\"/></v:shape></w:pict>";
    }

    private sealed record Drawing(long Width, long Height, EscherOptions Options, string Body, string Uri, EscherPicture? Picture);

    private Drawing? Stored(int place)
    {
        if (_file is null) return null;
        var d = _file.Data.AsMemory();
        if (place < 0 || place + 68 > d.Length) return null;
        d = d[place..];
        int size = DocFile.I32(d.Span, 0), head = DocFile.U16(d.Span, 4), kind = DocFile.I16(d.Span, 6);
        if (size < head || head < 68 || size > d.Length) return null;
        var all = d[..size];
        int goalX = DocFile.I16(d.Span, 28), goalY = DocFile.I16(d.Span, 30), scaleX = DocFile.U16(d.Span, 32), scaleY = DocFile.U16(d.Span, 34);
        var content = all[head..];
        if (kind == 0x66 && content.Length > 0) content = content[Math.Min(content.Length, 1 + content.Span[0])..]; // the name of the linked file
        var records = kind is 0x64 or 0x66 ? EscherRecord.Read(content) : [];
        var shape = records.Find(r => r.Type == EscherRecord.Shape);
        var picture = kind is 0x64 or 0x66 ? records.Where(r => r.Type == EscherRecord.BlipEntry || r.Type is >= 0xF018 and <= 0xF117).Select(r => EscherPicture.Entry(r, _file.Main)).FirstOrDefault(p => p is not null)
            : kind is > 0 and < 0x63 && content.Length > 18 ? EscherPicture.Metafile(content.ToArray(), goalX, goalY) : null;
        var options = new EscherOptions(shape ?? new EscherRecord());
        // the size is the one shown: what is cut off a picture does not count
        long width = Math.Max(1, goalX * EmuPerTwip * scaleX / 1000), height = Math.Max(1, goalY * EmuPerTwip * scaleY / 1000);
        var info = shape?.Child(EscherRecord.ShapeInfo);
        if (picture is null) return info is null || width <= 1 ? null : new(width, height, options, ShapeXmlOf(info.Instance, (0, 0, width, height), options, info.Int(4), null), ShapeUri, null);
        return new(width, height, options, PictureXml(_add(picture), (0, 0, width, height), options, info?.Int(4) ?? 0, BorderOf(d.Span)), PictureUri, picture);
    }

    /// <summary>The border of a picture in the text is kept with the picture.</summary>
    private static string BorderOf(ReadOnlySpan<byte> d)
    {
        var b = d.Slice(44, 4);
        return b[1] is 0 or 0xFF || b[0] == 0 ? "" : $"<a:ln w=\"{b[0] * 12700 / 8}\"><a:solidFill><a:srgbClr val=\"{(DocLook.Color(b[2]) is var c && c == "auto" ? "000000" : c)}\"/></a:solidFill></a:ln>";
    }

    private string Frame(long width, long height, EscherOptions options, string body, string uri) =>
        Choice(uri, $"<w:drawing><wp:inline {Names} distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"{width}\" cy=\"{height}\"/>{ShapeLook.Overhang(width, height, options)}{Properties(options)}<wp:cNvGraphicFramePr/>"
            + $"<a:graphic><a:graphicData uri=\"{uri}\">{body}</a:graphicData></a:graphic></wp:inline></w:drawing>");

    /// <summary>Shapes came to this format in 2010: older readers have to be told that they may skip them.</summary>
    private static string Choice(string uri, string drawing) => uri == PictureUri ? drawing
        : $"<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice {(uri == GroupUri ? "xmlns:wpg=\"" + GroupUri + "\" Requires=\"wpg\"" : "xmlns:wps=\"" + ShapeUri + "\" Requires=\"wps\"")}>{drawing}</mc:Choice><mc:Fallback/></mc:AlternateContent>";

    private string Properties(EscherOptions options)
    {
        var id = NextId();
        var name = options.Text(0x380) is { Length: > 0 } n ? n : "Object " + id;
        return $"<wp:docPr id=\"{id}\" name=\"{DocLook.Attr(name)}\"{(options.Text(0x381) is { Length: > 0 } d ? $" descr=\"{DocLook.Attr(d)}\"" : "")}/>";
    }

    // ───────────── floating ─────────────

    public string? Floating(DocAnchor a) => _shapes.TryGetValue(a.Shape, out var found) ? Floating(a, found.Record, found.Order) : null;

    /// <summary>A shape that stands in the text like a character.</summary>
    public string? Inline(EscherRecord record, long width, long height)
    {
        if (Head(record) is not { } head) return null;
        var options = new EscherOptions(head);
        var (body, uri) = Any(record, head, (0, 0, width, height), options, head.Child(EscherRecord.ShapeInfo)?.Int(4) ?? 0);
        return body.Length == 0 ? null : Frame(width, height, options, body, uri);
    }

    /// <summary>A picture that stands in the text like a character.</summary>
    public string Inline(EscherPicture picture, long width, long height, EscherOptions options, string line) =>
        Frame(width, height, options, PictureXml(_add(picture), (0, 0, width, height), options, 0, line.Length > 0 ? line : options.Flag(0x1FF, 8, false) ? _look.Line(options) : ""), PictureUri);

    public string? Floating(DocAnchor a, EscherRecord record, int order)
    {
        if (Head(record) is not { } head) return null;
        var options = new EscherOptions(head);
        if (options.Flag(0x3BF, 2, false)) return null;
        var flags = head.Child(EscherRecord.ShapeInfo)?.Int(4) ?? 0;
        (long X, long Y, long W, long H) box = ShapeLook.Frame((a.Left * EmuPerTwip, a.Top * EmuPerTwip, Math.Max(0, (long)a.Right - a.Left) * EmuPerTwip, Math.Max(0, (long)a.Bottom - a.Top) * EmuPerTwip), options);
        var (body, uri) = Any(record, head, (0, 0, (a.Right - (long)a.Left) * EmuPerTwip, (a.Bottom - (long)a.Top) * EmuPerTwip), options, flags);
        if (body.Length == 0) return null;
        int Gap(int property, int otherwise) => Math.Max(0, options.Get(property, otherwise));
        var wrap = a.Flags >> 5 & 15;
        var side = (a.Flags >> 9 & 15) switch { 1 => "left", 2 => "right", 3 => "largest", _ => "bothSides" };
        var around = wrap switch
        {
            1 => "<wp:wrapTopAndBottom/>",
            3 => "<wp:wrapNone/>",
            4 => $"<wp:wrapTight wrapText=\"{side}\">{Outline(options, a.Right - a.Left)}</wp:wrapTight>",
            5 => $"<wp:wrapThrough wrapText=\"{side}\">{Outline(options, a.Right - a.Left)}</wp:wrapThrough>",
            _ => $"<wp:wrapSquare wrapText=\"{side}\"/>",
        };
        var behind = options.Flag(0x3BF, 0x20, wrap == 3 && (a.Flags & 0x4000) != 0) || (wrap == 3 && (a.Flags & 0x4000) != 0);
        string Position(string axis, int kind, int from, long offset, string[] froms, string[] aligns) =>
            $"<wp:position{axis} relativeFrom=\"{froms[Math.Clamp(from, 0, froms.Length - 1)]}\">{(kind >= 1 && kind <= aligns.Length ? $"<wp:align>{aligns[kind - 1]}</wp:align>" : $"<wp:posOffset>{offset}</wp:posOffset>")}</wp:position{axis}>";
        var horizontal = Position("H", options.Get(0x38F), options.Has(0x390) ? options.Get(0x390) : a.Flags >> 1 & 3, box.X, ["margin", "page", "column", "character"], ["left", "center", "right", "inside", "outside"]);
        var vertical = Position("V", options.Get(0x391), options.Has(0x392) ? options.Get(0x392) : a.Flags >> 3 & 3, box.Y, ["margin", "page", "paragraph", "line"], ["top", "center", "bottom", "inside", "outside"]);
        return Choice(uri, $"<w:drawing><wp:anchor {Names} distT=\"{Gap(0x385, 0)}\" distB=\"{Gap(0x387, 0)}\" distL=\"{Gap(0x384, 114300)}\" distR=\"{Gap(0x386, 114300)}\" simplePos=\"0\" relativeHeight=\"{251658240L + order * 1024L}\" "
            + $"behindDoc=\"{(behind ? 1 : 0)}\" locked=\"{a.Flags >> 15 & 1}\" layoutInCell=\"{(options.Flag(0x3BF, 0x8000, true) ? 1 : 0)}\" allowOverlap=\"{(options.Flag(0x3BF, 0x200, true) ? 1 : 0)}\"><wp:simplePos x=\"0\" y=\"0\"/>{horizontal}{vertical}"
            + $"<wp:extent cx=\"{box.W}\" cy=\"{box.H}\"/>{ShapeLook.Overhang(box.W, box.H, options)}{around}{Properties(options)}<wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri=\"{uri}\">{body}</a:graphicData></a:graphic></wp:anchor></w:drawing>");
    }

    /// <summary>The line text follows around an object, in 21600ths of its size.</summary>
    private static string Outline(EscherOptions options, int width)
    {
        var d = options.Data(0x383).Span;
        var points = new List<(int X, int Y)>();
        int count = DocFile.U16(d, 0), size = DocFile.U16(d, 4);
        for (var i = 0; i < count && 6 + (i + 1) * 8 <= d.Length && size == 8; i++) points.Add((DocFile.I32(d, 6 + i * 8), DocFile.I32(d, 10 + i * 8)));
        // without one of its own Word goes around the box, a screen pixel away from its left side
        var edge = width > 0 ? -15 * 21600 / width : 0;
        if (points.Count < 3) points = [(edge, 0), (edge, 21600), (21600, 21600), (21600, 0), (edge, 0)];
        return $"<wp:wrapPolygon edited=\"0\"><wp:start x=\"{points[0].X}\" y=\"{points[0].Y}\"/>" + string.Concat(points.Skip(1).Select(p => $"<wp:lineTo x=\"{p.X}\" y=\"{p.Y}\"/>")) + "</wp:wrapPolygon>";
    }

    // ───────────── shapes ─────────────

    private (string Body, string Uri) Any(EscherRecord record, EscherRecord head, (long X, long Y, long W, long H) box, EscherOptions options, int flags, bool inner = false)
    {
        if (record.Type == EscherRecord.Group && head.Child(EscherRecord.GroupBox) is { } space)
        {
            long x = space.Int(0), y = space.Int(4), w = Math.Max(1, (long)space.Int(8) - x), h = Math.Max(1, (long)space.Int(12) - y);
            var sb = new StringBuilder();
            foreach (var child in record.Children.Where(c => c != head))
            {
                if (Head(child) is not { } shape) continue;
                var o = new EscherOptions(shape);
                if (o.Flag(0x3BF, 2, false)) continue;
                var a = shape.Child(EscherRecord.ChildAnchor);
                var place = a is null ? (x, y, w, h) : (a.Int(0), a.Int(4), Math.Max(0, (long)a.Int(8) - a.Int(0)), Math.Max(0, (long)a.Int(12) - a.Int(4)));
                sb.Append(Any(child, shape, place, o, shape.Child(EscherRecord.ShapeInfo)?.Int(4) ?? 0, inner: true).Body);
            }
            if (sb.Length == 0) return ("", "");
            var transform = ShapeLook.Transform(inner ? box : Straight(box, options), options, flags, $"<a:chOff x=\"{x}\" y=\"{y}\"/><a:chExt cx=\"{w}\" cy=\"{h}\"/>");
            return inner ? ($"<wpg:grpSp><wpg:cNvPr id=\"{NextId()}\" name=\"Group\"/><wpg:cNvGrpSpPr/><wpg:grpSpPr>{transform}</wpg:grpSpPr>{sb}</wpg:grpSp>", GroupUri)
                : ($"<wpg:wgp xmlns:wpg=\"{GroupUri}\"><wpg:cNvGrpSpPr/><wpg:grpSpPr>{transform}</wpg:grpSpPr>{sb}</wpg:wgp>", GroupUri);
        }
        var centered = inner ? box : Straight(box, options);
        if (PictureAt(options.Get(0x104)) is { } picture) return (PictureXml(_add(picture), centered, options, flags, options.Flag(0x1FF, 8, false) ? _look.Line(options) : ""), PictureUri);
        var type = head.Child(EscherRecord.ShapeInfo)?.Instance ?? 1;
        var text = options.Get(0x80) is not 0 and var id ? _boxText(id >> 16) : null;
        return (ShapeXmlOf(type, centered, options, flags, text), ShapeUri);
    }

    /// <summary>A shape that stands alone is written from its own corner, turned or not.</summary>
    private static (long X, long Y, long W, long H) Straight((long X, long Y, long W, long H) box, EscherOptions options)
    {
        var drawn = ShapeLook.Frame(box, options);
        return (box.X - drawn.X, box.Y - drawn.Y, box.W, box.H);
    }

    private static string PictureXml(string rel, (long X, long Y, long W, long H) box, EscherOptions options, int flags, string line) =>
        $"<pic:pic xmlns:pic=\"{PictureUri}\"><pic:nvPicPr><pic:cNvPr id=\"0\" name=\"\"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip {ShapeLook.RelNames} r:embed=\"{rel}\"/>{ShapeLook.Crop(options)}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>"
        + $"<pic:spPr>{ShapeLook.Transform(box, options, flags)}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>{line}</pic:spPr></pic:pic>";

    private string ShapeXmlOf(int type, (long X, long Y, long W, long H) box, EscherOptions options, int flags, string? text)
    {
        var id = NextId();
        var line = ShapeXml.IsLine(type);
        // text drawn as a picture ("WordArt", watermarks) becomes text stretched over the box
        var art = type is >= 136 and <= 175 && options.Text(0xC0) is { Length: > 0 } letters ? letters : null;
        var own = ShapeLook.Frame(box, options);
        var look = art is null ? ShapeLook.Geometry(type, options, own.W, own.H) + (line ? "" : _look.Fill(options)) + _look.Line(options) + _look.Shadow(options) : "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln>";
        if (art is not null) text = ArtXml(art, options);
        var anchor = options.Get(0x87) switch { 1 or 4 => "ctr", 2 or 5 => "b", _ => "t" };
        var turn = options.Get(0x88) switch { 1 or 5 => " vert=\"eaVert\"", 2 => " vert=\"vert270\"", 3 => " vert=\"vert\"", _ => "" };
        var body = art is not null ? "<wps:bodyPr wrap=\"none\" lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\"><a:prstTxWarp prst=\"textPlain\"><a:avLst/></a:prstTxWarp></wps:bodyPr>"
            : $"<wps:bodyPr{turn} wrap=\"{(options.Get(0x85) == 2 ? "none" : "square")}\" lIns=\"{options.Get(0x81, 91440)}\" tIns=\"{options.Get(0x82, 45720)}\" rIns=\"{options.Get(0x83, 91440)}\" bIns=\"{options.Get(0x84, 45720)}\" anchor=\"{anchor}\">{(options.Flag(0xBF, 2, false) ? "<a:spAutoFit/>" : "<a:noAutofit/>")}</wps:bodyPr>";
        return $"<wps:wsp xmlns:wps=\"{ShapeUri}\"><wps:cNvPr id=\"{id}\" name=\"Shape {id}\"/>{(line ? "<wps:cNvCnPr/>" : text is not null ? "<wps:cNvSpPr txBox=\"1\"/>" : "<wps:cNvSpPr/>")}<wps:spPr>{ShapeLook.Transform(box, options, flags)}{look}</wps:spPr>"
            + (text is null ? "" : $"<wps:txbx><w:txbxContent>{text}</w:txbxContent></wps:txbx>") + body + "</wps:wsp>";
    }

    private string ArtXml(string letters, EscherOptions options)
    {
        var size = options.Get(0xC3, 36 << 16) / 65536.0;
        var font = options.Text(0xC5);
        var r = new PropSet(PropSet.RunOrder);
        if (font.Length > 0) foreach (var script in (string[])["ascii", "hAnsi", "cs"]) r.Attr("rFonts", script, font);
        if (options.Flag(0xFF, 0x20, false)) r.Flag("b", true);
        if (options.Flag(0xFF, 0x10, false)) r.Flag("i", true);
        // letters know no transparency: a watermark becomes as pale as it looks on white paper
        var opacity = Math.Clamp(options.Get(0x182, 65536) / 65536.0, 0, 1);
        var rgb = _look.Rgb(options.Get(0x181, 0xFFFFFF));
        uint Pale(int shift) => (uint)Math.Round(255 - (255 - (rgb >> shift & 0xFF)) * opacity) << shift;
        r.Val("color", (Pale(16) | Pale(8) | Pale(0)).ToString("X6", CultureInfo.InvariantCulture));
        r.Val("sz", Math.Clamp((int)(size * 2), 2, 3276));
        return string.Concat(letters.Split('\r', '\n').Select(l => $"<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/><w:jc w:val=\"center\"/></w:pPr><w:r><w:rPr>{r.ToXml()}</w:rPr><w:t xml:space=\"preserve\">{DocLook.Attr(l)}</w:t></w:r></w:p>"));
    }
}
