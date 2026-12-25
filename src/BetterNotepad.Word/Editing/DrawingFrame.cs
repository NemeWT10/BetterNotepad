using System.Globalization;
using System.Text;
using BetterNotepad.Office;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

/// <summary>
/// Reads and rewrites the frame around a drawing (wp:inline or wp:anchor): size, place, wrapping. The picture or shape inside stays
/// as it is apart from its size, rotation and crop.
/// </summary>
internal static class DrawingFrame
{
    private const string Rectangle = "<wp:wrapPolygon edited=\"0\"><wp:start x=\"0\" y=\"0\"/><wp:lineTo x=\"0\" y=\"21600\"/><wp:lineTo x=\"21600\" y=\"21600\"/><wp:lineTo x=\"21600\" y=\"0\"/><wp:lineTo x=\"0\" y=\"0\"/></wp:wrapPolygon>";

    private static int _order;

    /// <summary>The frame in the parsed XML of an object: its own w:drawing or the one in the first choice of an mc:AlternateContent.</summary>
    private static XElem? FrameOf(XElem root)
    {
        var e = root.Children.Count == 1 ? root.Children[0] : null;
        if (e?.Name == "mc:AlternateContent") e = e.Child("mc:Choice")?.Child("w:drawing");
        return e is { Name: "w:drawing", Children: [{ Name: "wp:inline" or "wp:anchor" } f, ..] } ? f : null;
    }

    private static XElem? Properties(XElem frame) =>
        frame.Path("a:graphic", "a:graphicData")?.Children is [var shape, ..] ? shape.Child("pic:spPr") ?? shape.Child("wps:spPr") ?? shape.Child("wpg:grpSpPr") : null;

    public static DrawingLayout? Read(string raw)
    {
        var text = Fragment.Wrap(raw);
        if (FrameOf(XmlParser.Parse(text)) is not { } f) return null;
        var h = f.Child("wp:positionH");
        var v = f.Child("wp:positionV");
        var wrap = f.Name == "wp:inline" ? WrapKind.Inline
            : f.Child("wp:wrapSquare") is not null ? WrapKind.Square : f.Child("wp:wrapTight") is not null ? WrapKind.Tight : f.Child("wp:wrapThrough") is not null ? WrapKind.Through
            : f.Child("wp:wrapTopAndBottom") is not null ? WrapKind.TopAndBottom : f.Bool("behindDoc") == true ? WrapKind.Behind : WrapKind.InFront;
        var side = (f.Child("wp:wrapSquare") ?? f.Child("wp:wrapTight") ?? f.Child("wp:wrapThrough"))?["wrapText"];
        var crop = f.Descendant("pic:blipFill")?.Child("a:srcRect");
        return new DrawingLayout
        {
            Wrap = wrap, Width = Units.EmuToPt(f.Child("wp:extent")?.Double("cx") ?? 0), Height = Units.EmuToPt(f.Child("wp:extent")?.Double("cy") ?? 0),
            XFrom = h?["relativeFrom"] ?? "column", X = Offset(h), XAlign = h?.Child("wp:align")?.Text, YFrom = v?["relativeFrom"] ?? "paragraph", Y = Offset(v), YAlign = v?.Child("wp:align")?.Text,
            DistanceLeft = Units.EmuToPt(f.Double("distL") ?? 0), DistanceRight = Units.EmuToPt(f.Double("distR") ?? 0), DistanceTop = Units.EmuToPt(f.Double("distT") ?? 0),
                DistanceBottom = Units.EmuToPt(f.Double("distB") ?? 0),
            WrapSide = side ?? "bothSides", AnchorLocked = f.Bool("locked") ?? false, AllowOverlap = f.Bool("allowOverlap") ?? true, Rotation = (Properties(f)?.Child("a:xfrm")?.Double("rot")
                ?? 0) / 60000,
            Description = f.Child("wp:docPr")?["descr"] ?? "", Crop = (Part("l"), Part("t"), Part("r"), Part("b")),
        };

        static double Offset(XElem? e) => e?.Child("wp:posOffset") is { } o && double.TryParse(o.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out var n) ? Units.EmuToPt(n) : 0;
        double Part(string side) => (crop?.Double(side) ?? 0) / 100000;
    }

    /// <summary>The object with another frame. Same XML when it is not a drawing this app can place (old VML).</summary>
    public static string Write(string raw, DrawingLayout l)
    {
        var text = Fragment.Wrap(raw);
        if (FrameOf(XmlParser.Parse(text)) is not { } f) return raw;
        var start = text.IndexOf(raw, StringComparison.Ordinal);
        var graphic = f.Child("a:graphic");
        var inside = graphic is null ? "" : Inside(text, graphic, f, l);
        var docPr = f.Child("wp:docPr");
        var old = Read(raw)!;
        var sb = new StringBuilder();
        // declarations the frame carries (files of other programs) must not get lost
        var own = string.Concat(XmlScan.Attributes(text.AsMemory(f.Start, f.ContentStart - f.Start)).Where(a => a.Name.StartsWith("xmlns", StringComparison.Ordinal)).Select(a => " " + a.Name
            + "=\"" + a.Value + "\""));
        if (l.Wrap == WrapKind.Inline) sb.Append(CultureInfo.InvariantCulture, $"<wp:inline{own} distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\">");
        else
        {
            var order = f.Int("relativeHeight") ?? 251658240 + Interlocked.Increment(ref _order) * 1024;
            sb.Append(CultureInfo.InvariantCulture,
                $"<wp:anchor{own} distT=\"{Emu(l.DistanceTop)}\" distB=\"{Emu(l.DistanceBottom)}\" distL=\"{Emu(l.DistanceLeft)}\" distR=\"{Emu(l.DistanceRight)}\" simplePos=\"0\"");
            sb.Append(CultureInfo.InvariantCulture,
                $" relativeHeight=\"{order}\" behindDoc=\"{(l.Wrap == WrapKind.Behind ? 1 : 0)}\" locked=\"{(l.AnchorLocked ? 1 : 0)}\" layoutInCell=\"{f["layoutInCell"] ?? "1"}\" allowOverlap=\"{(l.AllowOverlap ? 1 : 0)}\">");
            sb.Append("<wp:simplePos x=\"0\" y=\"0\"/>");
            Position("H", l.XFrom, l.XAlign, l.X, old.XFrom == l.XFrom && old.XAlign == l.XAlign && old.X == l.X);
            Position("V", l.YFrom, l.YAlign, l.Y, old.YFrom == l.YFrom && old.YAlign == l.YAlign && old.Y == l.Y);
        }
        sb.Append(CultureInfo.InvariantCulture, $"<wp:extent cx=\"{Emu(l.Width)}\" cy=\"{Emu(l.Height)}\"/>");
        sb.Append(f.Child("wp:effectExtent") is { } effect ? Slice(effect) : "<wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>");
        if (l.Wrap != WrapKind.Inline)
        {
            var side = XmlText.Attr(l.WrapSide);
            sb.Append(l.Wrap switch
            {
                WrapKind.Square => $"<wp:wrapSquare wrapText=\"{side}\"/>",
                WrapKind.Tight => $"<wp:wrapTight wrapText=\"{side}\">{Polygon()}</wp:wrapTight>",
                WrapKind.Through => $"<wp:wrapThrough wrapText=\"{side}\">{Polygon()}</wp:wrapThrough>",
                WrapKind.TopAndBottom => "<wp:wrapTopAndBottom/>",
                _ => "<wp:wrapNone/>",
            });
        }
        sb.Append(docPr is null ? "<wp:docPr id=\"1\" name=\"\"/>" : l.Description == old.Description ? Slice(docPr) : Described(docPr));
        sb.Append(f.Child("wp:cNvGraphicFramePr") is { } c ? Slice(c) : "<wp:cNvGraphicFramePr/>").Append(inside);
        // sizes in percent of the page would win over the new size
        if (l.Wrap != WrapKind.Inline && old.Width == l.Width && old.Height == l.Height)
            foreach (var rel in f.Children.Where(x => x.Name is "wp14:sizeRelH" or "wp14:sizeRelV")) sb.Append(Slice(rel));
        sb.Append(l.Wrap == WrapKind.Inline ? "</wp:inline>" : "</wp:anchor>");
        return string.Concat(text.AsSpan(start, f.Start - start), sb.ToString(), text.AsSpan(f.End, start + raw.Length - f.End));

        string Slice(XElem e) => text[e.Start..e.End];

        string Polygon() => (f.Child("wp:wrapTight") ?? f.Child("wp:wrapThrough"))?.Child("wp:wrapPolygon") is { } p ? Slice(p) : Rectangle;

        void Position(string axis, string from, string? align, double offset, bool same)
        {
            if (same && f.Child("wp:position" + axis) is { } p)
            {
                sb.Append(Slice(p));
                return;
            }
            sb.Append("<wp:position").Append(axis).Append(" relativeFrom=\"").Append(XmlText.Attr(from)).Append("\">");
            if (align is not null) sb.Append("<wp:align>").Append(XmlText.Content(align)).Append("</wp:align>");
            else sb.Append(CultureInfo.InvariantCulture, $"<wp:posOffset>{Emu(offset)}</wp:posOffset>");
            sb.Append("</wp:position").Append(axis).Append('>');
        }

        string Described(XElem e)
        {
            var tag = new StringBuilder("<wp:docPr");
            foreach (var a in e.Attrs.Where(a => a.Name != "descr")) tag.Append(' ').Append(a.Name).Append("=\"").Append(XmlText.Attr(a.Value)).Append('"');
            if (l.Description.Length > 0) tag.Append(" descr=\"").Append(XmlText.Attr(l.Description)).Append('"');
            return e.ContentStart == e.End ? tag.Append("/>").ToString() : tag.Append('>').Append(text, e.ContentStart, e.End - e.ContentStart).ToString();
        }
    }

    /// <summary>a:graphic with the size, rotation and crop of the layout.</summary>
    private static string Inside(string text, XElem graphic, XElem frame, DrawingLayout l)
    {
        var edits = new List<(int Start, int End, string With)>();
        var xfrm = Properties(frame)?.Child("a:xfrm");
        if (xfrm is not null)
        {
            if (xfrm.Child("a:ext") is { } ext) edits.Add((ext.Start, ext.End, string.Create(CultureInfo.InvariantCulture, $"<a:ext cx=\"{Emu(l.Width)}\" cy=\"{Emu(l.Height)}\"/>")));
            var rot = (int)Math.Round((l.Rotation % 360 + 360) % 360 * 60000);
            if (rot != (xfrm.Int("rot") ?? 0))
            {
                var tag = new StringBuilder("<a:xfrm");
                if (rot != 0) tag.Append(CultureInfo.InvariantCulture, $" rot=\"{rot}\"");
                foreach (var a in xfrm.Attrs.Where(a => a.Name != "rot")) tag.Append(' ').Append(a.Name).Append("=\"").Append(XmlText.Attr(a.Value)).Append('"');
                edits.Add((xfrm.Start, xfrm.ContentStart, tag.Append(xfrm.ContentStart == xfrm.End ? "/>" : ">").ToString()));
            }
        }
        if (graphic.Descendant("pic:blipFill") is { } fill && fill.Child("a:blip") is { } blip)
        {
            var (left, top, right, bottom) = l.Crop;
            var crop = left == 0 && top == 0 && right == 0 && bottom == 0 ? "" : string.Create(CultureInfo.InvariantCulture,
                $"<a:srcRect l=\"{Part(left)}\" t=\"{Part(top)}\" r=\"{Part(right)}\" b=\"{Part(bottom)}\"/>");
            if (fill.Child("a:srcRect") is { } was) edits.Add((was.Start, was.End, crop));
            else if (crop.Length > 0) edits.Add((blip.End, blip.End, crop));
        }
        var sb = new StringBuilder();
        var at = graphic.Start;
        foreach (var (start, end, with) in edits.OrderBy(e => e.Start))
        {
            sb.Append(text, at, start - at).Append(with);
            at = end;
        }
        return sb.Append(text, at, graphic.End - at).ToString();

        static int Part(double v) => (int)Math.Round(v * 100000);
    }

    /// <summary>A new picture in the line; <see cref="Write"/> then places it.</summary>
    public static string Picture(int id, string name, string description, string relId, string? svgRelId, double width, double height)
    {
        string cx = Emu(width).ToString(CultureInfo.InvariantCulture), cy = Emu(height).ToString(CultureInfo.InvariantCulture), n = XmlText.Attr(name), d = description.Length == 0 ? "" : " descr=\""
            + XmlText.Attr(description) + "\"";
        return $"<w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"{cx}\" cy=\"{cy}\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/><wp:docPr id=\"{id.ToString(CultureInfo.InvariantCulture)}\" name=\"{n}\"{d}/>"
            + $"<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a=\"{Namespaces.A}\" noChangeAspect=\"1\"/></wp:cNvGraphicFramePr><a:graphic xmlns:a=\"{Namespaces.A}\"><a:graphicData uri=\"{Namespaces.Pic}\"><pic:pic xmlns:pic=\"{Namespaces.Pic}\">"
            + $"<pic:nvPicPr><pic:cNvPr id=\"{id.ToString(CultureInfo.InvariantCulture)}\" name=\"{n}\"{d}/><pic:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></pic:cNvPicPr></pic:nvPicPr><pic:blipFill>{Blip(relId, svgRelId)}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>"
            + $"<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{cx}\" cy=\"{cy}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>";
    }

    private static string Blip(string relId, string? svgRelId) => svgRelId is null ? $"<a:blip r:embed=\"{relId}\"/>"
        : $"<a:blip r:embed=\"{relId}\"><a:extLst><a:ext uri=\"{{96DAC541-7B7A-43D3-8B79-37D633B846F1}}\"><asvg:svgBlip xmlns:asvg=\"{Namespaces.UriOf("asvg")}\" r:embed=\"{svgRelId}\"/></a:ext></a:extLst></a:blip>";

    /// <summary>Another picture file in the same frame; null when there is no picture in it.</summary>
    public static string? WithPicture(string raw, string relId, string? svgRelId)
    {
        var text = Fragment.Wrap(raw);
        if (FrameOf(XmlParser.Parse(text))?.Descendant("a:blip") is not { } blip) return null;
        var start = text.IndexOf(raw, StringComparison.Ordinal);
        return string.Concat(text.AsSpan(start, blip.Start - start), Blip(relId, svgRelId), text.AsSpan(blip.End, start + raw.Length - blip.End));
    }

    private static long Emu(double points) => Units.PtToEmu(points);
}
