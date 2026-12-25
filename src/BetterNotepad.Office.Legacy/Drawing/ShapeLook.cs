using System.Globalization;

namespace BetterNotepad.Office.Legacy.Drawing;

/// <summary>The look of a shape — place, turn, fill, line, crop — from its old options to DrawingML.</summary>
/// <param name="palette">A color by its number in the palette of the document.</param>
/// <param name="picture">The relationship of a stored picture.</param>
internal sealed class ShapeLook(Func<int, uint?> palette, Func<int, string?> picture)
{
    public const string RelNames = "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";

    /// <summary>The box of a shape turned to its side is stored as it looks, not as it was drawn. Which side counts by the angle as it is stored.</summary>
    public static (long X, long Y, long W, long H) Frame((long X, long Y, long W, long H) b, EscherOptions options) =>
        Angle(options) is (>= 45 and < 135) or (>= 225 and < 315) ? (b.X + (b.W - b.H) / 2, b.Y + (b.H - b.W) / 2, b.H, b.W) : b;

    /// <param name="flags">The flags of the shape: the old format mirrors a shape with its angle, so mirrored one way it turns the other way round.</param>
    private static double Angle(EscherOptions options, int flags = 0)
    {
        var angle = options.Get(4) / 65536.0 % 360 * ((flags & 0xC0) is 0x40 or 0x80 ? -1 : 1);
        return angle < 0 ? angle + 360 : angle;
    }

    /// <summary>How far a turned shape reaches over its own frame: text keeps away from that too.</summary>
    public static string Overhang(long width, long height, EscherOptions options)
    {
        var angle = Angle(options) * Math.PI / 180;
        double sin = Math.Abs(Math.Sin(angle)), cos = Math.Abs(Math.Cos(angle));
        long x = Math.Max(0, (long)((width * cos + height * sin - width) / 2)), y = Math.Max(0, (long)((width * sin + height * cos - height) / 2));
        return $"<wp:effectExtent l=\"{x}\" t=\"{y}\" r=\"{x}\" b=\"{y}\"/>";
    }

    public static string Transform((long X, long Y, long W, long H) box, EscherOptions options, int flags, string inner = "")
    {
        var b = Frame(box, options);
        var angle = Angle(options, flags);
        return $"<a:xfrm{(angle != 0 ? $" rot=\"{(long)Math.Round(angle * 60000)}\"" : "")}{((flags & 0x40) != 0 ? " flipH=\"1\"" : "")}{((flags & 0x80) != 0 ? " flipV=\"1\"" : "")}><a:off x=\"{b.X}\" y=\"{b.Y}\"/><a:ext cx=\"{b.W}\" cy=\"{b.H}\"/>{inner}</a:xfrm>";
    }

    public string Color(EscherOptions options, int property, int otherwise, int opacity = 0)
    {
        var rgb = Rgb(options.Get(property, otherwise));
        var alpha = opacity != 0 && options.Has(opacity) ? (long)options.Get(opacity) * 100000 / 65536 : 100000;
        return alpha is >= 0 and < 100000 ? $"<a:srgbClr val=\"{rgb:X6}\"><a:alpha val=\"{alpha}\"/></a:srgbClr>" : $"<a:srgbClr val=\"{rgb:X6}\"/>";
    }

    public uint Rgb(int v) => (v & 0x08000000) != 0 ? palette(v & 0xFF) ?? ((v & 0xFF) == 65 ? 0xFFFFFFu : 0u) : (uint)((v & 0xFF) << 16 | (v & 0xFF00) | (v >> 16 & 0xFF));

    public string Fill(EscherOptions options)
    {
        if (!options.Flag(0x1BF, 0x10, true)) return "<a:noFill/>";
        switch (options.Get(0x180))
        {
            case 1 or 2 or 3 when picture(options.Get(0x186)) is { } rel:
                return $"<a:blipFill><a:blip {RelNames} r:embed=\"{rel}\"/>{(options.Get(0x180) == 3 ? "<a:stretch><a:fillRect/></a:stretch>" : "<a:tile/>")}</a:blipFill>";
            case >= 4 and <= 8:
                // the angle is kept in the old way: clockwise from the top, and negative
                var angle = ((90 - options.Get(0x18B) / 65536.0) % 360 + 360) % 360;
                var (first, second) = (Color(options, 0x181, 0xFFFFFF, 0x182), Color(options, 0x183, 0xFFFFFF, 0x184));
                var focus = Math.Clamp(options.Get(0x18C), -100, 100);
                var stops = Math.Abs(focus) == 100 || focus == 0
                    ? $"<a:gs pos=\"0\">{(focus == 100 ? first : second)}</a:gs><a:gs pos=\"100000\">{(focus == 100 ? second : first)}</a:gs>"
                    : $"<a:gs pos=\"0\">{(focus > 0 ? first : second)}</a:gs><a:gs pos=\"{Math.Abs(focus) * 1000}\">{(focus > 0 ? second : first)}</a:gs><a:gs pos=\"100000\">{(focus > 0 ? first : second)}</a:gs>";
                return $"<a:gradFill><a:gsLst>{stops}</a:gsLst><a:lin ang=\"{(long)(angle * 60000)}\" scaled=\"0\"/></a:gradFill>";
            default: return $"<a:solidFill>{Color(options, 0x181, 0xFFFFFF, 0x182)}</a:solidFill>";
        }
    }

    public string Line(EscherOptions options)
    {
        if (!options.Flag(0x1FF, 8, true)) return "<a:ln><a:noFill/></a:ln>";
        var dash = ShapeXml.Dash(options.Get(0x1CE));
        var compound = options.Get(0x1CD) switch { 1 => " cmpd=\"dbl\"", 2 => " cmpd=\"thickThin\"", 3 => " cmpd=\"thinThick\"", 4 => " cmpd=\"tri\"", _ => "" };
        return $"<a:ln w=\"{Math.Clamp(options.Get(0x1CB, 9525), 0, 20116800)}\"{compound}><a:solidFill>{Color(options, 0x1C0, 0, 0x1C1)}</a:solidFill>{(dash == "solid" ? "" : $"<a:prstDash val=\"{dash}\"/>")}{ShapeXml.End("headEnd", options.Get(0x1D0))}{ShapeXml.End("tailEnd", options.Get(0x1D1))}</a:ln>";
    }

    /// <summary>The simple kind of shadow, a copy of the shape moved aside.</summary>
    public string Shadow(EscherOptions options)
    {
        if (!options.Flag(0x23F, 2, false) || options.Get(0x200) > 1) return "";
        double x = options.Get(0x205, 25400), y = options.Get(0x206, 25400);
        var angle = (Math.Atan2(y, x) * 180 / Math.PI + 360) % 360;
        return $"<a:effectLst><a:outerShdw{(options.Get(0x21C) is > 0 and var soft ? $" blurRad=\"{soft}\"" : "")} dist=\"{(long)Math.Sqrt(x * x + y * y)}\" dir=\"{(long)(angle * 60000)}\" algn=\"ctr\" rotWithShape=\"0\">{Color(options, 0x201, 0x808080, 0x204)}</a:outerShdw></a:effectLst>";
    }

    /// <summary>The part of a picture that is shown.</summary>
    public static string Crop(EscherOptions options)
    {
        string Side(string name, int property) => options.Get(property) is not 0 and var v ? $" {name}=\"{((long)v * 100000 / 65536).ToString(CultureInfo.InvariantCulture)}\"" : "";
        return $"<a:srcRect{Side("l", 0x102)}{Side("t", 0x100)}{Side("r", 0x103)}{Side("b", 0x101)}/>";
    }

    /// <param name="width">The size, when it is known: some handles depend on it.</param>
    public static string Geometry(int type, EscherOptions options, double width = 0, double height = 0)
    {
        if (type is 0 or 100 && Drawn(options) is { } own) return own;
        var preset = ShapeXml.Preset(type);
        return $"<a:prstGeom prst=\"{preset}\">{OldHandles.Read(preset, options.Has(0x147) ? options.Get(0x147) : null, options.Has(0x148) ? options.Get(0x148) : null, width, height) ?? ShapeXml.Adjust(preset, options)}</a:prstGeom>";
    }

    /// <summary>A shape drawn by hand, or of a kind the old format does not know: its points and how they are joined. Null when that is too special.</summary>
    private static string? Drawn(EscherOptions options)
    {
        var points = Points(options.Data(0x145));
        if (points is null || points.Count < 2) return null;
        long left = options.Get(0x140), top = options.Get(0x141), width = options.Get(0x142, 21600) - left, height = options.Get(0x143, 21600) - top;
        if (width <= 0 || height <= 0) return null;
        string Point((long X, long Y) p) => $"<a:pt x=\"{p.X - left}\" y=\"{p.Y - top}\"/>";
        var sb = new System.Text.StringBuilder();
        var at = 0;
        var joins = options.Data(0x146).Span;
        var count = joins.Length < 6 ? 0 : Math.Min(BitConverter.ToUInt16(joins), (joins.Length - 6) / 2);
        if (count == 0)
        {
            sb.Append($"<a:moveTo>{Point(points[0])}</a:moveTo>");
            foreach (var p in points.Skip(1)) sb.Append($"<a:lnTo>{Point(p)}</a:lnTo>");
            if (options.Get(0x144, 1) == 1) sb.Append("<a:close/>");
        }
        for (var i = 0; i < count; i++)
        {
            int join = BitConverter.ToUInt16(joins[(6 + i * 2)..]), times = join & 0x1FFF;
            switch (join >> 13)
            {
                case 0:
                    for (times = Math.Max(1, times); times > 0 && at < points.Count; times--) sb.Append($"<a:lnTo>{Point(points[at++])}</a:lnTo>");
                    break;
                case 1:
                    for (times = Math.Max(1, times); times > 0 && at + 2 < points.Count; times--, at += 3) sb.Append($"<a:cubicBezTo>{Point(points[at])}{Point(points[at + 1])}{Point(points[at + 2])}</a:cubicBezTo>");
                    break;
                case 2 when at < points.Count: sb.Append($"<a:moveTo>{Point(points[at++])}</a:moveTo>"); break;
                case 3: sb.Append("<a:close/>"); break;
                case 5 when (join >> 8 & 31) is >= 1 and <= 9: return null; // arcs
            }
        }
        var path = sb.ToString();
        return path.StartsWith("<a:moveTo>", StringComparison.Ordinal)
            ? $"<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l=\"0\" t=\"0\" r=\"r\" b=\"b\"/><a:pathLst><a:path w=\"{width}\" h=\"{height}\">{path}</a:path></a:pathLst></a:custGeom>" : null;
    }

    private static List<(long X, long Y)>? Points(ReadOnlyMemory<byte> data)
    {
        var d = data.Span;
        if (d.Length < 6) return null;
        int count = BitConverter.ToUInt16(d), size = BitConverter.ToUInt16(d[4..]) is 0xFFF0 or 4 ? 4 : 8;
        var list = new List<(long, long)>();
        for (var i = 0; i < count && 6 + (i + 1) * size <= d.Length; i++)
        {
            var p = d.Slice(6 + i * size, size);
            (int X, int Y) point = size == 4 ? (BitConverter.ToInt16(p), BitConverter.ToInt16(p[2..])) : (BitConverter.ToInt32(p), BitConverter.ToInt32(p[4..]));
            if (point.X < -0x7FFF0000 || point.Y < -0x7FFF0000) return null; // calculated by a formula
            list.Add(point);
        }
        return list;
    }
}
