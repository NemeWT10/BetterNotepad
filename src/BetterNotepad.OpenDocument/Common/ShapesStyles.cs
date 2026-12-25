using System.Globalization;
using System.Text;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>
/// Automatic styles of one part being written: whatever looks the same gets the same style. The names count up behind a letter for the kind
/// ("gr1", "P1", "T1").
/// </summary>
public sealed class OdfAutoStyles(string prefix = "")
{
    private readonly Dictionary<string, string> _names = new(StringComparer.Ordinal);
    private readonly Dictionary<string, int> _counts = new(StringComparer.Ordinal);
    private readonly StringBuilder _xml = new();

    /// <summary>The name of a style:style with these attributes and contents.</summary>
    /// <param name="letter">"gr", "P", "T"…</param>
    /// <param name="attributes">Beside name and family: " style:parent-style-name=\"…\"".</param>
    public string Style(string family, string letter, string inside, string attributes = "") => Add(letter, $"{family}|{attributes}|{inside}", name => $"<style:style style:name=\"{name}\" style:family=\"{family}\"{attributes}{(inside.Length == 0 ? "/>" : $">{inside}</style:style>")}");

    /// <summary>The name of any other named element: a list style, a data style.</summary>
    public string Add(string letter, string key, Func<string, string> write)
    {
        if (_names.TryGetValue(letter + "|" + key, out var name)) return name;
        name = prefix + letter + (_counts[letter] = _counts.GetValueOrDefault(letter) + 1).ToString(CultureInfo.InvariantCulture);
        _xml.Append(write(name));
        return _names[letter + "|" + key] = name;
    }

    /// <summary>All of them, for office:automatic-styles.</summary>
    public string Xml => _xml.ToString();
}

/// <summary>
/// The look of shapes on its way out: attributes of style:graphic-properties, and the named gradients, hatches, pictures, dashes and arrow heads they
/// refer to, which belong into office:styles.
/// </summary>
/// <param name="media">A picture by the part and the relationship that names it; null when it is not in the package.</param>
public sealed class OdfInk(OdfPackageWriter to, Func<string, string, (byte[] Data, string Extension, string Type)?> media)
{
    private readonly OdfAutoStyles _named = new("Bn");

    /// <summary>What goes into office:styles.</summary>
    public string Named => _named.Xml;

    /// <summary>Told about things the format has no place for.</summary>
    public Action<Office.Formats.LossKind>? Lost { get; set; }

    /// <summary>"dark1" for the name of a color in the theme; null where the file has no theme.</summary>
    public Func<string, string?>? ThemeSlot { get; set; }

    /// <summary>Attributes, and children of the properties element; what goes to the paragraphs of the same style.</summary>
    public readonly record struct Look(string Attributes, string Children, string Paragraph = "")
    {
        private const string Start = "<style:paragraph-properties";


        public static readonly Look Nothing = new("", "");
        public static Look operator +(Look a, Look b) => new(a.Attributes + b.Attributes, a.Children + b.Children, a.Paragraph + b.Paragraph);

        /// <summary>The properties elements of a style.</summary>
        /// <param name="text">What else it says about paragraphs and letters: one element for the paragraphs is all a style may have.</param>
        public string Whole(string text = "") => Xml() + (Paragraph.Length == 0 ? text : text.StartsWith(Start, StringComparison.Ordinal) ? text.Insert(Start.Length, Paragraph) : $"{Start}{Paragraph}/>{text}");

        public string Xml(string element = "style:graphic-properties") => Attributes.Length + Children.Length == 0 ? "" : Children.Length == 0 ? $"<{element}{Attributes}/>" : $"<{element}{Attributes}>{Children}</{element}>";
    }

    private static string S(double v) => OdfUnits.N(v);

    private static string Opacity(byte alpha) => alpha == 255 ? "100%" : OdfUnits.Pct(Math.Round(alpha / 255.0, 3));

    // ───────────── colors of the theme ─────────────

    /// <summary>loext:fill-complex-color and the like for a color that comes from the theme; "" for any other.</summary>
    /// <param name="holder">a:solidFill or whatever holds the color.</param>
    public string Complex(string element, XElem? holder)
    {
        if (ThemeSlot is null || holder is not { Children.Count: > 0 } || holder.Children[0] is not { Name: "a:schemeClr" } color || ThemeSlot(color["val"] ?? "") is not { } slot) return "";
        var changes = new StringBuilder();
        foreach (var c in color.Children)
        {
            if (c.Name == "a:alpha") continue;
            if (c.Name switch { "a:lumMod" => "lummod", "a:lumOff" => "lumoff", "a:tint" => "tint", "a:shade" => "shade", "a:satMod" => "satmod", "a:satOff" => "satoff", _ => null } is not { } type || c.Double("val") is not { } v) return "";
            changes.Append($"<loext:transformation loext:type=\"{type}\" loext:value=\"{S(Math.Round(v / 10))}\"/>");
        }
        return $"<{element} loext:theme-type=\"{slot}\" loext:color-type=\"theme\"{(changes.Length == 0 ? "/>" : $">{changes}</{element}>")}";
    }

    // ───────────── fills ─────────────

    /// <param name="source">The element the fill was read from, for colors of the theme.</param>
    /// <param name="part">Where relationships of pictures are looked up.</param>
    /// <param name="width">The size of the shape in points.</param>
    public Look Fill(Fill fill, XElem? source, string part, double width, double height)
    {
        switch (fill)
        {
            case SolidFill s:
                return s.Color.A == 0 ? new Look(" draw:fill=\"none\"", "") : new Look($" draw:fill=\"solid\" draw:fill-color=\"{OdfUnits.Color(s.Color)}\" draw:opacity=\"{Opacity(s.Color.A)}\"", source?.Name == "a:solidFill" ? Complex("loext:fill-complex-color", source) : "");
            case GradientFill g when g.Stops.Count > 0: return Gradient(g);
            case PatternFill p:
                // a tile for lines too: PowerPoint makes one color of a hatch. The name tells which pattern it was
                var tile = to.AddPicture(PatternPng(p), ".png", "image/png");
                var called = $"{p.Name} #{p.Foreground.Value:x8} #{p.Background.Value:x8}";
                var image = _named.Add("Pattern", called, n => $"<draw:fill-image draw:name=\"{n}\" draw:display-name=\"{XmlText.Attr(called)}\" xlink:href=\"{XmlText.Attr(tile)}\" xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\"/>");
                return new Look($" draw:fill=\"bitmap\" draw:fill-image-name=\"{image}\" style:repeat=\"repeat\" draw:fill-image-width=\"6pt\" draw:fill-image-height=\"6pt\"", "");
            case PictureFill p: return Picture(p.Element, part, width, height);
            default: return new Look(" draw:fill=\"none\"", "");
        }
    }

    private string Image(string href) => _named.Add("Image", href, name => $"<draw:fill-image draw:name=\"{name}\" xlink:href=\"{XmlText.Attr(href)}\" xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\"/>");

    private Look Gradient(GradientFill g)
    {
        // OpenDocument counts from the edge to the middle, Office from the middle outwards
        var linear = g.Kind == GradientKind.Linear;
        List<(double At, Rgba Color)> stops = linear ? [.. g.Stops] : [.. g.Stops.Select(s => (1 - s.Position, s.Color)).Reverse()];
        if (stops[0].At > 0) stops.Insert(0, (0, stops[0].Color));
        if (stops[^1].At < 1) stops.Add((1, stops[^1].Color));
        var axial = linear && stops.Count == 3 && Math.Abs(stops[1].At - 0.5) < 0.01 && stops[0].Color == stops[2].Color;
        if (axial) stops = [(0, stops[1].Color), (1, stops[0].Color)];
        double cx = 0.5, cy = 0.5;
        if (!linear) (cx, cy) = ((g.Focus.Left + g.Focus.Right) / 2, (g.Focus.Top + g.Focus.Bottom) / 2);
        var style = axial ? "axial" : linear ? "linear" : g.Kind == GradientKind.Circle ? "radial" : "rectangular";
        // tenths of a degree without a unit: every program reads that
        var place = linear ? $" draw:angle=\"{S(Math.Round(((90 - g.Angle) % 360 + 360) % 360 * 10))}\"" : $" draw:cx=\"{OdfUnits.Pct(Math.Clamp(cx, 0, 1))}\" draw:cy=\"{OdfUnits.Pct(Math.Clamp(cy, 0, 1))}\"" + (style == "radial" ? "" : " draw:angle=\"0\"");
        static string Hex(Rgba c) => OdfUnits.Color(c);
        var many = stops.Count > 2 ? string.Concat(stops.Select(s => $"<loext:gradient-stop svg:offset=\"{S(s.At)}\" loext:color-type=\"rgb\" loext:color-value=\"{Hex(s.Color)}\"/>")) : "";
        // black that fades: brightness means nothing for black, and PowerPoint reads there how much is seen
        var fades = stops.All(x => (x.Color.R | x.Color.G | x.Color.B) == 0) && stops.Exists(x => x.Color.A != stops[0].Color.A);
        string from = fades ? Opacity(stops[0].Color.A) : "100%", until = fades ? Opacity(stops[^1].Color.A) : "100%";
        var key = $"{from}{until}{style}{place}{string.Join(',', stops.Select(s => $"{S(s.At)}{Hex(s.Color)}"))}";
        var name = _named.Add("Gradient", key, n => $"<draw:gradient draw:name=\"{n}\" draw:style=\"{style}\"{place} draw:start-color=\"{Hex(stops[0].Color)}\" draw:end-color=\"{Hex(stops[^1].Color)}\" draw:start-intensity=\"{from}\" draw:end-intensity=\"{until}\" draw:border=\"0%\"{(many.Length == 0 ? "/>" : $">{many}</draw:gradient>")}");
        var attributes = $" draw:fill=\"gradient\" draw:fill-gradient-name=\"{name}\" draw:gradient-step-count=\"0\"";
        if (stops.All(s => s.Color.A == stops[0].Color.A)) return new Look(attributes + $" draw:opacity=\"{Opacity(stops[0].Color.A)}\"", "");
        many = stops.Count > 2 ? string.Concat(stops.Select(s => $"<loext:opacity-stop svg:offset=\"{S(s.At)}\" svg:stop-opacity=\"{S(Math.Round(s.Color.A / 255.0, 3))}\"/>")) : "";
        var veil = _named.Add("Opacity", style + place + many + stops[0].Color.A + "," + stops[^1].Color.A, n => $"<draw:opacity draw:name=\"{n}\" draw:style=\"{style}\"{place} draw:start=\"{Opacity(stops[0].Color.A)}\" draw:end=\"{Opacity(stops[^1].Color.A)}\" draw:border=\"0%\"{(many.Length == 0 ? "/>" : $">{many}</draw:opacity>")}");
        return new Look(attributes + $" draw:opacity-name=\"{veil}\"", "");
    }

    /// <summary>Eight by eight points of a pattern: by its share of the front color, spread evenly.</summary>
    private static byte[] PatternPng(PatternFill p)
    {
        ReadOnlySpan<byte> order = [0, 32, 8, 40, 2, 34, 10, 42, 48, 16, 56, 24, 50, 18, 58, 26, 12, 44, 4, 36, 14, 46, 6, 38, 60, 28, 52, 20, 62, 30, 54, 22, 3, 35, 11, 43, 1, 33, 9, 41, 51, 19, 59, 27, 49, 17, 57, 25, 15, 47, 7, 39, 13, 45, 5, 37, 63, 31, 55, 23, 61, 29, 53, 21];
        var share = p.Name.StartsWith("pct", StringComparison.Ordinal) && int.TryParse(p.Name.AsSpan(3), NumberStyles.None, CultureInfo.InvariantCulture, out var pct) ? pct / 100.0 : 0.5;
        var rows = new byte[8 * (1 + 32)];
        for (var y = 0; y < 8; y++)
            for (var x = 0; x < 8; x++)
            {
                var front = p.Name switch
                {
                    "horz" => y == 0, "ltHorz" => y % 4 == 0, "narHorz" => y % 2 == 0, "dkHorz" => y % 4 < 2, "vert" => x == 0, "ltVert" => x % 4 == 0, "narVert" => x % 2 == 0, "dkVert" => x % 4 < 2,
                    "ltUpDiag" => (x + y) % 4 == 0, "dkUpDiag" => (x + y) % 4 < 2, "wdUpDiag" => (x + y) % 8 < 3, "ltDnDiag" => (x - y + 8) % 4 == 0, "dkDnDiag" => (x - y + 8) % 4 < 2, "wdDnDiag" => (x - y + 8) % 8 < 3,
                    "smGrid" => x % 4 == 0 || y % 4 == 0, "lgGrid" or "cross" => x == 0 || y == 0, "diagCross" => (x + y) % 4 == 0 || (x - y + 8) % 4 == 0, "openDmnd" => (x + y) % 8 == 0 || (x - y + 8) % 8 == 0,
                    "smCheck" => ((x / 2) + (y / 2)) % 2 == 0, "lgCheck" => ((x / 4) + (y / 4)) % 2 == 0, "solidDmnd" => Math.Abs(x - 3.5) + Math.Abs(y - 3.5) <= 3.5, "dashHorz" => (y == 0 && x < 4) || (y == 4 && x >= 4), "dashVert" => (x == 0 && y < 4) || (x == 4 && y >= 4),
                    "dashUpDiag" => (x + y) % 8 is 3 && y < 4 || (x + y) % 8 is 7 && y >= 4 && x >= 4, "dashDnDiag" => (x - y + 8) % 4 == 0 && y < 4, "horzBrick" => y is 0 or 4 || (x == 0 && y < 4) || (x == 4 && y > 4), "diagBrick" => (x + y) % 8 == 7 || (x == y && x > 3),
                    "zigZag" => y % 4 == (x % 8 < 4 ? x % 8 : 7 - x % 8), "wave" => y % 4 == (x % 8 is 0 or 7 ? 2 : x % 8 is 1 or 2 or 5 or 6 ? 1 : 0), "trellis" => y % 2 == 0 || (x + (y % 4 == 1 ? 0 : 2)) % 4 is 1 or 2, "weave" => (x + y) % 4 == 0 || (x - y + 8) % 8 == 2,
                    "dotGrid" => (x == 0 && y % 2 == 0) || (y == 0 && x % 2 == 0), "dotDmnd" => (x == y || x + y == 8) && x % 2 == 0, "shingle" => (x + y) % 8 == 7 || (x - y + 8) % 8 == 4 && y > 4, "divot" => (x == 3 && y is 1 or 3) || (x == 4 && y == 2) || (x == 7 && y is 5 or 7) || (x == 0 && y == 6),
                    "plaid" => y > 3 ? x < 4 : (x + y) % 2 == 0, "sphere" => (x - 1.5) * (x - 1.5) + (y - 1.5) * (y - 1.5) < 4 || (x - 5.5) * (x - 5.5) + (y - 5.5) * (y - 5.5) < 4, _ => order[y * 8 + x] < share * 64,
                };
                var c = front ? p.Foreground : p.Background;
                var at = y * 33 + 1 + x * 4;
                (rows[at], rows[at + 1], rows[at + 2], rows[at + 3]) = (c.R, c.G, c.B, c.A);
            }
        return OdfPng.Write(8, 8, rows);
    }

    private Look Picture(XElem e, string part, double width, double height)
    {
        if (e.Child("a:blip")?["r:embed"] is not { Length: > 0 } id || media(part, id) is not { } m) return new Look(" draw:fill=\"none\"", "");
        var name = Image(to.AddPicture(m.Data, m.Extension, m.Type));
        // a part of the picture, or one mirrored from tile to tile
        if (e.Child("a:srcRect")?.Attrs.Any(static a => a.Value is not ("0" or "0%")) == true || e.Child("a:tile")?["flip"] is not (null or "none")) Lost?.Invoke(Office.Formats.LossKind.PictureEffects);
        var see = e.Child("a:blip")?.Child("a:alphaModFix")?.Double("amt") is { } amount ? $" draw:opacity=\"{OdfUnits.Pct(amount / 100000)}\"" : "";
        var head = $" draw:fill=\"bitmap\" draw:fill-image-name=\"{name}\"{see}";
        var (own, tall) = ImageInfo.Read(m.Data)?.Points ?? (width, height);
        if (e.Child("a:tile") is { } tile)
        {
            double w = own * (tile.Double("sx") ?? 100000) / 100000, h = tall * (tile.Double("sy") ?? 100000) / 100000;
            var align = tile["algn"] switch { "t" => "top", "tr" => "top-right", "l" => "left", "ctr" => "center", "r" => "right", "bl" => "bottom-left", "b" => "bottom", "br" => "bottom-right", _ => "top-left" };
            static string Moved(string side, double by, double size) => by == 0 || size <= 0 ? "" : $" draw:fill-image-ref-point-{side}=\"{OdfUnits.Pct(((by / size) % 1 + 1) % 1)}\"";
            return new Look(head + $" style:repeat=\"repeat\" draw:fill-image-width=\"{OdfUnits.Pt(w)}\" draw:fill-image-height=\"{OdfUnits.Pt(h)}\" draw:fill-image-ref-point=\"{align}\"" + Moved("x", Units.EmuToPt(tile.Double("tx") ?? 0), w) + Moved("y", Units.EmuToPt(tile.Double("ty") ?? 0), h), "");
        }
        var r = e.Path("a:stretch", "a:fillRect");
        double Side(string s) => (r?.Double(s) ?? 0) / 100000;
        // a picture that does not fill its shape stands in the middle of it
        if (Side("l") > 0.001 || Side("t") > 0.001 || Side("r") > 0.001 || Side("b") > 0.001)
            return new Look(head + $" style:repeat=\"no-repeat\" draw:fill-image-width=\"{OdfUnits.Pt(width * (1 - Side("l") - Side("r")))}\" draw:fill-image-height=\"{OdfUnits.Pt(height * (1 - Side("t") - Side("b")))}\" draw:fill-image-ref-point=\"center\"", "");
        return new Look(head + " style:repeat=\"stretch\"", "");
    }

    // ───────────── lines ─────────────

    /// <param name="source">a:ln, for the color of the theme.</param>
    public Look Line(LineLook line, XElem? source, bool ends = false)
    {
        var color = line.Fill switch { SolidFill s => s.Color, GradientFill { Stops.Count: > 0 } g => g.Stops[0].Color, PatternFill p => p.Foreground, _ => (Rgba?)null };
        if (color is not { } c || c.A == 0) return new Look(" draw:stroke=\"none\"", "");
        var sb = new StringBuilder(line.Dash.Count == 0 ? " draw:stroke=\"solid\"" : $" draw:stroke=\"dash\" draw:stroke-dash=\"{Dash(line)}\"");
        sb.Append($" svg:stroke-width=\"{OdfUnits.Pt(line.Width)}\" svg:stroke-color=\"{OdfUnits.Color(c)}\" svg:stroke-opacity=\"{Opacity(c.A)}\" draw:stroke-linejoin=\"{line.Join switch { LineJoin.Miter => "miter", LineJoin.Bevel => "bevel", _ => "round" }}\" svg:stroke-linecap=\"{line.Cap switch { LineCap.Round => "round", LineCap.Square => "square", _ => "butt" }}\"");
        if (ends) sb.Append(Head(line.Head, "start", line.Width)).Append(Head(line.Tail, "end", line.Width));
        return new Look(sb.ToString(), Complex("loext:stroke-complex-color", source?.Child("a:solidFill")));
    }

    private string Dash(LineLook line)
    {
        // OpenDocument has two lengths and one distance
        var d = line.Dash;
        double first = d[0], gap = d.Count > 1 ? d[1] : d[0];
        var ones = 0;
        while (ones * 2 < d.Count && Math.Abs(d[ones * 2] - first) < 0.01) ones++;
        var twos = 0;
        var second = ones * 2 < d.Count ? d[ones * 2] : 0;
        while ((ones + twos) * 2 < d.Count && Math.Abs(d[(ones + twos) * 2] - second) < 0.01) twos++;
        var inside = $" draw:style=\"{(line.Cap == LineCap.Round ? "round" : "rect")}\" draw:dots1=\"{ones}\" draw:dots1-length=\"{OdfUnits.Pct(first)}\"{(twos > 0 ? $" draw:dots2=\"{twos}\" draw:dots2-length=\"{OdfUnits.Pct(second)}\"" : "")} draw:distance=\"{OdfUnits.Pct(gap)}\"";
        return _named.Add("Dash", inside, n => $"<draw:stroke-dash draw:name=\"{n}\"{inside}/>");
    }

    private string Head(ArrowHead head, string side, double width)
    {
        if (head.Kind == ArrowKind.None) return "";
        double Times(int size) => size switch { 0 => 2, 2 => 5, _ => 3 };
        double w = Times(head.Width), l = Times(head.Length);
        // the drawing stands on a square; its length is told by the shape of the box
        var tall = Math.Round(100 * l / w);
        string N(double share) => S(Math.Round(share * tall));
        var (word, path) = head.Kind switch
        {
            ArrowKind.Stealth => ("ArrowStealth", $"M50 0L100 {N(1)} 50 {N(0.6)} 0 {N(1)}Z"), ArrowKind.Diamond => ("ArrowDiamond", $"M50 0L100 {N(0.5)} 50 {N(1)} 0 {N(0.5)}Z"),
            ArrowKind.Oval => ("ArrowOval", $"M50 0C78 0 100 {N(0.22)} 100 {N(0.5)} 100 {N(0.78)} 78 {N(1)} 50 {N(1)} 22 {N(1)} 0 {N(0.78)} 0 {N(0.5)} 0 {N(0.22)} 22 0 50 0Z"),
            ArrowKind.Open => ("ArrowOpen", $"M50 0L100 {N(0.91)} 85 {N(1)} 50 {N(0.36)} 15 {N(1)} 0 {N(0.91)}Z"), _ => ("Arrow", $"M50 0L0 {N(1)}H100Z"),
        };
        var name = _named.Add(word, path, n => $"<draw:marker draw:name=\"{n}\" svg:viewBox=\"0 0 100 {S(tall)}\" svg:d=\"{path}\"/>");
        return $" draw:marker-{side}=\"{name}\" draw:marker-{side}-width=\"{OdfUnits.Pt(w * Math.Max(width, 2))}\" draw:marker-{side}-center=\"{(head.Kind is ArrowKind.Oval or ArrowKind.Diamond ? "true" : "false")}\"";
    }

    // ───────────── effects ─────────────

    /// <summary>Shadow, glow and soft edges.</summary>
    /// <param name="colorOf">The color inside of an effect.</param>
    public static Look Effects(ShadowLook? shadow, XElem? effects, Func<XElem?, Rgba?> colorOf)
    {
        var sb = new StringBuilder();
        if (shadow is { } s)
        {
            var a = s.Angle * Math.PI / 180;
            sb.Append($" draw:shadow=\"visible\" draw:shadow-offset-x=\"{OdfUnits.Pt(s.Distance * Math.Cos(a))}\" draw:shadow-offset-y=\"{OdfUnits.Pt(s.Distance * Math.Sin(a))}\" draw:shadow-color=\"{OdfUnits.Color(s.Color)}\" draw:shadow-opacity=\"{Opacity(s.Color.A)}\" loext:shadow-blur=\"{OdfUnits.Pt(s.Blur)}\"");
        }
        if (effects?.Child("a:glow") is { } glow && colorOf(glow) is { } c)
            sb.Append($" loext:glow-radius=\"{OdfUnits.Pt(Units.EmuToPt(glow.Double("rad") ?? 0))}\" loext:glow-color=\"{OdfUnits.Color(c)}\" loext:glow-transparency=\"{OdfUnits.Pct(Math.Round(1 - c.A / 255.0, 3))}\"");
        if (effects?.Child("a:softEdge")?.Double("rad") is > 0 and var soft) sb.Append($" loext:softedge-radius=\"{OdfUnits.Pt(Units.EmuToPt(soft))}\"");
        return new Look(sb.ToString(), "");
    }
}

/// <summary>A small picture file made from points.</summary>
internal static class OdfPng
{
    /// <param name="rows">Each row: a byte 0, then red, green, blue and opacity of its points.</param>
    public static byte[] Write(int width, int height, byte[] rows)
    {
        var to = new MemoryStream();
        to.Write([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]);
        Span<byte> head = stackalloc byte[13];
        System.Buffers.Binary.BinaryPrimitives.WriteInt32BigEndian(head, width);
        System.Buffers.Binary.BinaryPrimitives.WriteInt32BigEndian(head[4..], height);
        (head[8], head[9]) = (8, 6);
        Chunk("IHDR"u8, head);
        var packed = new MemoryStream();
        using (var z = new System.IO.Compression.ZLibStream(packed, System.IO.Compression.CompressionLevel.Optimal, true)) z.Write(rows);
        Chunk("IDAT"u8, packed.ToArray());
        Chunk("IEND"u8, []);
        return to.ToArray();

        void Chunk(ReadOnlySpan<byte> type, ReadOnlySpan<byte> data)
        {
            Span<byte> n = stackalloc byte[4];
            System.Buffers.Binary.BinaryPrimitives.WriteInt32BigEndian(n, data.Length);
            to.Write(n);
            byte[] all = [.. type, .. data];
            to.Write(all);
            System.Buffers.Binary.BinaryPrimitives.WriteUInt32BigEndian(n, Crc(all));
            to.Write(n);
        }

        static uint Crc(byte[] data)
        {
            var c = 0xFFFFFFFFu;
            foreach (var b in data)
            {
                c ^= b;
                for (var i = 0; i < 8; i++) c = (c & 1) != 0 ? c >> 1 ^ 0xEDB88320 : c >> 1;
            }
            return ~c;
        }
    }
}
