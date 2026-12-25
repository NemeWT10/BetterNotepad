using System.Buffers.Binary;
using System.Text;
using BetterNotepad.Office.Legacy.Drawing;

namespace BetterNotepad.Office.Legacy.PowerPoint;

/// <summary>Fills, lines and shadows of shapes, from old options to DrawingML.</summary>
internal sealed class PptInk(PptPage page)
{
    // ───────────── colors ─────────────

    /// <summary>A color as an element; the upper byte says what the others mean.</summary>
    private string Color(EscherOptions options, int property, int otherwise, int opacity = 0, int change = 0)
    {
        var v = options.Get(property, otherwise);
        var alpha = opacity != 0 && options.Has(opacity) ? Math.Clamp((long)Math.Round((uint)options.Get(opacity) * 100000.0 / 65536), 0, 100000) : 100000;
        return Element(options, v, alpha, change);
    }

    private string Element(EscherOptions options, int v, long alpha = 100000, int depth = 0)
    {
        var inside = alpha < 100000 ? $"<a:alpha val=\"{alpha.S()}\"/>" : "";
        if ((v & 0x08000000) != 0 && (v & 0xFF) < 8) return page.Scheme(v & 0xFF, inside);
        return PptPage.Rgb(Rgb(options, v, depth), inside);
    }

    private uint Rgb(EscherOptions options, int v, int depth = 0)
    {
        if ((v & 0x08000000) != 0) return page.Colors[Math.Min(v & 0xFF, 7)];
        if ((v & 0x10000000) == 0) return Plain(v);
        // made from another color of the same shape: darker, lighter…
        var from = (v & 0xFF) switch { 0xF0 or 0xF1 or 0xF7 => 0x181, 0xF2 => 0x1C0, 0xF3 => 0x201, 0xF5 => 0x183, 0xF6 => 0x1C2, _ => 0x181 };
        var rgb = depth > 3 ? 0x808080u : (v & 0xF0) == 0xF0 ? Rgb(options, options.Get(from, 0xFFFFFF), depth + 1) : SystemColor(v & 0xFF);
        int amount = v >> 16 & 0xFF, how = v >> 8 & 0xF;
        uint Each(Func<int, int> change)
        {
            int r = change((int)(rgb >> 16 & 0xFF)), g = change((int)(rgb >> 8 & 0xFF)), b = change((int)(rgb & 0xFF));
            return (uint)(Math.Clamp(r, 0, 255) << 16 | Math.Clamp(g, 0, 255) << 8 | Math.Clamp(b, 0, 255));
        }
        rgb = how switch
        {
            1 => Each(c => c * amount / 255),
            2 => Each(c => 255 - (255 - c) * amount / 255),
            3 => Each(c => c + amount),
            4 => Each(c => c - amount),
            5 => Each(c => amount - c),
            6 => Each(c => c < amount ? 0 : 255),
            _ => rgb,
        };
        if ((v & 0x2000) != 0) rgb = Each(c => c ^ 0x80);
        if ((v & 0x4000) != 0) rgb = Each(c => 255 - c);
        return rgb;
    }

    private static uint Plain(int v) => (uint)((v & 0xFF) << 16 | (v & 0xFF00) | (v >> 16 & 0xFF));

    private static uint SystemColor(int n) => n switch { 5 or 14 => 0xFFFFFF, 13 => 0x0078D7, 15 or 4 => 0xF0F0F0, 16 => 0xA0A0A0, _ => 0x000000 };

    // ───────────── fill ─────────────

    /// <param name="inherits">The shape follows a placeholder: what it does not say itself is left out.</param>
    public string Fill(EscherOptions o, bool inherits = false)
    {
        var says = o.Flag(0x1BF, 0x10, true) == o.Flag(0x1BF, 0x10, false);
        if (inherits && !says && !o.Has(0x180) && !o.Has(0x181)) return "";
        if (!o.Flag(0x1BF, 0x10, true)) return "<a:noFill/>";
        var turns = $" rotWithShape=\"{(o.Flag(0x1BF, 0x20, false) ? 1 : 0)}\"";
        switch (o.Get(0x180))
        {
            case 1 when page.Deck.Pattern(o.Get(0x186), Rgb(o, o.Get(0x181, 0xFFFFFF)), Rgb(o, o.Get(0x183, 0xFFFFFF)), page) is { } pattern:
                return $"<a:blipFill dpi=\"0\"{turns}><a:blip r:embed=\"{pattern}\"/><a:srcRect/><a:tile tx=\"0\" ty=\"0\" sx=\"100000\" sy=\"100000\" flip=\"none\" algn=\"tl\"/></a:blipFill>";
            case 2 or 3 when page.Deck.Picture(o.Get(0x186), page) is { } picture:
                var opacity = o.Has(0x182) && o.Get(0x182) is >= 0 and < 65536 and var part ? $"<a:alphaModFix amt=\"{(part * 100000L / 65536).S()}\"/>" : "";
                return $"<a:blipFill dpi=\"0\"{turns}><a:blip r:embed=\"{picture}\"{(opacity.Length == 0 ? "/>" : $">{opacity}</a:blip>")}<a:srcRect/>"
                    + (o.Get(0x180) == 3 ? "<a:stretch><a:fillRect/></a:stretch>" : "<a:tile tx=\"0\" ty=\"0\" sx=\"100000\" sy=\"100000\" flip=\"none\" algn=\"tl\"/>") + "</a:blipFill>";
            case >= 4 and <= 8: return Gradient(o, turns);
            case 9: return page.Background.Length > 0 ? page.Background : "<a:noFill/>";
            default: return $"<a:solidFill>{Color(o, 0x181, 0xFFFFFF, 0x182)}</a:solidFill>";
        }
    }

    private string Gradient(EscherOptions o, string turns)
    {
        string first = Color(o, 0x181, 0xFFFFFF, 0x182), second = Color(o, 0x183, 0xFFFFFF, 0x184);
        var focus = Math.Clamp(o.Get(0x18C), -100, 100);
        var stops = new List<(long At, string Color)>();
        var list = o.Data(0x197).Span;
        var count = list.Length < 6 ? 0 : Math.Min(BinaryPrimitives.ReadUInt16LittleEndian(list), (list.Length - 6) / 8);
        for (var i = 0; i < Math.Min(count, 100); i++)
        {
            var at = Math.Clamp(BinaryPrimitives.ReadInt32LittleEndian(list[(10 + i * 8)..]) * 100000L / 65536, 0, 100000);
            var opacity = 100000L;
            // opacity runs evenly from the first color to the last
            if (o.Has(0x182) || o.Has(0x184)) opacity = (long)((uint)o.Get(0x182, 65536) / 65536.0 * (100000 - at) + (uint)o.Get(0x184, 65536) / 65536.0 * at);
            stops.Add((at, Element(o, BinaryPrimitives.ReadInt32LittleEndian(list[(6 + i * 8)..]), Math.Clamp(opacity, 0, 100000))));
        }
        if (stops.Count < 2) stops = [(0, first), (100000, second)];
        stops.Sort(static (a, b) => a.At.CompareTo(b.At));
        // the focus is where the last color stands; the other half mirrors the way to it
        var reversed = stops.Select(static s => (At: 100000 - s.At, s.Color)).Reverse().ToList();
        List<(long At, string Color)> all;
        if (focus == 100) all = stops;
        else if (focus is 0 or -100) all = reversed;
        else
        {
            var (to, back) = focus > 0 ? (stops, reversed) : (reversed, stops);
            var middle = Math.Abs(focus) * 1000L;
            all = [.. to.Select(s => (s.At * middle / 100000, s.Color)), .. back.Skip(1).Select(s => (middle + s.At * (100000 - middle) / 100000, s.Color))];
        }
        var gs = string.Concat(all.Select(static s => $"<a:gs pos=\"{s.At.S()}\">{s.Color}</a:gs>"));
        string way;
        if (o.Get(0x180) is 4 or 7)
        {
            var angle = ((90 - o.Get(0x18B) / 65536.0) % 360 + 360) % 360;
            way = $"<a:lin ang=\"{((long)Math.Round(angle * 60000) % 21600000).S()}\" scaled=\"{(o.Get(0x180) == 7 ? 1 : 0)}\"/>";
        }
        else
        {
            long Part(int property) => Math.Clamp((long)Math.Round(o.Get(property) * 100000.0 / 65536), 0, 100000);
            long left = Part(0x18D), top = Part(0x18E), right = Part(0x18F), bottom = Part(0x190);
            way = $"<a:path path=\"{(o.Get(0x180) == 5 ? "rect" : "shape")}\"><a:fillToRect l=\"{left.S()}\" t=\"{top.S()}\" r=\"{(100000 - right).S()}\" b=\"{(100000 - bottom).S()}\"/></a:path>";
        }
        return $"<a:gradFill{turns}><a:gsLst>{gs}</a:gsLst>{way}</a:gradFill>";
    }

    // ───────────── line ─────────────

    public string Line(EscherOptions o, bool inherits = false)
    {
        var says = o.Flag(0x1FF, 8, true) == o.Flag(0x1FF, 8, false);
        if (inherits && !says && !o.Has(0x1C0) && !o.Has(0x1CB)) return "";
        if (!o.Flag(0x1FF, 8, true)) return "<a:ln><a:noFill/></a:ln>";
        var compound = o.Get(0x1CD) switch { 1 => " cmpd=\"dbl\"", 2 => " cmpd=\"thickThin\"", 3 => " cmpd=\"thinThick\"", 4 => " cmpd=\"tri\"", _ => "" };
        var cap = o.Get(0x1D7, 2) switch { 0 => " cap=\"rnd\"", 1 => " cap=\"sq\"", _ => "" };
        var dash = ShapeXml.Dash(o.Get(0x1CE));
        var join = o.Get(0x1D6, 2) switch { 0 => "<a:bevel/>", 1 => "<a:miter lim=\"800000\"/>", _ => "<a:round/>" };
        return $"<a:ln w=\"{Math.Clamp(o.Get(0x1CB, 9525), 0, 20116800).S()}\"{cap}{compound}><a:solidFill>{Color(o, 0x1C0, 0, 0x1C1)}</a:solidFill>{(dash == "solid" ? "" : $"<a:prstDash val=\"{dash}\"/>")}{join}"
            + End("headEnd", o.Get(0x1D0), o.Get(0x1D2, 1), o.Get(0x1D3, 1)) + End("tailEnd", o.Get(0x1D1), o.Get(0x1D4, 1), o.Get(0x1D5, 1)) + "</a:ln>";
    }

    private static string End(string element, int kind, int width, int length)
    {
        static string Size(int v) => v switch { 0 => "sm", 2 => "lg", _ => "med" };
        var xml = ShapeXml.End(element, kind);
        return xml.Length == 0 || (width == 1 && length == 1) ? xml : xml.Replace("/>", $" w=\"{Size(width)}\" len=\"{Size(length)}\"/>", StringComparison.Ordinal);
    }

    // ───────────── effects ─────────────

    public string Shadow(EscherOptions o)
    {
        if (!o.Flag(0x23F, 2, false)) return "";
        double x = o.Get(0x205, 25400), y = o.Get(0x206, 25400);
        var kind = o.Get(0x200);
        var angle = (Math.Atan2(y, x) * 180 / Math.PI + 360) % 360;
        var sb = new StringBuilder("<a:effectLst><a:outerShdw");
        if (o.Get(0x21C) is > 0 and var blur) sb.Append($" blurRad=\"{blur.S()}\"");
        if (x != 0 || y != 0) sb.Append($" dist=\"{((long)Math.Sqrt(x * x + y * y)).S()}\" dir=\"{((long)(angle * 60000) % 21600000).S()}\"");
        if (kind == 2)
        {
            double sx = o.Get(0x209, 65536) / 65536.0, kx = o.Get(0x20A) / 65536.0, ky = o.Get(0x20B) / 65536.0, sy = o.Get(0x20C, 65536) / 65536.0;
            static long Turn(double slope) => (long)(Math.Atan(slope) * 180 / Math.PI * 60000);
            if (sx != 1) sb.Append($" sx=\"{((long)(sx * 100000)).S()}\"");
            if (sy != 1) sb.Append($" sy=\"{((long)(sy * 100000)).S()}\"");
            if (kx != 0) sb.Append($" kx=\"{Turn(kx).S()}\"");
            if (ky != 0) sb.Append($" ky=\"{Turn(ky).S()}\"");
        }
        int across = o.Get(0x210), down = o.Get(0x211);
        var align = (down < -16384 ? "t" : down > 16384 ? "b" : "") + (across < -16384 ? "l" : across > 16384 ? "r" : "");
        sb.Append($" algn=\"{(align.Length == 0 ? "ctr" : align)}\" rotWithShape=\"0\">{Color(o, 0x201, 0x808080, 0x204)}</a:outerShdw></a:effectLst>");
        return sb.ToString();
    }

    /// <summary>What happens to the colors of a picture.</summary>
    public string PictureChanges(EscherOptions o)
    {
        var sb = new StringBuilder();
        if (o.Has(0x107) && o.Get(0x107) != -1)
        {
            var clear = Rgb(o, o.Get(0x107));
            sb.Append($"<a:clrChange><a:clrFrom>{PptPage.Rgb(clear, "")}</a:clrFrom><a:clrTo>{PptPage.Rgb(clear, "<a:alpha val=\"0\"/>")}</a:clrTo></a:clrChange>");
        }
        double contrast = o.Get(0x108, 65536) / 65536.0;
        var bright = Math.Clamp(o.Get(0x109) * 100000.0 / 32768, -100000, 100000);
        var sharp = contrast <= 1 ? (contrast - 1) * 100000 : (1 - 1 / contrast) * 100000;
        if (Math.Abs(sharp) >= 1 || Math.Abs(bright) >= 1)
            sb.Append($"<a:lum{(Math.Abs(bright) >= 1 ? $" bright=\"{((long)Math.Round(bright / 1000) * 1000).S()}\"" : "")}{(Math.Abs(sharp) >= 1 ? $" contrast=\"{((long)Math.Round(sharp / 1000) * 1000).S()}\"" : "")}/>");
        if (o.Flag(0x13F, 2, false)) sb.Append("<a:biLevel thresh=\"50000\"/>");
        else if (o.Flag(0x13F, 4, false)) sb.Append("<a:grayscl/>");
        return sb.ToString();
    }
}
