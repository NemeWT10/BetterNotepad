using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Drawing;

/// <summary>A color as Office stores it: 0xAARRGGBB.</summary>
public readonly record struct Rgba(uint Value)
{
    public static readonly Rgba Black = new(0xFF000000);
    public static readonly Rgba White = new(0xFFFFFFFF);

    public byte A => (byte)(Value >> 24);
    public byte R => (byte)(Value >> 16);
    public byte G => (byte)(Value >> 8);
    public byte B => (byte)Value;

    public static Rgba From(byte a, byte r, byte g, byte b) => new((uint)(a << 24 | r << 16 | g << 8 | b));

    public static Rgba From(double r, double g, double b, double a = 1) => From(Byte(a), Byte(r), Byte(g), Byte(b));

    /// <summary>"RRGGBB" or "AARRGGBB" (Excel; its alpha is meaningless and ignored). Null for "auto" and anything else.</summary>
    public static Rgba? Parse(string? hex)
    {
        if (hex is null) return null;
        if (hex.StartsWith('#')) hex = hex[1..];
        if (hex.Length is not (6 or 8) || !uint.TryParse(hex, System.Globalization.NumberStyles.AllowHexSpecifier, System.Globalization.CultureInfo.InvariantCulture, out var v)) return null;
        return new Rgba(v | 0xFF000000);
    }

    public string Hex => (Value & 0xFFFFFF).ToString("X6", System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>Perceived brightness 0…1.</summary>
    public double Luma => (0.299 * R + 0.587 * G + 0.114 * B) / 255;

    private static byte Byte(double v) => (byte)Math.Clamp(Math.Round(v * 255), 0, 255);
}

/// <summary>Color arithmetic of DrawingML, Word and Excel.</summary>
public static class ColorMath
{
    public static (double H, double S, double L) ToHsl(Rgba c)
    {
        double r = c.R / 255.0, g = c.G / 255.0, b = c.B / 255.0;
        double max = Math.Max(r, Math.Max(g, b)), min = Math.Min(r, Math.Min(g, b)), l = (max + min) / 2, d = max - min;
        if (d == 0) return (0, 0, l);
        var s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
        var h = max == r ? (g - b) / d + (g < b ? 6 : 0) : max == g ? (b - r) / d + 2 : (r - g) / d + 4;
        return (h / 6, s, l);
    }

    /// <param name="s">May be more than 1 (a:satMod 200 %): then only the finished color is cut to what can be shown, as Office does it.</param>
    public static Rgba FromHsl(double h, double s, double l, double a = 1)
    {
        l = Math.Clamp(l, 0, 1);
        if (s == 0) return Rgba.From(l, l, l, a);
        double q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
        return Rgba.From(Hue(h + 1.0 / 3), Hue(h), Hue(h - 1.0 / 3), a);

        double Hue(double t)
        {
            t -= Math.Floor(t);
            return t < 1.0 / 6 ? p + (q - p) * 6 * t : t < 0.5 ? q : t < 2.0 / 3 ? p + (q - p) * (2.0 / 3 - t) * 6 : p;
        }
    }

    /// <summary>
    /// Excel's tint: -1 (black) … 0 … 1 (white), on the lightness. Excel counts hue, lightness and saturation in whole steps of 240 (the
    /// old way of Windows), and its colors come out exactly only with the same roundings.
    /// </summary>
    public static Rgba ExcelTint(Rgba c, double tint)
    {
        if (tint == 0) return c;
        const int m = 240;
        int r = c.R, g = c.G, b = c.B, max = Math.Max(r, Math.Max(g, b)), min = Math.Min(r, Math.Min(g, b)), d = max - min;
        int l = ((max + min) * m + 255) / 510, h = 0, s = 0;
        if (d > 0)
        {
            s = l <= m / 2 ? (d * m + (max + min) / 2) / (max + min) : (d * m + (510 - max - min) / 2) / (510 - max - min);
            int Part(int x) => ((max - x) * (m / 6) + d / 2) / d;
            h = r == max ? Part(b) - Part(g) : g == max ? m / 3 + Part(r) - Part(b) : 2 * m / 3 + Part(g) - Part(r);
            h = (h + m) % m;
        }
        // tints are stored as 32767ths, a hair below what was meant (0.59999 for 60 %): 143.998 counts as 144
        l = Math.Clamp((int)((tint < 0 ? l * (1 + tint) : l * (1 - tint) + (m - m * (1 - tint))) + 0.01), 0, m);
        if (s == 0)
        {
            var grey = (byte)((l * 255 + m / 2) / m);
            return Rgba.From(c.A, grey, grey, grey);
        }
        int high = l <= m / 2 ? (l * (m + s) + m / 2) / m : l + s - (l * s + m / 2) / m, low = 2 * l - high;
        return Rgba.From(c.A, One(h + m / 3), One(h), One(h - m / 3));

        byte One(int x)
        {
            x = (x + m) % m;
            var v = x < m / 6 ? low + ((high - low) * x + m / 12) / (m / 6) : x < m / 2 ? high : x < 2 * m / 3 ? low + ((high - low) * (2 * m / 3 - x) + m / 12) / (m / 6) : low;
            return (byte)Math.Clamp((v * 255 + m / 2) / m, 0, 255);
        }
    }

    /// <summary>Word's w:themeTint / w:themeShade: hex 00…FF, how much of the color stays.</summary>
    public static Rgba WordTintShade(Rgba c, string? tint, string? shade)
    {
        if (Byte(tint) is { } t)
        {
            var (h, s, l) = ToHsl(c);
            c = FromHsl(h, s, l * t + (1 - t), c.A / 255.0);
        }
        if (Byte(shade) is { } d)
        {
            var (h, s, l) = ToHsl(c);
            c = FromHsl(h, s, l * d, c.A / 255.0);
        }
        return c;

        static double? Byte(string? hex) => byte.TryParse(hex, System.Globalization.NumberStyles.AllowHexSpecifier, System.Globalization.CultureInfo.InvariantCulture, out var b) ? b / 255.0 : null;
    }

    /// <summary>The children of a DrawingML color (a:lumMod, a:tint, a:alpha…) applied in order.</summary>
    public static Rgba Transform(Rgba c, IEnumerable<XElem> transforms)
    {
        var a = c.A / 255.0;
        foreach (var t in transforms)
        {
            var v = (t.Double("val") ?? 0) / 100000;
            switch (t.Local)
            {
                case "alpha": a = v; break;
                case "alphaMod": a *= v; break;
                case "alphaOff": a += v; break;
                case "lumMod": { var (h, s, l) = ToHsl(c); c = FromHsl(h, s, l * v); break; }
                case "lumOff": { var (h, s, l) = ToHsl(c); c = FromHsl(h, s, l + v); break; }
                case "lum": { var (h, s, _) = ToHsl(c); c = FromHsl(h, s, v); break; }
                case "satMod": { var (h, s, l) = ToHsl(c); c = FromHsl(h, s * v, l); break; }
                case "satOff": { var (h, s, l) = ToHsl(c); c = FromHsl(h, s + v, l); break; }
                case "sat": { var (h, _, l) = ToHsl(c); c = FromHsl(h, v, l); break; }
                case "hueMod": { var (h, s, l) = ToHsl(c); c = FromHsl(h * v, s, l); break; }
                case "hueOff": { var (h, s, l) = ToHsl(c); c = FromHsl(h + v * 100000 / 21600000, s, l); break; }
                case "shade": c = Shade(c, v); break;
                case "tint": c = Tint(c, v); break;
                case "gray": { var g = (0.2126 * c.R + 0.7152 * c.G + 0.0722 * c.B) / 255; c = Rgba.From(g, g, g); break; }
                case "inv": c = Linear(c, x => 1 - x); break;
                case "comp": { var (h, s, l) = ToHsl(c); c = FromHsl(h + 0.5, s, l); break; }
            }
        }
        return Rgba.From((byte)Math.Clamp(Math.Round(a * 255), 0, 255), c.R, c.G, c.B);
    }

    /// <summary>a:shade: how much of the color stays when it is mixed with black.</summary>
    public static Rgba Shade(Rgba c, double keep) => Linear(c, x => x * keep);

    /// <summary>a:tint: how much of the color stays when it is mixed with white.</summary>
    public static Rgba Tint(Rgba c, double keep) => Linear(c, x => x * keep + (1 - keep));

    /// <summary>Shade and tint work in linear light.</summary>
    private static Rgba Linear(Rgba c, Func<double, double> f)
    {
        return Rgba.From(One(c.R), One(c.G), One(c.B), c.A / 255.0);

        double One(byte v)
        {
            var s = v / 255.0;
            var x = Math.Clamp(f(s <= 0.04045 ? s / 12.92 : Math.Pow((s + 0.055) / 1.055, 2.4)), 0, 1);
            return x <= 0.0031308 ? x * 12.92 : 1.055 * Math.Pow(x, 1 / 2.4) - 0.055;
        }
    }
}

/// <summary>The color and font scheme of a document (theme1.xml).</summary>
public sealed class Theme
{
    private readonly Dictionary<string, Rgba> _colors = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _majorScripts = new(StringComparer.Ordinal), _minorScripts = new(StringComparer.Ordinal);

    /// <summary>The Office theme since 2023: what Word and Excel take today when a document has none.</summary>
    public static Theme Default { get; } = new();

    public string MajorLatin { get; private set; } = "Aptos Display";
    public string MinorLatin { get; private set; } = "Aptos";
    public string MajorEastAsia { get; private set; } = "";
    public string MinorEastAsia { get; private set; } = "";
    public string MajorComplex { get; private set; } = "";
    public string MinorComplex { get; private set; } = "";

    /// <summary>The raw a:fmtScheme (fills, lines and effects shapes refer to by index), null without one.</summary>
    public XElem? FormatScheme { get; private set; }

    private Theme()
    {
        foreach (var (k, v) in new[]
                 {
                     ("dk1", 0x000000u), ("lt1", 0xFFFFFFu), ("dk2", 0x0E2841u), ("lt2", 0xE8E8E8u), ("accent1", 0x156082u), ("accent2", 0xE97132u),
                     ("accent3", 0x196B24u), ("accent4", 0x0F9ED5u), ("accent5", 0xA02B93u), ("accent6", 0x4EA72Eu), ("hlink", 0x467886u), ("folHlink", 0x96607Du),
                 })
            _colors[k] = new Rgba(v | 0xFF000000);
    }

    /// <summary>The theme linked from a main part (document.xml, workbook.xml).</summary>
    public static Theme Load(OfficePackage package, string mainPart)
    {
        try
        {
            return package.PartByKind(mainPart, "theme") is { } part && package.ReadXml(part) is { } root ? Parse(root) : Default;
        }
        catch (InvalidDataException)
        {
            return Default;
        }
    }

    public static Theme Parse(XElem root)
    {
        var t = new Theme();
        if (root.Child("a:themeElements") is { } el) t.Take(el);
        return t;
    }

    /// <summary>
    /// The same theme with what a page or chart puts in place of its colors, fonts or formats (a:themeOverride); what that leaves out stays.
    /// </summary>
    public Theme Overridden(XElem? own)
    {
        if (own is null || !own.Children.Any(static c => c.Name is "a:clrScheme" or "a:fontScheme" or "a:fmtScheme")) return this;
        var t = new Theme
        {
            MajorLatin = MajorLatin, MinorLatin = MinorLatin, MajorEastAsia = MajorEastAsia, MinorEastAsia = MinorEastAsia, MajorComplex = MajorComplex, MinorComplex = MinorComplex, FormatScheme = FormatScheme, _map = _map,
        };
        foreach (var (k, v) in _colors) t._colors[k] = v;
        foreach (var (k, v) in _majorScripts) t._majorScripts[k] = v;
        foreach (var (k, v) in _minorScripts) t._minorScripts[k] = v;
        t.Take(own);
        return t;
    }

    /// <summary>What a:themeElements or a:themeOverride says.</summary>
    private void Take(XElem el)
    {
        var t = this;
        if (el.Child("a:clrScheme") is { } cs)
            foreach (var c in cs.Children)
                if (c.Children.Count > 0 && SchemeColor(c.Children[0]) is { } rgb) t._colors[c.Local] = rgb;
        if (el.Child("a:fontScheme") is { } fs)
        {
            if (fs.Child("a:majorFont") is { } major)
            {
                t._majorScripts.Clear();
                t.MajorLatin = Face(major, "a:latin") ?? t.MajorLatin;
                t.MajorEastAsia = Face(major, "a:ea") ?? "";
                t.MajorComplex = Face(major, "a:cs") ?? "";
                Scripts(major, t._majorScripts);
            }
            if (fs.Child("a:minorFont") is { } minor)
            {
                t._minorScripts.Clear();
                t.MinorLatin = Face(minor, "a:latin") ?? t.MinorLatin;
                t.MinorEastAsia = Face(minor, "a:ea") ?? "";
                t.MinorComplex = Face(minor, "a:cs") ?? "";
                Scripts(minor, t._minorScripts);
            }
        }
        t.FormatScheme = el.Child("a:fmtScheme") ?? t.FormatScheme;

        static string? Face(XElem f, string name) => f.Child(name)?["typeface"] is { Length: > 0 } s ? s : null;

        static void Scripts(XElem f, Dictionary<string, string> into)
        {
            foreach (var x in f.ChildrenNamed("a:font"))
                if (x["script"] is { } s && x["typeface"] is { Length: > 0 } face) into[s] = face;
        }

        static Rgba? SchemeColor(XElem e) => e.Name switch
        {
            "a:srgbClr" => Rgba.Parse(e["val"]),
            "a:sysClr" => Rgba.Parse(e["lastClr"]) ?? (e["val"] == "window" ? Rgba.White : Rgba.Black),
            _ => null,
        };
    }

    /// <summary>The font of a script ("Jpan", "Arab"…) when the scheme names one.</summary>
    public string? ScriptFont(bool major, string script) => (major ? _majorScripts : _minorScripts).GetValueOrDefault(script);

    private IReadOnlyDictionary<string, string>? _map;

    /// <summary>
    /// The same theme seen through a color map (p:clrMap of a slide master): <paramref name="map"/> says which slot "bg1", "tx1", "accent1"…
    /// stand for.
    /// </summary>
    public Theme Mapped(IReadOnlyDictionary<string, string>? map)
    {
        var t = (Theme)MemberwiseClone();
        t._map = map;
        return t;
    }

    /// <summary>
    /// A scheme color by any of its names: DrawingML "accent1", "tx1", "bg1", Word "text1", "background2", "hyperlink". Null when unknown.
    /// </summary>
    public Rgba? Color(string? name) => _map is not null && name is not null && _map.TryGetValue(name, out var slot) ? Slot(slot) : Slot(name);

    private Rgba? Slot(string? name) => name switch
    {
        null or "none" => null,
        "tx1" or "text1" or "dark1" => _colors["dk1"],
        "bg1" or "background1" or "light1" => _colors["lt1"],
        "tx2" or "text2" or "dark2" => _colors["dk2"],
        "bg2" or "background2" or "light2" => _colors["lt2"],
        "hyperlink" => _colors["hlink"],
        "followedHyperlink" => _colors["folHlink"],
        _ => _colors.TryGetValue(name, out var c) ? c : null,
    };

    /// <summary>Excel's theme index: 0 = lt1, 1 = dk1, 2 = lt2, 3 = dk2, 4… = accents, 10 / 11 = links.</summary>
    public Rgba? ExcelColor(int index) => index switch
    {
        0 => _colors["lt1"], 1 => _colors["dk1"], 2 => _colors["lt2"], 3 => _colors["dk2"],
        >= 4 and <= 9 => _colors["accent" + (index - 3)],
        10 => _colors["hlink"], 11 => _colors["folHlink"],
        _ => null,
    };

    /// <summary>
    /// A DrawingML color element (a:srgbClr, a:schemeClr, a:sysClr, a:prstClr, a:hslClr, a:scrgbClr) with its transforms.
    /// <paramref name="placeholder"/> = what phClr means here.
    /// </summary>
    public Rgba? DrawingColor(XElem? e, Rgba? placeholder = null)
    {
        if (e is null) return null;
        Rgba? c = e.Name switch
        {
            "a:srgbClr" => Rgba.Parse(e["val"]),
            "a:schemeClr" => e["val"] == "phClr" ? placeholder : Color(e["val"]),
            "a:sysClr" => Rgba.Parse(e["lastClr"]) ?? (e["val"] is "window" ? Rgba.White : Rgba.Black),
            "a:prstClr" => PresetColors.Get(e["val"]),
            "a:hslClr" => ColorMath.FromHsl((e.Double("hue") ?? 0) / 21600000, (e.Double("sat") ?? 0) / 100000, (e.Double("lum") ?? 0) / 100000),
            "a:scrgbClr" => Rgba.From(Gamma(e.Double("r")), Gamma(e.Double("g")), Gamma(e.Double("b"))),
            _ => null,
        };
        return c is { } v ? ColorMath.Transform(v, e.Children) : null;

        static double Gamma(double? x)
        {
            var v = Math.Clamp((x ?? 0) / 100000, 0, 1);
            return v <= 0.0031308 ? v * 12.92 : 1.055 * Math.Pow(v, 1 / 2.4) - 0.055;
        }
    }

    /// <summary>The color inside a wrapper such as a:solidFill.</summary>
    public Rgba? ColorIn(XElem? wrapper, Rgba? placeholder = null) => wrapper is { Children.Count: > 0 } ? DrawingColor(wrapper.Children[0], placeholder) : null;
}
