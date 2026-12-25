using System.Globalization;
using System.Text;
using BetterNotepad.Office.Legacy.Word;
using BetterNotepad.Office.Rtf;

namespace BetterNotepad.Office.Legacy.Rtf;

/// <summary>The tables in front of the text: fonts, colors, authors of changes.</summary>
internal sealed class RtfTables
{
    public sealed class Font
    {
        public string Name = "", Other = "", Family = "auto", Panose = "";
        public int Charset = 1, Page, Pitch;
    }

    private readonly record struct Color(string? Rgb, string? Theme, int Tint, int Shade);

    private readonly Dictionary<int, Font> _fonts = [];
    private readonly List<Color> _colors = [];

    public List<string> Authors { get; } = [];

    /// <summary>Font of \plain.</summary>
    public int DefaultFont { get; set; }

    public int DefaultPage { get; set; } = 1252;

    // ───────────── fonts ─────────────

    public Font FontAt(int number)
    {
        if (!_fonts.TryGetValue(number, out var f)) _fonts[number] = f = new Font();
        return f;
    }

    /// <summary>By the number as properties hold it (+ 1; 0 = the font of \plain).</summary>
    public string? FontName(int number) => _fonts.TryGetValue(number == 0 ? DefaultFont : number - 1, out var f) && f.Name.Length > 0 ? f.Name : null;

    public bool IsSymbol(int font) => _fonts.TryGetValue(font, out var f) && f.Charset == RtfEncodings.SymbolCharset;

    /// <summary>The encoding of bytes written in a font.</summary>
    public Encoding EncodingOf(int font)
    {
        var page = _fonts.TryGetValue(font, out var f) ? f.Page > 0 ? f.Page : RtfEncodings.PageOf(f.Charset) : 0;
        return RtfEncodings.Get(page > 0 ? page : DefaultPage);
    }

    public string FontsXml()
    {
        var sb = new StringBuilder("<w:fonts " + DocConverter.Names + ">");
        foreach (var f in _fonts.Values.Where(static f => f.Name.Length > 0).DistinctBy(static f => f.Name, StringComparer.OrdinalIgnoreCase))
        {
            sb.Append($"<w:font w:name=\"{DocLook.Attr(f.Name)}\">");
            if (f.Other.Length > 0) sb.Append($"<w:altName w:val=\"{DocLook.Attr(f.Other)}\"/>");
            if (f.Panose.Length == 20) sb.Append($"<w:panose1 w:val=\"{f.Panose}\"/>");
            sb.Append($"<w:charset w:val=\"{f.Charset & 0xFF:X2}\"/><w:family w:val=\"{f.Family}\"/><w:pitch w:val=\"{f.Pitch switch { 1 => "fixed", 2 => "variable", _ => "default" }}\"/></w:font>");
        }
        return sb.Append("</w:fonts>").ToString();
    }

    // ───────────── colors ─────────────

    public void AddColor(int? red, int green, int blue, string? theme, int tint, int shade) =>
        _colors.Add(new Color(red is { } r ? $"{r & 0xFF:X2}{green & 0xFF:X2}{blue & 0xFF:X2}" : null, theme, tint, shade));

    /// <summary>"RRGGBB", null = automatic.</summary>
    public string? Rgb(int number) => number >= 0 && number < _colors.Count ? _colors[number].Rgb : null;

    public string ColorXml(string element, int number)
    {
        if (Rgb(number) is not { } rgb) return $"<w:{element} w:val=\"auto\"/>";
        var c = _colors[number];
        var theme = c.Theme is null ? "" : $" w:themeColor=\"{c.Theme}\"" + (c.Tint is > 0 and < 255 ? $" w:themeTint=\"{c.Tint:X2}\"" : "") + (c.Shade is > 0 and < 255 ? $" w:themeShade=\"{c.Shade:X2}\"" : "");
        return $"<w:{element} w:val=\"{rgb}\"{theme}/>";
    }

    private static readonly (string Name, int Rgb)[] Pens =
    [
        ("black", 0x000000), ("blue", 0x0000FF), ("cyan", 0x00FFFF), ("green", 0x00FF00), ("magenta", 0xFF00FF), ("red", 0xFF0000), ("yellow", 0xFFFF00), ("white", 0xFFFFFF), ("darkBlue", 0x000080),
        ("darkCyan", 0x008080), ("darkGreen", 0x008000), ("darkMagenta", 0x800080), ("darkRed", 0x800000), ("darkYellow", 0x808000), ("darkGray", 0x808080), ("lightGray", 0xC0C0C0),
    ];

    /// <summary>The pen nearest to a color: there are sixteen of them.</summary>
    public string Highlight(int number)
    {
        if (number == 0 || Rgb(number) is not { } rgb) return "none";
        var v = int.Parse(rgb, NumberStyles.HexNumber, CultureInfo.InvariantCulture);
        static int Far(int a, int b, int shift) => (a >> shift & 0xFF) - (b >> shift & 0xFF) is var d ? d * d : 0;
        return Pens.MinBy(p => Far(p.Rgb, v, 16) + Far(p.Rgb, v, 8) + Far(p.Rgb, v, 0)).Name;
    }

    // ───────────── borders and shading ─────────────

    /// <summary>The kind of line a control word stands for, null for other words.</summary>
    public static string? Line(string word) => word switch
    {
        "brdrs" => "single", "brdrth" => "thick", "brdrdb" => "double", "brdrdot" => "dotted", "brdrdash" => "dashed", "brdrhair" => "single", "brdrdashsm" => "dashSmallGap", "brdrdashd" => "dotDash",
        "brdrdashdd" => "dotDotDash", "brdrtriple" => "triple", "brdrtnthsg" => "thinThickSmallGap", "brdrthtnsg" => "thickThinSmallGap", "brdrtnthtnsg" => "thinThickThinSmallGap", "brdrtnthmg" => "thinThickMediumGap",
        "brdrthtnmg" => "thickThinMediumGap", "brdrtnthtnmg" => "thinThickThinMediumGap", "brdrtnthlg" => "thinThickLargeGap", "brdrthtnlg" => "thickThinLargeGap", "brdrtnthtnlg" => "thinThickThinLargeGap",
        "brdrwavy" => "wave", "brdrwavydb" => "doubleWave", "brdrdashdotstr" => "dashDotStroked", "brdremboss" => "threeDEmboss", "brdrengrave" => "threeDEngrave", "brdroutset" => "outset", "brdrinset" => "inset",
        "brdrnone" or "brdrnil" => "nil", "brdrtbl" => "nil", _ => null,
    };

    public string BorderXml(string side, RtfBorder b)
    {
        if (b.Line is null or "nil") return $"<w:{side} w:val=\"nil\"/>";
        // twips here, eighths of a point there; Word draws no line without a width as its thinnest
        var width = Math.Clamp((int)Math.Round(b.Width * 8 / 20.0), 2, 96);
        return $"<w:{side} w:val=\"{b.Line}\" w:sz=\"{width}\" w:space=\"{Math.Clamp(b.Space / 20, 0, 31)}\" w:color=\"{Rgb(b.Color) ?? "auto"}\"{(b.Shadow ? " w:shadow=\"1\"" : "")}/>";
    }

    /// <summary>"horiz" behind a prefix ("bg", "clbg", "chbg", "trbg") → the pattern as OOXML names it.</summary>
    public static string? Pattern(string word, string prefix) => !word.StartsWith(prefix, StringComparison.Ordinal) ? null : word[prefix.Length..] switch
    {
        "horiz" => "thinHorzStripe", "vert" => "thinVertStripe", "fdiag" => "thinReverseDiagStripe", "bdiag" => "thinDiagStripe", "cross" => "thinHorzCross", "dcross" => "thinDiagCross",
        "dkhoriz" or "dkhor" => "horzStripe", "dkvert" => "vertStripe", "dkfdiag" => "reverseDiagStripe", "dkbdiag" => "diagStripe", "dkcross" => "horzCross", "dkdcross" => "diagCross", _ => null,
    };

    private static readonly int[] Percents = [5, 10, 12, 15, 20, 25, 30, 35, 37, 40, 45, 50, 55, 60, 62, 65, 70, 75, 80, 85, 87, 90, 95];

    public string ShadeXml(RtfShade s)
    {
        string pattern;
        if (s.Pattern is not null) pattern = s.Pattern;
        else if (s.Percent <= 0) pattern = "clear";
        else if (s.Percent >= 9900) pattern = "solid";
        else pattern = "pct" + Percents.MinBy(p => Math.Abs(p * 100 - s.Percent));
        return $"<w:shd w:val=\"{pattern}\" w:color=\"{Rgb(s.Front) ?? "auto"}\" w:fill=\"{Rgb(s.Back) ?? "auto"}\"/>";
    }

    /// <summary>Attributes of a revision.</summary>
    public string Change(int id, int author, int date) =>
        $"w:id=\"{id}\" w:author=\"{DocLook.Attr(author > 0 && author <= Authors.Count && Authors[author - 1].Length > 0 ? Authors[author - 1] : "Unknown")}\"{(DocStory.Date(date) is { Length: > 0 } d ? $" w:date=\"{d}\"" : "")}";
}
