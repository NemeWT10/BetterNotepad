using System.Globalization;
using System.Text;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Office.Legacy.Excel;

/// <summary>Fonts, number formats, cell formats and named styles of an .xls, and the styles part made of them.</summary>
internal sealed class XlsStyles(XlsBook book)
{
    private const int NoStyle = 0xFFF;

    private static readonly uint[] StandardPalette =
    [
        0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF, 0x800000, 0x008000, 0x000080, 0x808000, 0x800080, 0x008080, 0xC0C0C0, 0x808080,
        0x9999FF, 0x993366, 0xFFFFCC, 0xCCFFFF, 0x660066, 0xFF8080, 0x0066CC, 0xCCCCFF, 0x000080, 0xFF00FF, 0xFFFF00, 0x00FFFF, 0x800080, 0x800000, 0x008080, 0x0000FF,
        0x00CCFF, 0xCCFFFF, 0xCCFFCC, 0xFFFF99, 0x99CCFF, 0xFF99CC, 0xCC99FF, 0xFFCC99, 0x3366FF, 0x33CCCC, 0x99CC00, 0xFFCC00, 0xFF9900, 0xFF6600, 0x666699, 0x969696,
        0x003366, 0x339966, 0x003300, 0x333300, 0x993300, 0x993366, 0x333399, 0x333333,
    ];

    /// <summary>The theme of Excel 2007, which files name by number only: lt1, dk1, lt2, dk2, the accents, the links.</summary>
    private static readonly uint[] StandardTheme = [0xFFFFFF, 0x000000, 0xEEECE1, 0x1F497D, 0x4F81BD, 0xC0504D, 0x9BBB59, 0x8064A2, 0x4BACC6, 0xF79646, 0x0000FF, 0x800080];

    private static readonly string[] Horizontal = ["", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"];
    private static readonly string[] Vertical = ["top", "center", "", "justify", "distributed"];
    private static readonly string[] Lines =
        ["", "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot"];
    private static readonly string[] Patterns =
    [
        "none", "solid", "mediumGray", "darkGray", "lightGray", "darkHorizontal", "darkVertical", "darkDown", "darkUp", "darkGrid", "darkTrellis", "lightHorizontal", "lightVertical",
        "lightDown", "lightUp", "lightGrid", "lightTrellis", "gray125", "gray0625",
    ];
    private static readonly string[] BuiltInStyles =
    [
        "Normal", "RowLevel_", "ColLevel_", "Comma", "Currency", "Percent", "Comma [0]", "Currency [0]", "Hyperlink", "Followed Hyperlink", "Note", "Warning Text", "", "", "", "Title",
        "Heading 1", "Heading 2", "Heading 3", "Heading 4", "Input", "Output", "Calculation", "Check Cell", "Linked Cell", "Total", "Good", "Bad", "Neutral", "Accent1", "20% - Accent1",
        "40% - Accent1", "60% - Accent1", "Accent2", "20% - Accent2", "40% - Accent2", "60% - Accent2", "Accent3", "20% - Accent3", "40% - Accent3", "60% - Accent3", "Accent4",
        "20% - Accent4", "40% - Accent4", "60% - Accent4", "Accent5", "20% - Accent5", "40% - Accent5", "60% - Accent5", "Accent6", "20% - Accent6", "40% - Accent6", "60% - Accent6",
        "Explanatory Text",
    ];

    private sealed record Font(int Height, int Flags, int Color, int Weight, int Script, int Underline, int Family, int Charset, string Name);

    private sealed record CellFormat(int Font, int NumberFormat, bool IsStyle, int Parent, bool Locked, bool Hidden, int Align, int Rotation, int Indent, int Used, uint Border1, uint Border2, int Fill);

    /// <summary>What newer versions add to a cell format: full colors by the kind of place, the font's scheme, a deeper indent.</summary>
    private sealed class Extra
    {
        public readonly Dictionary<int, string?> Colors = [];
        public int Scheme = -1, Indent = -1;
        public string? Gradient;
    }

    private sealed record Style(int Format, int BuiltIn, int Level, string Name);

    private readonly List<Font> _fonts = [];
    private readonly SortedDictionary<int, string> _numberFormats = [];
    private readonly List<CellFormat> _formats = [];
    private readonly Dictionary<int, Extra> _extras = [];
    private readonly List<Style> _styles = [];
    private readonly uint[] _palette = (uint[])StandardPalette.Clone();

    private readonly Parts _outFonts = new(), _outFills = new(), _outBorders = new(), _outDiffs = new();
    private readonly List<string> _outStyleFormats = [], _outCellFormats = [];
    private int[] _index = [];

    public void Read(BiffRecord record, BiffReader r)
    {
        switch (record.Type)
        {
            case Biff.Font:
                int height = r.U16(), flags = r.U16(), color = r.U16(), weight = r.U16(), script = r.U16(), underline = r.U8(), family = r.U8(), charset = r.U8();
                r.Skip(1);
                _fonts.Add(new Font(height, flags, color, weight, script, underline, family, charset, r.ShortText()));
                break;
            case Biff.Format:
                var id = r.U16();
                _numberFormats[id] = r.LongText();
                break;
            case Biff.Xf:
                int font = r.U16(), format = r.U16(), bits = r.U16();
                _formats.Add(new CellFormat(font, format, (bits & 4) != 0, bits >> 4, (bits & 1) != 0, (bits & 2) != 0, r.U8(), r.U8(), r.U8(), r.U8(), r.U32(), r.U32(), r.U16()));
                break;
            case Biff.XfExt: ReadExtra(r); break;
            case Biff.Style:
                var xf = r.U16();
                if ((xf & 0x8000) != 0) _styles.Add(new Style(xf & 0xFFF, r.U8(), r.U8(), ""));
                else _styles.Add(new Style(xf & 0xFFF, -1, 0, r.LongText()));
                break;
            case Biff.StyleExt when _styles.Count > 0:
                r.Skip(12);
                var kind = r.U8();
                r.Skip(1);
                int number = r.U8(), level = r.U8();
                // styles added in 2007 are listed as the user's own, with their number here
                if ((kind & 1) != 0 && number < BuiltInStyles.Length) _styles[^1] = _styles[^1] with { BuiltIn = number, Level = level };
                break;
            case Biff.Palette:
                for (int n = r.U16(), i = 0; i < n && i < _palette.Length; i++)
                {
                    uint red = (uint)r.U8(), green = (uint)r.U8(), blue = (uint)r.U8();
                    r.Skip(1);
                    _palette[i] = red << 16 | green << 8 | blue;
                }
                break;
        }
    }

    private void ReadExtra(BiffReader r)
    {
        r.Skip(14);
        var format = r.U16();
        r.Skip(2);
        _extras[format] = ReadExtra(r, r.U16());
    }

    private Extra ReadExtra(BiffReader r, int count)
    {
        var extra = new Extra();
        for (; count > 0 && !r.AtEnd; count--)
        {
            int kind = r.U16(), size = r.U16() - 4;
            if (size < 0) break;
            var body = r.Bytes(size);
            var b = new BiffReader(body, new BiffRecord(0, 0, size), single: true);
            switch (kind)
            {
                case 4 or 5 or 7 or 8 or 9 or 10 or 11 or 13 when size >= 8: extra.Colors[kind] = FullColor(b); break;
                case 6 when size >= 48: extra.Gradient = Gradient(b); break;
                case 14 when size >= 1: extra.Scheme = b.U8(); break;
                case 15 when size >= 2: extra.Indent = b.U16(); break;
            }
        }
        return extra;
    }

    private string? FullColor(BiffReader b)
    {
        int kind = b.U16(), tint = b.I16();
        return Color(kind, b.U32(), tint / 32767.0);
    }

    /// <summary>A color of the newer kind as attributes; null when it says nothing.</summary>
    public string? Color(int kind, uint value, double tint) => kind switch
    {
        0 => "auto=\"1\"",
        1 => Indexed((int)value),
        2 => Rgb((value & 0xFF) << 16 | (value & 0xFF00) | (value >> 16 & 0xFF), tint),
        3 when value < StandardTheme.Length => book.ThemeXml is not null ? $"theme=\"{value}\"" + (tint == 0 ? "" : $" tint=\"{tint.ToString("R", CultureInfo.InvariantCulture)}\"")
            : Rgb(book.Theme?.ExcelColor((int)value) is { } c ? c.Value & 0xFFFFFF : StandardTheme[value], tint),
        _ => null,
    };

    private static string Rgb(uint rgb, double tint = 0)
    {
        if (tint != 0) rgb = ColorMath.ExcelTint(new Rgba(rgb | 0xFF000000), tint).Value & 0xFFFFFF;
        return $"rgb=\"FF{rgb:X6}\"";
    }

    /// <summary>A color of the palette as attributes.</summary>
    public string? Indexed(int index) => PaletteColor(index) is { } rgb ? Rgb(rgb) : index is 64 or 65 ? $"indexed=\"{index}\"" : index is 0x7FFF or 81 ? "auto=\"1\"" : null;

    public uint? PaletteColor(int index) => index is >= 0 and < 8 ? StandardPalette[index] : index is >= 8 and < 64 ? _palette[index - 8] : null;

    private string Gradient(BiffReader b)
    {
        var type = b.I32();
        double degree = b.F64(), left = b.F64(), right = b.F64(), top = b.F64(), bottom = b.F64();
        var sb = new StringBuilder(type == 0 ? $"<gradientFill degree=\"{XlsXml.Number(degree)}\">"
            : $"<gradientFill type=\"path\" left=\"{XlsXml.Number(left)}\" right=\"{XlsXml.Number(right)}\" top=\"{XlsXml.Number(top)}\" bottom=\"{XlsXml.Number(bottom)}\">");
        for (var n = b.U32(); n > 0 && b.Left >= 22; n--)
        {
            var kind = b.U16();
            var value = b.U32();
            var at = b.F64();
            sb.Append($"<stop position=\"{XlsXml.Number(at)}\"><color {Color(kind, value, b.F64()) ?? "auto=\"1\""}/></stop>");
        }
        return sb.Append("</gradientFill>").ToString();
    }

    // ───────────── writing ─────────────

    /// <summary>The number a cell format has in the new file.</summary>
    public int Format(int old) => old < _index.Length ? Math.Max(0, _index[old]) : 0;

    public int AddDiff(string xml) => _outDiffs.Add(xml);

    /// <summary>The run properties of a piece of rich text.</summary>
    public string RunFont(int number) => FontAt(number) is { } f ? FontXml(f, "rFont", null, -1) : "";

    public (string Name, double Size, bool Bold, bool Italic, bool Underline, uint? Color)? DrawingFont(int number) =>
        FontAt(number) is { } f ? (f.Name, f.Height / 20.0, f.Weight >= 600, (f.Flags & 2) != 0, f.Underline != 0, PaletteColor(f.Color)) : null;

    /// <summary>Font number 4 does not exist: files count 0 to 3 and then 5.</summary>
    private Font? FontAt(int number)
    {
        if (number > 4) number--;
        return number < _fonts.Count ? _fonts[number] : _fonts.FirstOrDefault();
    }

    /// <summary>All records are read: decides the new numbers.</summary>
    public void Finish()
    {
        _index = new int[_formats.Count];
        _outFonts.Add(FontXml(FontAt(0) ?? new Font(200, 0, 0x7FFF, 400, 0, 0, 2, 0, "Arial"), "name", _extras.GetValueOrDefault(0)?.Colors.GetValueOrDefault(13), _extras.GetValueOrDefault(0)?.Scheme ?? -1));
        _outFills.Add("<fill><patternFill patternType=\"none\"/></fill>");
        _outFills.Add("<fill><patternFill patternType=\"gray125\"/></fill>");
        _outBorders.Add("<border><left/><right/><top/><bottom/><diagonal/></border>");
        var styleIndex = new Dictionary<int, int>();
        for (var i = 0; i < _formats.Count; i++)
        {
            if (!_formats[i].IsStyle) continue;
            // styles of the levels of outlines, which nobody sees, use formats 1 to 14
            if (i != 0 && !_styles.Exists(s => s.Format == i)) continue;
            styleIndex[i] = _outStyleFormats.Count;
            _outStyleFormats.Add(FormatXml(i, null));
        }
        if (_outStyleFormats.Count == 0) _outStyleFormats.Add("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>");
        var known = new Dictionary<string, int>(StringComparer.Ordinal);
        // number 15 is the format of cells without one: it has to come first
        foreach (var i in Enumerable.Range(0, _formats.Count).OrderBy(i => i == 15 ? -1 : i))
        {
            if (_formats[i].IsStyle) continue;
            var xml = FormatXml(i, _formats[i].Parent == NoStyle ? 0 : styleIndex.GetValueOrDefault(_formats[i].Parent));
            if (!known.TryGetValue(xml, out _index[i]))
            {
                known[xml] = _index[i] = _outCellFormats.Count;
                _outCellFormats.Add(xml);
            }
        }
        if (_outCellFormats.Count == 0) _outCellFormats.Add("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>");
        StyleIndex = styleIndex;
    }

    private Dictionary<int, int> StyleIndex { get; set; } = [];

    private string FormatXml(int number, int? style)
    {
        var f = _formats[number];
        var extra = _extras.GetValueOrDefault(number);
        var font = _outFonts.Add(FontXml(FontAt(f.Font) ?? _fonts[0], "name", extra?.Colors.GetValueOrDefault(13), extra?.Scheme ?? -1));
        var fill = _outFills.Add(FillXml(f, extra));
        var border = _outBorders.Add(BorderXml(f, extra));
        var sb = new StringBuilder($"<xf numFmtId=\"{f.NumberFormat}\" fontId=\"{font}\" fillId=\"{fill}\" borderId=\"{border}\"");
        if (style is { } s) sb.Append($" xfId=\"{s}\"");
        if ((f.Fill & 0x4000) != 0) sb.Append(" pivotButton=\"1\"");
        // the same bits say "differs" in a cell format and "does not count" in a style
        string[] uses = ["applyNumberFormat", "applyFont", "applyAlignment", "applyBorder", "applyFill", "applyProtection"];
        for (var i = 0; i < uses.Length; i++)
            if ((f.Used >> (i + 2) & 1) != 0) sb.Append(' ').Append(uses[i]).Append(style is null ? "=\"0\"" : "=\"1\"");
        var align = AlignmentXml(f, extra);
        var protect = f.Locked && !f.Hidden ? "" : $"<protection{(f.Locked ? "" : " locked=\"0\"")}{(f.Hidden ? " hidden=\"1\"" : "")}/>";
        return align.Length + protect.Length == 0 ? sb.Append("/>").ToString() : sb.Append('>').Append(align).Append(protect).Append("</xf>").ToString();
    }

    private static string AlignmentXml(CellFormat f, Extra? extra)
    {
        var sb = new StringBuilder();
        var h = Horizontal[f.Align & 7];
        if (h.Length > 0) sb.Append($" horizontal=\"{h}\"");
        var v = Vertical.ElementAtOrDefault(f.Align >> 4 & 7) ?? "";
        if (v.Length > 0) sb.Append($" vertical=\"{v}\"");
        if (f.Rotation is > 0 and <= 180 or 255) sb.Append($" textRotation=\"{f.Rotation}\"");
        if ((f.Align & 8) != 0) sb.Append(" wrapText=\"1\"");
        var indent = extra is { Indent: >= 0 } ? extra.Indent : f.Indent & 15;
        if (indent > 0) sb.Append($" indent=\"{Math.Min(indent, 250)}\"");
        if ((f.Align & 0x80) != 0) sb.Append(" justifyLastLine=\"1\"");
        if ((f.Indent & 0x10) != 0) sb.Append(" shrinkToFit=\"1\"");
        if (f.Indent >> 6 is 1 or 2) sb.Append($" readingOrder=\"{f.Indent >> 6}\"");
        return sb.Length == 0 ? "" : $"<alignment{sb}/>";
    }

    private string FontXml(Font f, string nameElement, string? color, int scheme)
    {
        var sb = new StringBuilder();
        if (nameElement == "rFont") sb.Append($"<rFont val=\"{XlsXml.Attr(f.Name)}\"/><charset val=\"{f.Charset}\"/><family val=\"{f.Family}\"/>");
        if (f.Weight >= 600) sb.Append("<b/>");
        if ((f.Flags & 2) != 0) sb.Append("<i/>");
        if ((f.Flags & 8) != 0) sb.Append("<strike/>");
        if ((f.Flags & 0x10) != 0) sb.Append("<outline/>");
        if ((f.Flags & 0x20) != 0) sb.Append("<shadow/>");
        var underline = f.Underline switch { 1 => "<u/>", 2 => "<u val=\"double\"/>", 0x21 => "<u val=\"singleAccounting\"/>", 0x22 => "<u val=\"doubleAccounting\"/>", _ => "" };
        var script = f.Script switch { 1 => "<vertAlign val=\"superscript\"/>", 2 => "<vertAlign val=\"subscript\"/>", _ => "" };
        color ??= Indexed(f.Color);
        var colorXml = color is null or "auto=\"1\"" ? "" : $"<color {color}/>";
        if (nameElement == "rFont") return sb.Append(colorXml).Append($"<sz val=\"{XlsXml.Double(f.Height / 20.0)}\"/>").Append(underline).Append(script).ToString();
        sb.Append(underline).Append(script).Append($"<sz val=\"{XlsXml.Double(f.Height / 20.0)}\"/>").Append(colorXml).Append($"<name val=\"{XlsXml.Attr(f.Name)}\"/>");
        if (f.Family is > 0 and <= 5) sb.Append($"<family val=\"{f.Family}\"/>");
        if (f.Charset != 0) sb.Append($"<charset val=\"{f.Charset}\"/>");
        if (scheme is 1 or 2 && book.ThemeXml is not null) sb.Append(scheme == 1 ? "<scheme val=\"major\"/>" : "<scheme val=\"minor\"/>");
        return $"<font>{sb}</font>";
    }

    private string FillXml(CellFormat f, Extra? extra)
    {
        if (extra?.Gradient is { } gradient) return $"<fill>{gradient}</fill>";
        var pattern = (int)(f.Border2 >> 26);
        var fore = extra?.Colors.GetValueOrDefault(4) ?? Indexed(f.Fill & 0x7F);
        var back = extra?.Colors.GetValueOrDefault(5) ?? Indexed(f.Fill >> 7 & 0x7F);
        return $"<fill>{PatternXml(pattern, fore, back)}</fill>";
    }

    private static string PatternXml(int pattern, string? fore, string? back)
    {
        var name = Patterns.ElementAtOrDefault(pattern) ?? "none";
        if (pattern == 0) return "<patternFill patternType=\"none\"/>";
        var colors = (fore is null ? "" : $"<fgColor {fore}/>") + (back is null ? "" : $"<bgColor {back}/>");
        return $"<patternFill patternType=\"{name}\">{colors}</patternFill>";
    }

    private string BorderXml(CellFormat f, Extra? extra)
    {
        string Color(int place, uint index) => extra?.Colors.GetValueOrDefault(place) ?? Indexed((int)index & 0x7F) ?? "auto=\"1\"";
        var diagonal = f.Border1 >> 30;
        return "<border" + ((diagonal & 2) != 0 ? " diagonalUp=\"1\"" : "") + ((diagonal & 1) != 0 ? " diagonalDown=\"1\"" : "") + ">"
            + LineXml("left", f.Border1, Color(9, f.Border1 >> 16)) + LineXml("right", f.Border1 >> 4, Color(10, f.Border1 >> 23))
            + LineXml("top", f.Border1 >> 8, Color(7, f.Border2)) + LineXml("bottom", f.Border1 >> 12, Color(8, f.Border2 >> 7))
            + LineXml("diagonal", diagonal != 0 ? f.Border2 >> 21 : 0, Color(11, f.Border2 >> 14)) + "</border>";
    }

    private static string LineXml(string side, uint style, string color) =>
        Lines.ElementAtOrDefault((int)(style & 15)) is { Length: > 0 } name ? $"<{side} style=\"{name}\"><color {color}/></{side}>" : $"<{side}/>";

    // ───────────── formats of conditions ─────────────

    /// <summary>The format a condition gives (DXFN), as a number in the list of the new file; null when it changes nothing.</summary>
    /// <param name="total">Its size where newer records tell it: full colors may follow the old ones. -1 = just the old kind.</param>
    public int? ReadDiff(BiffReader r, int total = -1)
    {
        var before = r.Left;
        var not = r.U32();
        var flags = r.U16();
        string font = "", number = "", fill = "", border = "", align = "", protect = "";
        string? textColor = null;
        bool Set(int bit) => (not >> bit & 1) == 0;
        if ((not >> 25 & 1) != 0)
        {
            if ((flags & 1) != 0)
            {
                r.Skip(2);
                var code = r.LongText();
                number = $"<numFmt numFmtId=\"{NumberFormatId(code)}\" formatCode=\"{XlsXml.Attr(code)}\"/>";
            }
            else
            {
                r.Skip(1);
                var id = r.U8();
                if (_numberFormats.TryGetValue(id, out var code)) number = $"<numFmt numFmtId=\"{id}\" formatCode=\"{XlsXml.Attr(code)}\"/>";
                else number = $"<numFmt numFmtId=\"{id}\" formatCode=\"{BuiltInFormat(id)}\"/>";
            }
        }
        if ((not >> 26 & 1) != 0)
        {
            r.Skip(64);
            uint height = r.U32(), look = r.U32();
            int weight = r.U16(), script = r.U16(), underline = r.U8();
            r.Skip(3);
            var color = r.I32();
            r.Skip(4);
            uint lookNot = r.U32(), scriptNot = r.U32(), underlineNot = r.U32(), weightNot = r.U32();
            r.Skip(14);
            if (weightNot == 0 && weight != 0xFFFF) font += weight >= 600 ? "<b/>" : "<b val=\"0\"/>";
            if ((lookNot & 2) == 0) font += (look & 2) != 0 ? "<i/>" : "<i val=\"0\"/>";
            if ((lookNot & 0x80) == 0) font += (look & 0x80) != 0 ? "<strike/>" : "<strike val=\"0\"/>";
            if (underlineNot == 0) font += underline switch { 1 => "<u/>", 2 => "<u val=\"double\"/>", 0x21 => "<u val=\"singleAccounting\"/>", 0x22 => "<u val=\"doubleAccounting\"/>", _ => "<u val=\"none\"/>" };
            if (scriptNot == 0 && script is 1 or 2) font += script == 1 ? "<vertAlign val=\"superscript\"/>" : "<vertAlign val=\"subscript\"/>";
            if (height is > 0 and < 8192) font += $"<sz val=\"{XlsXml.Double(height / 20.0)}\"/>";
            if (color >= 0) textColor = Indexed(color);
        }
        if ((not >> 27 & 1) != 0) r.Skip(8);
        uint b1 = 0, b2 = 0;
        var hasBorder = (not >> 28 & 1) != 0;
        if (hasBorder) (b1, b2) = (r.U32(), r.U32());
        int pattern = 0, colors = 0;
        var hasFill = (not >> 29 & 1) != 0;
        if (hasFill) (pattern, colors) = (r.U16() >> 10, r.U16());
        if ((not >> 30 & 1) != 0)
        {
            var bits = r.U16();
            protect = $"<protection locked=\"{bits & 1}\" hidden=\"{bits >> 1 & 1}\"/>";
        }
        Extra? extra = null;
        if (total >= 0)
        {
            var rest = total - (before - r.Left);
            if (rest >= 8)
            {
                var left = r.Left;
                r.Skip(6);
                extra = ReadExtra(r, r.U16());
                rest -= left - r.Left;
            }
            if (rest > 0) r.Skip(rest);
        }
        textColor = extra?.Colors.GetValueOrDefault(13) ?? textColor;
        if (hasBorder)
        {
            string Line(string side, int bit, uint style, uint color, int place) =>
                !Set(bit) ? "" : LineXml(side, style, extra?.Colors.GetValueOrDefault(place) ?? Indexed((int)color & 0x7F) ?? "auto=\"1\"");
            border = "<border>" + Line("left", 10, b1, b1 >> 16, 9) + Line("right", 11, b1 >> 4, b1 >> 23, 10) + Line("top", 12, b1 >> 8, b2, 7) + Line("bottom", 13, b1 >> 12, b2 >> 7, 8) + "</border>";
        }
        if (hasFill)
        {
            // the same twist as in the new format: a solid fill has its color in the place of the background
            var fore = extra?.Colors.GetValueOrDefault(4) ?? (Set(17) ? Indexed(colors & 0x7F) : null);
            var back = extra?.Colors.GetValueOrDefault(5) ?? (Set(18) ? Indexed(colors >> 7 & 0x7F) : null);
            var type = Set(16) ? $" patternType=\"{Patterns.ElementAtOrDefault(pattern) ?? "solid"}\"" : "";
            fill = $"<fill><patternFill{type}>{(fore is null ? "" : $"<fgColor {fore}/>")}{(back is null ? "" : $"<bgColor {back}/>")}</patternFill></fill>";
        }
        if (textColor is not null) font += textColor == "auto=\"1\"" ? "" : $"<color {textColor}/>";
        if (font.Length > 0) font = $"<font>{font}</font>";
        var xml = font + number + fill + align + border + protect;
        return xml.Length == 0 ? null : AddDiff($"<dxf>{xml}</dxf>");
    }

    private int NumberFormatId(string code)
    {
        foreach (var (id, known) in _numberFormats)
            if (known == code) return id;
        var next = Math.Max(164, _numberFormats.Count == 0 ? 164 : _numberFormats.Keys.Max() + 1);
        _numberFormats[next] = code;
        return next;
    }

    /// <summary>The code of a number format; null for the general one.</summary>
    public string? NumberFormatCode(int id) => id == 0 ? null : _numberFormats.GetValueOrDefault(id) ?? BuiltInFormat(id);

    private static string BuiltInFormat(int id) => id switch
    {
        1 => "0", 2 => "0.00", 3 => "#,##0", 4 => "#,##0.00", 9 => "0%", 10 => "0.00%", 11 => "0.00E+00", 12 => "# ?/?", 13 => "# ??/??", 14 => "m/d/yyyy", 15 => "d-mmm-yy", 16 => "d-mmm",
        17 => "mmm-yy", 18 => "h:mm AM/PM", 19 => "h:mm:ss AM/PM", 20 => "h:mm", 21 => "h:mm:ss", 22 => "m/d/yyyy h:mm", 45 => "mm:ss", 46 => "[h]:mm:ss", 47 => "mm:ss.0", 49 => "@", _ => "General",
    };

    public string ToXml()
    {
        var sb = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
        if (_numberFormats.Count > 0)
        {
            sb.Append($"<numFmts count=\"{_numberFormats.Count}\">");
            foreach (var (id, code) in _numberFormats) sb.Append($"<numFmt numFmtId=\"{id}\" formatCode=\"{XlsXml.Attr(code)}\"/>");
            sb.Append("</numFmts>");
        }
        List(sb, "fonts", _outFonts.Items);
        List(sb, "fills", _outFills.Items);
        List(sb, "borders", _outBorders.Items);
        List(sb, "cellStyleXfs", _outStyleFormats);
        List(sb, "cellXfs", _outCellFormats);
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var styles = new List<string>();
        foreach (var s in _styles)
        {
            if (!StyleIndex.TryGetValue(s.Format, out var xf)) continue;
            var name = s.BuiltIn >= 0 ? BuiltInStyles.ElementAtOrDefault(s.BuiltIn) ?? "" : s.Name;
            if (s.BuiltIn is 1 or 2) name += s.Level + 1;
            if (name.Length == 0 || !names.Add(name)) continue;
            styles.Add($"<cellStyle name=\"{XlsXml.Attr(name)}\" xfId=\"{xf}\"" + (s.BuiltIn >= 0 ? $" builtinId=\"{s.BuiltIn}\"" : "") + (s.BuiltIn is 1 or 2 ? $" iLevel=\"{s.Level}\"" : "") + "/>");
        }
        if (names.Add("Normal")) styles.Add("<cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/>");
        List(sb, "cellStyles", styles);
        List(sb, "dxfs", _outDiffs.Items);
        if (!_palette.AsSpan().SequenceEqual(StandardPalette))
        {
            // the user's palette stays the one offered for choosing colors
            sb.Append("<colors><indexedColors>");
            foreach (var c in StandardPalette.AsSpan(0, 8)) sb.Append($"<rgbColor rgb=\"00{c:X6}\"/>");
            foreach (var c in _palette) sb.Append($"<rgbColor rgb=\"00{c:X6}\"/>");
            sb.Append("</indexedColors></colors>");
        }
        return sb.Append("</styleSheet>").ToString();
    }

    private static void List(StringBuilder sb, string name, IReadOnlyList<string> items)
    {
        sb.Append($"<{name} count=\"{items.Count}\">");
        foreach (var i in items) sb.Append(i);
        sb.Append($"</{name}>");
    }

    /// <summary>A list in which equal pieces share a number.</summary>
    private sealed class Parts
    {
        private readonly Dictionary<string, int> _known = new(StringComparer.Ordinal);

        public List<string> Items { get; } = [];

        public int Add(string xml)
        {
            if (_known.TryGetValue(xml, out var at)) return at;
            Items.Add(xml);
            return _known[xml] = Items.Count - 1;
        }
    }
}
