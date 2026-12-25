using System.Globalization;
using System.Text;
using BetterNotepad.Office.Legacy.Excel;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.ExcelBinary;

/// <summary>The styles part of an .xlsb, record by record: the numbers everything else uses stay the same.</summary>
internal sealed class XlsbStyles
{
    private static readonly string[] Horizontal = ["", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"];
    private static readonly string[] Vertical = ["top", "center", "", "justify", "distributed"];
    private static readonly string[] Lines =
        ["", "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot"];
    private static readonly string[] Patterns =
    [
        "none", "solid", "mediumGray", "darkGray", "lightGray", "darkHorizontal", "darkVertical", "darkDown", "darkUp", "darkGrid", "darkTrellis", "lightHorizontal", "lightVertical",
        "lightDown", "lightUp", "lightGrid", "lightTrellis", "gray125", "gray0625",
    ];
    private static readonly string[] TableElements =
    [
        "wholeTable", "headerRow", "totalRow", "firstColumn", "lastColumn", "firstRowStripe", "secondRowStripe", "firstColumnStripe", "secondColumnStripe", "firstHeaderCell", "lastHeaderCell",
        "firstTotalCell", "lastTotalCell", "firstSubtotalColumn", "secondSubtotalColumn", "thirdSubtotalColumn", "firstSubtotalRow", "secondSubtotalRow", "thirdSubtotalRow", "blankRow",
        "firstColumnSubheading", "secondColumnSubheading", "thirdColumnSubheading", "firstRowSubheading", "secondRowSubheading", "thirdRowSubheading", "pageFieldLabels", "pageFieldValues",
    ];

    /// <summary>The fonts as the runs of a rich text want them.</summary>
    private readonly List<string> _runs = [];

    public string Xml { get; }

    /// <param name="data">Null: the file has no styles, which only other programs leave out.</param>
    public XlsbStyles(byte[]? data)
    {
        List<string> formats = [], fonts = [], fills = [], borders = [], styleFormats = [], cellFormats = [], styles = [], diffs = [], tableStyles = [], palette = [], recent = [];
        string tableDefaults = "", tableStyle = "", more = "";
        var elements = new List<string>();
        var formatIds = new HashSet<int>();
        var inStyleFormats = false;
        var r = new BrtReader(data ?? []);
        while (r.Next())
        {
            switch (r.Type)
            {
                case Brt.Fmt:
                    var id = r.U16();
                    if (formatIds.Add(id)) formats.Add($"<numFmt numFmtId=\"{id}\" formatCode=\"{XlsXml.Attr(r.Text())}\"/>");
                    break;
                case Brt.Font:
                    var font = Font(r);
                    fonts.Add($"<font>{font.Xml}</font>");
                    _runs.Add(font.Run);
                    break;
                case Brt.Fill: fills.Add(Fill(r)); break;
                case Brt.Border: borders.Add(Border(r)); break;
                case Brt.BeginCellStyleXfs: inStyleFormats = true; break;
                case Brt.EndCellStyleXfs: inStyleFormats = false; break;
                case Brt.Xf: (inStyleFormats ? styleFormats : cellFormats).Add(Format(r, inStyleFormats)); break;
                case Brt.Style: styles.Add(Style(r)); break;
                case Brt.Dxf: diffs.Add($"<dxf>{Diff(r)}</dxf>"); break;
                case Brt.BeginTableStyles:
                    r.Skip(4);
                    string? table = r.TextOrNull(), pivot = r.TextOrNull();
                    tableDefaults = (table is null ? "" : $" defaultTableStyle=\"{XlsXml.Attr(table)}\"") + (pivot is null ? "" : $" defaultPivotStyle=\"{XlsXml.Attr(pivot)}\"");
                    break;
                case Brt.BeginTableStyle:
                    var kind = r.U16();
                    r.Skip(4);
                    tableStyle = $"<tableStyle name=\"{XlsXml.Attr(r.Text())}\"{((kind & 2) == 0 ? " pivot=\"0\"" : "")}{((kind & 4) == 0 ? " table=\"0\"" : "")}";
                    elements.Clear();
                    break;
                case Brt.TableStyleElement:
                    int element = r.I32(), size = r.I32(), diff = r.I32();
                    if ((uint)element < (uint)TableElements.Length) elements.Add($"<tableStyleElement type=\"{TableElements[element]}\"{(size > 1 && element is >= 5 and <= 8 ? $" size=\"{Math.Min(size, 9)}\"" : "")}{(diff >= 0 ? $" dxfId=\"{diff}\"" : "")}/>");
                    break;
                case Brt.EndTableStyle when tableStyle.Length > 0:
                    tableStyles.Add($"{tableStyle} count=\"{elements.Count}\">{string.Concat(elements)}</tableStyle>");
                    tableStyle = "";
                    break;
                case Brt.IndexedColor:
                    int red = r.U8(), green = r.U8(), blue = r.U8();
                    palette.Add($"<rgbColor rgb=\"00{red:X2}{green:X2}{blue:X2}\"/>");
                    break;
                case Brt.MruColor: recent.Add($"<color {Color(r) ?? "auto=\"1\""}/>"); break;
                case Brt.BeginSlicerStyles:
                    r.Skip(4);
                    more += $"<ext uri=\"{{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}}\" xmlns:x14=\"{XlsbSheet.Ns14}\"><x14:slicerStyles defaultSlicerStyle=\"{XlsXml.Attr(r.Text())}\"/></ext>";
                    break;
                case Brt.BeginTimelineStyles:
                    r.Skip(4);
                    more += $"<ext uri=\"{{9260A510-F301-46a8-8635-F512D64BE5F5}}\" xmlns:x15=\"{XlsbSheet.Ns15}\"><x15:timelineStyles defaultTimelineStyle=\"{XlsXml.Attr(r.Text())}\"/></ext>";
                    break;
            }
        }
        if (fonts.Count == 0) fonts.Add("<font><sz val=\"11\"/><name val=\"Calibri\"/><family val=\"2\"/></font>");
        if (fills.Count == 0) fills.AddRange(["<fill><patternFill patternType=\"none\"/></fill>", "<fill><patternFill patternType=\"gray125\"/></fill>"]);
        if (borders.Count == 0) borders.Add("<border><left/><right/><top/><bottom/><diagonal/></border>");
        if (styleFormats.Count == 0) styleFormats.Add("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>");
        if (cellFormats.Count == 0) cellFormats.Add("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>");
        if (styles.Count == 0) styles.Add("<cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/>");
        var sb = new StringBuilder(Utf8Xml.Head + "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
        if (formats.Count > 0) List(sb, "numFmts", formats);
        List(sb, "fonts", fonts);
        List(sb, "fills", fills);
        List(sb, "borders", borders);
        List(sb, "cellStyleXfs", styleFormats);
        List(sb, "cellXfs", cellFormats);
        List(sb, "cellStyles", styles);
        List(sb, "dxfs", diffs);
        sb.Append($"<tableStyles count=\"{tableStyles.Count}\"{tableDefaults}>").AppendJoin("", tableStyles).Append("</tableStyles>");
        if (palette.Count + recent.Count > 0)
            sb.Append("<colors>").Append(palette.Count > 0 ? $"<indexedColors>{string.Concat(palette)}</indexedColors>" : "").Append(recent.Count > 0 ? $"<mruColors>{string.Concat(recent)}</mruColors>" : "").Append("</colors>");
        if (more.Length > 0) sb.Append("<extLst>").Append(more).Append("</extLst>");
        Xml = sb.Append("</styleSheet>").ToString();
    }

    private static void List(StringBuilder sb, string name, List<string> items) => sb.Append($"<{name} count=\"{items.Count}\">").AppendJoin("", items).Append($"</{name}>");

    /// <summary>The run properties of a piece of rich text.</summary>
    public string RunFont(int font) => (uint)font < (uint)_runs.Count ? _runs[font] : "";

    /// <summary>A color as attributes (8 bytes); null where the record has no color.</summary>
    public static string? Color(BrtReader r)
    {
        int kind = r.U8() >> 1, index = r.U8(), tint = r.I16(), red = r.U8(), green = r.U8(), blue = r.U8(), alpha = r.U8();
        var change = tint == 0 ? "" : $" tint=\"{(tint / 32767.0).ToString("R", CultureInfo.InvariantCulture)}\"";
        return kind switch
        {
            0 => "auto=\"1\"",
            1 => $"indexed=\"{index}\"{change}",
            2 => $"rgb=\"{alpha:X2}{red:X2}{green:X2}{blue:X2}\"{change}",
            3 => $"theme=\"{index}\"{change}",
            _ => null,
        };
    }

    private static string Underline(int kind) => kind switch { 1 => "<u/>", 2 => "<u val=\"double\"/>", 0x21 => "<u val=\"singleAccounting\"/>", 0x22 => "<u val=\"doubleAccounting\"/>", _ => "" };

    private static string Script(int kind) => kind switch { 1 => "<vertAlign val=\"superscript\"/>", 2 => "<vertAlign val=\"subscript\"/>", _ => "" };

    private static (string Xml, string Run) Font(BrtReader r)
    {
        int height = r.U16(), flags = r.U16(), weight = r.U16(), script = r.U16(), underline = r.U8(), family = r.U8(), charset = r.U8();
        r.Skip(1);
        var color = Color(r);
        var scheme = r.U8();
        var name = XlsXml.Attr(r.Text());
        var sb = new StringBuilder();
        if (weight >= 600) sb.Append("<b/>");
        if ((flags & 2) != 0) sb.Append("<i/>");
        if ((flags & 8) != 0) sb.Append("<strike/>");
        if ((flags & 0x40) != 0) sb.Append("<condense/>");
        if ((flags & 0x80) != 0) sb.Append("<extend/>");
        if ((flags & 0x10) != 0) sb.Append("<outline/>");
        if ((flags & 0x20) != 0) sb.Append("<shadow/>");
        var colorXml = color is null or "auto=\"1\"" ? "" : $"<color {color}/>";
        var schemeXml = scheme switch { 1 => "<scheme val=\"major\"/>", 2 => "<scheme val=\"minor\"/>", _ => "" };
        var tail = (family is > 0 and <= 14 ? $"<family val=\"{family}\"/>" : "") + (charset != 0 ? $"<charset val=\"{charset}\"/>" : "") + schemeXml;
        var size = $"<sz val=\"{XlsXml.Double(height / 20.0)}\"/>";
        return ($"{sb}{Underline(underline)}{Script(script)}{size}{colorXml}<name val=\"{name}\"/>{tail}",
            $"{sb}{Underline(underline)}{Script(script)}{size}{colorXml}<rFont val=\"{name}\"/>{tail}");
    }

    private static string Fill(BrtReader r)
    {
        var pattern = r.I32();
        string? fore = Color(r), back = Color(r);
        var type = r.I32();
        double degree = r.F64(), left = r.F64(), right = r.F64(), top = r.F64(), bottom = r.F64();
        var stops = r.I32();
        if (stops > 0)
        {
            var sb = new StringBuilder("<fill>").Append(Gradient(type, degree, left, right, top, bottom));
            for (; stops > 0; stops--)
            {
                var color = Color(r);
                sb.Append($"<stop position=\"{XlsXml.Number(r.F64())}\"><color {color ?? "auto=\"1\""}/></stop>");
            }
            return sb.Append("</gradientFill></fill>").ToString();
        }
        if (pattern <= 0) return "<fill><patternFill patternType=\"none\"/></fill>";
        var name = Patterns.ElementAtOrDefault(pattern) ?? "none";
        // the usual colors of the text and the paper go without saying
        if (pattern > 1 && fore == "indexed=\"64\"") fore = null;
        if (back == "indexed=\"65\"") back = null;
        return $"<fill><patternFill patternType=\"{name}\">{(fore is null ? "" : $"<fgColor {fore}/>")}{(back is null ? "" : $"<bgColor {back}/>")}</patternFill></fill>";
    }

    private static string Gradient(int type, double degree, double left, double right, double top, double bottom)
    {
        static string Attr(string name, double d) => d != 0 && double.IsFinite(d) ? $" {name}=\"{XlsXml.Number(d)}\"" : "";
        return type == 0 ? $"<gradientFill{Attr("degree", degree)}>" : $"<gradientFill type=\"path\"{Attr("left", left)}{Attr("right", right)}{Attr("top", top)}{Attr("bottom", bottom)}>";
    }

    private static string Line(string side, int style, string? color) =>
        Lines.ElementAtOrDefault(style) is { Length: > 0 } name ? $"<{side} style=\"{name}\">{(color is null ? "" : $"<color {color}/>")}</{side}>" : $"<{side}/>";

    private static string Border(BrtReader r)
    {
        var flags = r.U8();
        string Next(string side)
        {
            var style = r.U8();
            r.Skip(1);
            return Line(side, style, Color(r));
        }
        string top = Next("top"), bottom = Next("bottom"), left = Next("left"), right = Next("right"), diagonal = Next("diagonal");
        return $"<border{((flags & 2) != 0 ? " diagonalUp=\"1\"" : "")}{((flags & 1) != 0 ? " diagonalDown=\"1\"" : "")}>{left}{right}{top}{bottom}{diagonal}</border>";
    }

    private static string Format(BrtReader r, bool ofStyle)
    {
        int parent = r.U16(), number = r.U16(), font = r.U16(), fill = r.U16(), border = r.U16(), rotation = r.U8(), indent = r.U8(), flags = r.U16(), used = r.U16();
        var sb = new StringBuilder($"<xf numFmtId=\"{number}\" fontId=\"{font}\" fillId=\"{fill}\" borderId=\"{border}\"");
        if (!ofStyle) sb.Append($" xfId=\"{(parent == 0xFFFF ? 0 : parent)}\"");
        if ((flags & 0x8000) != 0) sb.Append(" quotePrefix=\"1\"");
        if ((flags & 0x4000) != 0) sb.Append(" pivotButton=\"1\"");
        // the same bits say "differs" in a cell format and "does not count" in a style
        string[] uses = ["applyNumberFormat", "applyFont", "applyAlignment", "applyBorder", "applyFill", "applyProtection"];
        for (var i = 0; i < uses.Length; i++)
            if ((used >> i & 1) != 0) sb.Append(' ').Append(uses[i]).Append(ofStyle ? "=\"0\"" : "=\"1\"");
        var align = Alignment(flags & 7, flags >> 3 & 7, (flags & 0x40) != 0, (flags & 0x80) != 0, (flags & 0x100) != 0, flags >> 10 & 3, rotation, indent);
        var protect = (flags & 0x3000) == 0x1000 ? "" : $"<protection{((flags & 0x1000) == 0 ? " locked=\"0\"" : "")}{((flags & 0x2000) != 0 ? " hidden=\"1\"" : "")}/>";
        return align.Length + protect.Length == 0 ? sb.Append("/>").ToString() : sb.Append('>').Append(align).Append(protect).Append("</xf>").ToString();
    }

    private static string Alignment(int horizontal, int vertical, bool wrap, bool lastLine, bool shrink, int order, int rotation, int indent)
    {
        var sb = new StringBuilder();
        if (Horizontal[horizontal] is { Length: > 0 } h) sb.Append($" horizontal=\"{h}\"");
        if (Vertical.ElementAtOrDefault(vertical) is { Length: > 0 } v) sb.Append($" vertical=\"{v}\"");
        if (rotation is > 0 and <= 180 or 255) sb.Append($" textRotation=\"{rotation}\"");
        if (wrap) sb.Append(" wrapText=\"1\"");
        if (indent > 0) sb.Append($" indent=\"{indent}\"");
        if (lastLine) sb.Append(" justifyLastLine=\"1\"");
        if (shrink) sb.Append(" shrinkToFit=\"1\"");
        if (order is 1 or 2) sb.Append($" readingOrder=\"{order}\"");
        return sb.Length == 0 ? "" : $"<alignment{sb}/>";
    }

    private static string Style(BrtReader r)
    {
        int format = r.I32(), flags = r.U16(), builtIn = r.U8(), level = r.U8();
        var name = r.Text();
        return $"<cellStyle name=\"{XlsXml.Attr(name)}\" xfId=\"{format}\"" + ((flags & 1) == 0 ? "" : $" builtinId=\"{builtIn}\"" + (builtIn is 1 or 2 ? $" iLevel=\"{Math.Min(level, 6)}\"" : ""))
            + ((flags & 2) != 0 ? " hidden=\"1\"" : "") + ((flags & 5) == 5 ? " customBuiltin=\"1\"" : "") + "/>";
    }

    // ───────────── formats of conditions ─────────────

    /// <summary>What a condition or a table style changes: the content of a &lt;dxf&gt;.</summary>
    public static string Diff(BrtReader r)
    {
        r.Skip(4);
        var count = r.U16();
        string? pattern = null, fore = null, back = null, code = null;
        int? id = null, horizontal = null, vertical = null, rotation = null, indent = null, order = null, wrap = null, lastLine = null, shrink = null, locked = null, hidden = null, relative = null;
        var (gradient, hasFill, up, down) = ("", false, false, false);
        var lines = new SortedDictionary<int, string>();
        // bold, italic, strike, condense, extend, outline, shadow, underline, script, size, color, name, family, charset, scheme
        var font = new string?[15];
        for (; count > 0 && r.Left >= 4; count--)
        {
            int kind = r.U16(), size = r.U16() - 4, end = r.At + size;
            if (size < 0 || size > r.Left) throw new InvalidDataException("A format is cut short.");
            static string OnOff(string name, int on) => on != 0 ? $"<{name}/>" : $"<{name} val=\"0\"/>";
            switch (kind)
            {
                case 0: (pattern, hasFill) = (Patterns.ElementAtOrDefault(r.U8()) ?? "none", true); break;
                case 1: (fore, hasFill) = (Color(r), true); break;
                case 2: (back, hasFill) = (Color(r), true); break;
                case 3:
                    var type = r.I32();
                    (gradient, hasFill) = (Gradient(type, r.F64(), r.F64(), r.F64(), r.F64(), r.F64()), true);
                    break;
                case 4:
                    r.Skip(2);
                    var at = r.F64();
                    if (gradient.Length > 0) gradient += $"<stop position=\"{XlsXml.Number(at)}\"><color {Color(r) ?? "auto=\"1\""}/></stop>";
                    break;
                case 5: font[10] = Color(r) is { } text ? $"<color {text}/>" : null; break;
                case >= 6 and <= 12:
                    var color = Color(r);
                    // as the format wants them: left, right, top, bottom, diagonal, vertical, horizontal
                    var (place, side) = kind switch { 6 => (2, "top"), 7 => (3, "bottom"), 8 => (0, "left"), 9 => (1, "right"), 10 => (4, "diagonal"), 11 => (5, "vertical"), _ => (6, "horizontal") };
                    lines[place] = Line(side, r.U16(), color);
                    break;
                case 13: up = r.U8() != 0; break;
                case 14: down = r.U8() != 0; break;
                case 15: horizontal = r.U8(); break;
                case 16: vertical = r.U8(); break;
                case 17: rotation = r.U8(); break;
                case 18: indent = r.U16(); break;
                case 19: order = r.U8(); break;
                case 20: wrap = r.U8(); break;
                case 21: lastLine = r.U8(); break;
                case 22: shrink = r.U8(); break;
                case 24: font[11] = $"<name val=\"{XlsXml.Attr(Short(r))}\"/>"; break;
                case 25: font[0] = OnOff("b", r.U16() >= 600 ? 1 : 0); break;
                case 26: font[7] = Underline(r.U16()) is { Length: > 0 } u ? u : "<u val=\"none\"/>"; break;
                case 27: font[8] = Script(r.U16()) is { Length: > 0 } s ? s : "<vertAlign val=\"baseline\"/>"; break;
                case 28: font[1] = OnOff("i", r.U8()); break;
                case 29: font[2] = OnOff("strike", r.U8()); break;
                case 30: font[5] = OnOff("outline", r.U8()); break;
                case 31: font[6] = OnOff("shadow", r.U8()); break;
                case 32: font[3] = OnOff("condense", r.U8()); break;
                case 33: font[4] = OnOff("extend", r.U8()); break;
                case 34: font[13] = $"<charset val=\"{r.U8()}\"/>"; break;
                case 35: font[12] = $"<family val=\"{r.U8()}\"/>"; break;
                case 36: font[9] = $"<sz val=\"{XlsXml.Double(r.I32() / 20.0)}\"/>"; break;
                case 37: font[14] = r.U8() switch { 1 => "<scheme val=\"major\"/>", 2 => "<scheme val=\"minor\"/>", _ => null }; break;
                case 38: code = Short(r); break;
                case 41: id = r.U16(); break;
                case 42: relative = r.U16(); break;
                case 43: locked = r.U8(); break;
                case 44: hidden = r.U8(); break;
            }
            r.Skip(end - r.At);
        }
        var sb = new StringBuilder();
        var fonts = string.Concat(font);
        if (fonts.Length > 0) sb.Append("<font>").Append(fonts).Append("</font>");
        if (id is { } number) sb.Append($"<numFmt numFmtId=\"{number}\" formatCode=\"{XlsXml.Attr(code ?? BuiltInFormat(number))}\"/>");
        if (gradient.Length > 0) sb.Append("<fill>").Append(gradient).Append("</gradientFill></fill>");
        else if (hasFill) sb.Append("<fill><patternFill").Append(pattern is null ? "" : $" patternType=\"{pattern}\"").Append('>').Append(fore is null ? "" : $"<fgColor {fore}/>").Append(back is null ? "" : $"<bgColor {back}/>").Append("</patternFill></fill>");
        var align = (horizontal is { } h && h < 8 ? $" horizontal=\"{(h == 0 ? "general" : Horizontal[h])}\"" : "") + (vertical is { } v && v < 5 ? $" vertical=\"{(v == 2 ? "bottom" : Vertical[v])}\"" : "")
            + Number("textRotation", rotation) + Number("wrapText", wrap) + Number("indent", indent) + (relative is { } move and not 255 ? $" relativeIndent=\"{(short)move}\"" : "")
            + Number("justifyLastLine", lastLine) + Number("shrinkToFit", shrink) + Number("readingOrder", order);
        if (align.Length > 0) sb.Append("<alignment").Append(align).Append("/>");
        if (lines.Count > 0 || up || down) sb.Append($"<border{(up ? " diagonalUp=\"1\"" : "")}{(down ? " diagonalDown=\"1\"" : "")}>").AppendJoin("", lines.Values).Append("</border>");
        if (locked is not null || hidden is not null) sb.Append("<protection").Append(Number("locked", locked)).Append(Number("hidden", hidden)).Append("/>");
        return sb.ToString();

        static string Number(string name, int? value) => value is { } n ? $" {name}=\"{n}\"" : "";

        static string Short(BrtReader r)
        {
            var bytes = r.Bytes(r.U16() * 2);
            return Encoding.Unicode.GetString(bytes).TrimEnd('\0');
        }
    }

    private static string BuiltInFormat(int id) => XlsStyles.BuiltInFormat(id);
}
