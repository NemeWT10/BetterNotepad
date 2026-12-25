using System.Globalization;
using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;

namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>Cell styles of a spreadsheet and the styles part made of them: every style a cell names becomes a format, the named ones stay named.</summary>
internal sealed class OdsStyleReader
{
    private const string Text = "style:text-properties", Cell = "style:table-cell-properties", Paragraph = "style:paragraph-properties";

    /// <summary>Names of Excel's own styles, by their number.</summary>
    private static readonly Dictionary<string, int> BuiltIn = new(StringComparer.OrdinalIgnoreCase)
    {
        ["Normal"] = 0, ["Comma"] = 3, ["Currency"] = 4, ["Percent"] = 5, ["Comma [0]"] = 6, ["Currency [0]"] = 7, ["Hyperlink"] = 8, ["Followed Hyperlink"] = 9, ["Note"] = 10, ["Warning Text"] = 11, ["Title"] = 15,
        ["Heading 1"] = 16, ["Heading 2"] = 17, ["Heading 3"] = 18, ["Heading 4"] = 19, ["Input"] = 20, ["Output"] = 21, ["Calculation"] = 22, ["Check Cell"] = 23, ["Linked Cell"] = 24, ["Total"] = 25, ["Good"] = 26,
        ["Bad"] = 27, ["Neutral"] = 28, ["Accent1"] = 29, ["Accent2"] = 33, ["Accent3"] = 37, ["Accent4"] = 41, ["Accent5"] = 45, ["Accent6"] = 49, ["Explanatory Text"] = 53,
    };

    private readonly OdfStyles _styles;
    private readonly List _fonts = new(), _fills = new(), _borders = new(), _diffs = new();
    private readonly List<string> _styleFormats = [], _cellFormats = [], _named = [];
    private readonly Dictionary<string, int> _formatIds = new(StringComparer.Ordinal), _cells = new(StringComparer.Ordinal), _parents = new(StringComparer.Ordinal), _known = new(StringComparer.Ordinal);
    private readonly Dictionary<string, int?> _diffOf = new(StringComparer.Ordinal);
    private readonly HashSet<string> _names = new(StringComparer.OrdinalIgnoreCase);

    public OdsStyleReader(OdfStyles styles)
    {
        _styles = styles;
        var normal = styles.Find("table-cell", "Default", OdfScope.Styles);
        NormalFont = (FamilyOf(normal, styles.Default("table-cell")), Size(normal) ?? 10);
        _fonts.Add($"<font>{Font(normal, "name")}</font>");
        _fills.Add("<fill><patternFill patternType=\"none\"/></fill>");
        _fills.Add("<fill><patternFill patternType=\"gray125\"/></fill>");
        _borders.Add("<border><left/><right/><top/><bottom/><diagonal/></border>");
        Parent(normal);
        // the format of cells without one: it has to come first
        _cells[""] = Format(normal, 0);
        foreach (var s in styles.Named("table-cell")) Parent(s);
    }

    /// <summary>The font column widths are counted in.</summary>
    public (string Name, double Size) NormalFont { get; }

    /// <summary>The number of the format for a style by its name; an unknown name means the normal one.</summary>
    public int Of(string? name)
    {
        if (name is null) return 0;
        if (_cells.TryGetValue(name, out var known)) return known;
        var style = _styles.Find("table-cell", name);
        return _cells[name] = style is null ? 0 : Format(style, Parent(_styles.NamedOf(style)));
    }

    /// <summary>The same format showing its number in a way of its kind, when it says nothing about numbers itself: a date in a plain cell is still a date.</summary>
    public int WithFormat(int format, int number)
    {
        if (_withFormat.TryGetValue((format, number), out var known)) return known;
        const string plain = "<xf numFmtId=\"0\"";
        var xml = _cellFormats[format];
        if (!xml.StartsWith(plain, StringComparison.Ordinal)) return _withFormat[(format, number)] = format;
        xml = $"<xf numFmtId=\"{number}\"" + xml[plain.Length..];
        var end = xml.IndexOf(" xfId", StringComparison.Ordinal);
        if (end > 0 && !xml.Contains("applyNumberFormat")) xml = xml.Insert(xml.IndexOf('"', end + 7) + 1, " applyNumberFormat=\"1\"");
        if (!_known.TryGetValue(xml, out var at))
        {
            _cellFormats.Add(xml);
            at = _known[xml] = _cellFormats.Count - 1;
        }
        return _withFormat[(format, number)] = at;
    }

    private readonly Dictionary<(int, int), int> _withFormat = [];
    private readonly Dictionary<(string, int), string> _runFonts = [];

    /// <summary>Which style a format was made for: its letters are those a piece of text without own ones has.</summary>
    private readonly Dictionary<int, OdfStyle?> _styleOf = [];

    /// <summary>The letters of a piece of text (a text style, or null) in a cell of this format.</summary>
    public string RunFont(string? textStyle, int format)
    {
        if (_runFonts.TryGetValue((textStyle ?? "", format), out var known)) return known;
        return _runFonts[(textStyle ?? "", format)] = Font(textStyle is null ? null : _styles.Find("text", textStyle), "rFont", _styleOf.GetValueOrDefault(format));
    }

    /// <summary>The letters of a piece of a comment.</summary>
    public string NoteFont(string textStyle) => _runFonts.TryGetValue((textStyle, -1), out var known) ? known : _runFonts[(textStyle, -1)] = Font(_styles.Find("text", textStyle), "rFont", _styles.Find("table-cell", "Note", OdfScope.Styles));

    /// <summary>The named style as one of the new workbook's.</summary>
    private int Parent(OdfStyle? style)
    {
        var key = style is null || style.Name == "Default" ? "" : style.Name;
        if (_parents.TryGetValue(key, out var known)) return known;
        var name = key.Length == 0 ? "Normal" : style!.DisplayName;
        // the names of LibreOffice for the same thing
        if (name is "Accent 1" or "Accent 2" or "Accent 3") name = "Accent " + name[^1] + " (LibreOffice)";
        if (!_names.Add(name)) name += " (2)";
        var index = _styleFormats.Count;
        _styleFormats.Add(FormatXml(style, null));
        _named.Add($"<cellStyle name=\"{XmlText.Attr(name)}\" xfId=\"{index}\"{(BuiltIn.TryGetValue(name, out var id) ? $" builtinId=\"{id}\"" : "")}/>");
        return _parents[key] = index;
    }

    private int Format(OdfStyle? style, int parent)
    {
        var xml = FormatXml(style, parent);
        if (_known.TryGetValue(xml, out var at)) return at;
        _cellFormats.Add(xml);
        _styleOf[_cellFormats.Count - 1] = style;
        return _known[xml] = _cellFormats.Count - 1;
    }

    private string FormatXml(OdfStyle? style, int? parent)
    {
        style ??= _styles.Default("table-cell");
        int number = NumberFormat(style), font = _fonts.Add($"<font>{Font(style, "name")}</font>"), fill = _fills.Add(Fill(Get(style, Cell, "fo:background-color"))), border = _borders.Add(Border(style, true));
        var sb = new StringBuilder($"<xf numFmtId=\"{number}\" fontId=\"{font}\" fillId=\"{fill}\" borderId=\"{border}\"");
        if (parent is { } p) sb.Append($" xfId=\"{p}\"");
        string align = Alignment(style), protect = Protection(style);
        if (parent is not null)
            sb.Append(number != 0 ? " applyNumberFormat=\"1\"" : "").Append(font != 0 ? " applyFont=\"1\"" : "").Append(fill != 0 ? " applyFill=\"1\"" : "").Append(border != 0 ? " applyBorder=\"1\"" : "")
                .Append(align.Length > 0 ? " applyAlignment=\"1\"" : "").Append(protect.Length > 0 ? " applyProtection=\"1\"" : "");
        return align.Length + protect.Length == 0 ? sb.Append("/>").ToString() : sb.Append('>').Append(align).Append(protect).Append("</xf>").ToString();
    }

    private string? Get(OdfStyle? style, string group, string attribute) => _styles.Get(style, group, attribute);

    // ───────────── letters ─────────────

    private string FamilyOf(params ReadOnlySpan<OdfStyle?> styles)
    {
        foreach (var style in styles)
            foreach (var s in _styles.Chain(style))
                if (s.Element.Child(Text) is { } t && (OdfStyles.Family(t["fo:font-family"]) ?? _styles.FindFont(t["style:font-name"])?.Family ?? t["style:font-name"]) is { Length: > 0 } name) return name;
        return "Arial";
    }

    private double? Size(OdfStyle? style) => _styles.FontSize(style);

    /// <summary>The children of a font, for a cell ("name") or for a piece of text ("rFont").</summary>
    /// <param name="under">For a piece of text: the style of its cell, which holds where the piece says nothing.</param>
    public string Font(OdfStyle? style, string nameElement, OdfStyle? under = null)
    {
        string? T(string attribute) => Get(style, Text, attribute) ?? (under is null ? null : Get(under, Text, attribute));
        var sb = new StringBuilder();
        if (nameElement == "rFont") sb.Append($"<rFont val=\"{XmlText.Attr(FamilyOf(style, under))}\"/>");
        if (IsBold(T("fo:font-weight"))) sb.Append("<b/>");
        if (T("fo:font-style") is "italic" or "oblique") sb.Append("<i/>");
        if (IsSet(T("style:text-line-through-style")) || IsSet(T("style:text-line-through-type"))) sb.Append("<strike/>");
        if (T("style:text-outline") == "true") sb.Append("<outline/>");
        if (T("fo:text-shadow") is { Length: > 0 } and not "none") sb.Append("<shadow/>");
        var tail = new StringBuilder();
        if (IsSet(T("style:text-underline-style")) || T("style:text-underline-type") is "single" or "double") tail.Append(T("style:text-underline-type") == "double" ? "<u val=\"double\"/>" : "<u/>");
        if (T("style:text-position") is { } position)
            if (position.StartsWith("super", StringComparison.Ordinal) || OdfUnits.Percent(position.Split(' ')[0]) > 0) tail.Append("<vertAlign val=\"superscript\"/>");
            else if (position.StartsWith("sub", StringComparison.Ordinal) || OdfUnits.Percent(position.Split(' ')[0]) < 0) tail.Append("<vertAlign val=\"subscript\"/>");
        var color = T("style:use-window-font-color") == "true" ? null : OdfUnits.Hex(T("fo:color"));
        var size = $"<sz val=\"{((Size(style) is { } s && (under is null || Get(style, Text, "fo:font-size") is not null) ? s : Size(under)) ?? NormalSize).ToString("0.##", CultureInfo.InvariantCulture)}\"/>";
        var colorXml = color is null ? "" : $"<color rgb=\"FF{color}\"/>";
        // the order the two places want
        if (nameElement == "rFont") return sb.Append(colorXml).Append(size).Append(tail).ToString();
        return sb.Append(tail).Append(size).Append(colorXml).Append($"<name val=\"{XmlText.Attr(FamilyOf(style))}\"/>").ToString();
    }

    private double NormalSize => NormalFont.Size > 0 ? NormalFont.Size : 10;

    private static bool IsBold(string? weight) => weight == "bold" || int.TryParse(weight, NumberStyles.None, CultureInfo.InvariantCulture, out var w) && w >= 600;

    private static bool IsSet(string? line) => line is { Length: > 0 } and not "none";

    // ───────────── the cell ─────────────

    private static string Fill(string? color) => OdfUnits.Hex(color) is { } hex ? $"<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF{hex}\"/><bgColor indexed=\"64\"/></patternFill></fill>" : "<fill><patternFill patternType=\"none\"/></fill>";

    private string Border(OdfStyle? style, bool full)
    {
        string Side(string element, string side)
        {
            var text = _styles.GetSide(style, Cell, "fo:border", side, full);
            var widths = _styles.GetSide(style, Cell, "style:border-line-width", side, full);
            return Line(element, text, widths) ?? (full ? $"<{element}/>" : "");
        }
        string? up = _styles.Get(style, Cell, "style:diagonal-bl-tr", full), down = _styles.Get(style, Cell, "style:diagonal-tl-br", full);
        string? upLine = Line("diagonal", up, null), downLine = Line("diagonal", down, null);
        var sides = Side("left", "left") + Side("right", "right") + Side("top", "top") + Side("bottom", "bottom");
        if (!full && sides.Length == 0 && (upLine ?? downLine) is null) return "";
        return $"<border{(upLine is null ? "" : " diagonalUp=\"1\"")}{(downLine is null ? "" : " diagonalDown=\"1\"")}>{sides}{upLine ?? downLine ?? (full ? "<diagonal/>" : "")}</border>";
    }

    /// <summary>"0.74pt solid #000000" as a side of a border; null for none.</summary>
    private static string? Line(string element, string? text, string? widths)
    {
        if (string.IsNullOrWhiteSpace(text) || text == "none") return null;
        double? width = null;
        string kind = "solid", color = "";
        foreach (var part in text.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            if (part[0] == '#') color = OdfUnits.Hex(part) ?? "";
            else if (OdfUnits.Points(part) is { } points) width = points;
            else if (part is "thin" or "medium" or "thick") width = part switch { "thin" => 0.75, "medium" => 1.75, _ => 2.5 };
            else kind = part;
        }
        if (kind is "none" or "hidden" || width == 0) return null;
        var w = width ?? 0.75;
        var name = kind switch
        {
            "dashed" => w >= 1.5 ? "mediumDashed" : "dashed",
            "fine-dashed" => w >= 1.5 ? "mediumDashed" : "dashed",
            "dotted" => "dotted",
            "dash-dot" => w >= 1.5 ? "mediumDashDot" : "dashDot",
            "dash-dot-dot" => w >= 1.5 ? "mediumDashDotDot" : "dashDotDot",
            "double" or "double-thin" => "double",
            _ => widths is not null && widths != "none" ? "double" : w >= 2.4 ? "thick" : w >= 1.5 ? "medium" : w >= 0.5 ? "thin" : "hair",
        };
        return $"<{element} style=\"{name}\"><color {(color.Length == 0 ? "auto=\"1\"" : $"rgb=\"FF{color}\"")}/></{element}>";
    }

    private string Alignment(OdfStyle? style)
    {
        string? C(string attribute) => Get(style, Cell, attribute);
        string? P(string attribute) => Get(style, Paragraph, attribute);
        var sb = new StringBuilder();
        var bySource = C("style:text-align-source") == "value-type";
        var horizontal = C("style:repeat-content") == "true" ? "fill" : bySource ? "" : P("fo:text-align") switch
        {
            "start" or "left" => "left", "end" or "right" => "right", "center" => "center", "justify" => P("css3t:text-justify") == "distribute" ? "distributed" : "justify", _ => "",
        };
        if (horizontal.Length > 0) sb.Append($" horizontal=\"{horizontal}\"");
        var vertical = C("style:vertical-align") switch { "top" => "top", "middle" => "center", "justify" => C("loext:vertical-justify") == "distribute" || C("css3t:text-justify") == "distribute" ? "distributed" : "justify", _ => "" };
        if (vertical.Length > 0) sb.Append($" vertical=\"{vertical}\"");
        if (C("style:direction") == "ttb") sb.Append(" textRotation=\"255\"");
        else if (OdfUnits.Degrees(C("style:rotation-angle")) is { } angle and not 0)
        {
            var turn = ((int)Math.Round(angle) % 360 + 360) % 360;
            // Excel turns by a quarter to either side
            if (turn is > 90 and < 270) turn = (turn + 180) % 360;
            if (turn >= 270) turn = 90 + 360 - turn;
            if (turn > 0) sb.Append($" textRotation=\"{turn}\"");
        }
        if (C("fo:wrap-option") == "wrap") sb.Append(" wrapText=\"1\"");
        var margin = OdfUnits.Points(P(horizontal == "right" ? "fo:margin-right" : "fo:margin-left")) ?? (horizontal == "right" ? OdfUnits.Points(P("fo:margin-left")) : null) ?? 0;
        // one step is 10 points in LibreOffice, a bit less in Excel's own files
        if (horizontal is "left" or "right" or "distributed" && margin >= 4) sb.Append($" indent=\"{Math.Clamp((int)Math.Round(margin / 9.9), 1, 250)}\"");
        if (C("style:shrink-to-fit") == "true") sb.Append(" shrinkToFit=\"1\"");
        if (P("style:writing-mode") is "rl-tb" or "rl") sb.Append(" readingOrder=\"2\"");
        else if (P("style:writing-mode") is "lr-tb" or "lr") sb.Append(" readingOrder=\"1\"");
        return sb.Length == 0 ? "" : $"<alignment{sb}/>";
    }

    private string Protection(OdfStyle? style) => Get(style, Cell, "style:cell-protect") switch
    {
        "none" => "<protection locked=\"0\"/>",
        "hidden-and-protected" or "protected formula-hidden" or "formula-hidden protected" => "<protection hidden=\"1\"/>",
        "formula-hidden" => "<protection locked=\"0\" hidden=\"1\"/>",
        _ => "",
    };

    // ───────────── numbers ─────────────

    private int NumberFormat(OdfStyle? style)
    {
        foreach (var s in _styles.Chain(style))
            if (s.DataStyle is { Length: > 0 } name) return FormatId(name, s.Scope);
        return 0;
    }

    private int FormatId(string name, OdfScope scope)
    {
        var key = (scope == OdfScope.Content ? "c:" : "s:") + name;
        if (_formatIds.TryGetValue(key, out var known)) return known;
        var code = _styles.FindData(name, scope) is { } data ? OdfNumbers.ToCode(data, n => _styles.FindData(n, scope)) : "General";
        return _formatIds[key] = IdOf(code);
    }

    private readonly Dictionary<string, int> _codes = new(StringComparer.Ordinal)
    {
        ["General"] = 0, ["0"] = 1, ["0.00"] = 2, ["#,##0"] = 3, ["#,##0.00"] = 4, ["0%"] = 9, ["0.00%"] = 10, ["0.00E+00"] = 11, ["# ?/?"] = 12, ["# ??/??"] = 13, ["mm:ss"] = 45, ["[h]:mm:ss"] = 46, ["@"] = 49,
    };

    private readonly List<string> _ownCodes = [];

    private int IdOf(string code)
    {
        if (_codes.TryGetValue(code, out var id)) return id;
        _ownCodes.Add(code);
        return _codes[code] = 163 + _ownCodes.Count;
    }

    // ───────────── conditions ─────────────

    /// <summary>What a style a condition applies changes, as a number in the list of such formats; null when it changes nothing.</summary>
    public int? Diff(string? name)
    {
        if (string.IsNullOrEmpty(name)) return null;
        if (_diffOf.TryGetValue(name, out var known)) return known;
        var style = _styles.Find("table-cell", name) ?? _styles.Named("table-cell").FirstOrDefault(s => s.DisplayName == name);
        // what the normal style says is no change
        var chain = _styles.Chain(style, withDefault: false).TakeWhile(static s => s.Name != "Default").ToList();
        string? Own(string group, string attribute) => chain.Select(s => s.Element.Child(group)?[attribute]).FirstOrDefault(static v => v is not null);
        var font = new StringBuilder();
        if (Own(Text, "fo:font-weight") is { } weight) font.Append(IsBold(weight) ? "<b/>" : "<b val=\"0\"/>");
        if (Own(Text, "fo:font-style") is { } slant) font.Append(slant is "italic" or "oblique" ? "<i/>" : "<i val=\"0\"/>");
        if (Own(Text, "style:text-line-through-style") is { } through) font.Append(IsSet(through) ? "<strike/>" : "<strike val=\"0\"/>");
        if (Own(Text, "style:text-underline-style") is { } under) font.Append(!IsSet(under) ? "<u val=\"none\"/>" : Own(Text, "style:text-underline-type") == "double" ? "<u val=\"double\"/>" : "<u/>");
        if (OdfUnits.Hex(Own(Text, "fo:color")) is { } color) font.Append($"<color rgb=\"FF{color}\"/>");
        var sb = new StringBuilder();
        if (font.Length > 0) sb.Append("<font>").Append(font).Append("</font>");
        if (chain.Find(static s => s.DataStyle is { Length: > 0 }) is { } numbers && FormatId(numbers.DataStyle!, numbers.Scope) is > 0 and var id) sb.Append($"<numFmt numFmtId=\"{id}\" formatCode=\"{XmlText.Attr(_codes.First(c => c.Value == id).Key)}\"/>");
        // a solid fill has its color in the place of the background here
        if (Own(Cell, "fo:background-color") is { } back) sb.Append(OdfUnits.Hex(back) is { } hex ? $"<fill><patternFill><bgColor rgb=\"FF{hex}\"/></patternFill></fill>" : "<fill><patternFill patternType=\"none\"/></fill>");
        if (chain.Count > 0) sb.Append(Border(style, false));
        return _diffOf[name] = sb.Length == 0 ? null : _diffs.Add($"<dxf>{sb}</dxf>");
    }

    // ───────────── the part ─────────────

    public string ToXml()
    {
        var sb = new StringBuilder(Utf8Xml.Head).Append($"<styleSheet xmlns=\"{Namespaces.X}\">");
        void Add(string name, IReadOnlyList<string> items) => sb.Append($"<{name} count=\"{items.Count}\">").AppendJoin("", items).Append($"</{name}>");
        if (_ownCodes.Count > 0) Add("numFmts", [.. _ownCodes.Select((c, i) => $"<numFmt numFmtId=\"{164 + i}\" formatCode=\"{XmlText.Attr(c)}\"/>")]);
        Add("fonts", _fonts.Items);
        Add("fills", _fills.Items);
        Add("borders", _borders.Items);
        Add("cellStyleXfs", _styleFormats);
        Add("cellXfs", _cellFormats);
        Add("cellStyles", _named);
        Add("dxfs", _diffs.Items);
        return sb.Append("<tableStyles count=\"0\" defaultTableStyle=\"TableStyleMedium2\" defaultPivotStyle=\"PivotStyleLight16\"/></styleSheet>").ToString();
    }

    /// <summary>A list in which equal pieces share a number.</summary>
    private sealed class List
    {
        private readonly Dictionary<string, int> _at = new(StringComparer.Ordinal);

        public List<string> Items { get; } = [];

        public int Add(string xml)
        {
            if (_at.TryGetValue(xml, out var at)) return at;
            Items.Add(xml);
            return _at[xml] = Items.Count - 1;
        }
    }
}
