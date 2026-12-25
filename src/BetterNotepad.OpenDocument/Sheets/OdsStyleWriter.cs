using System.Globalization;
using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formats;

namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>The formats of a workbook as styles: named ones for office:styles, the others for the automatic styles of the content, each saying only what differs from its parent.</summary>
internal sealed class OdsStyleWriter
{
    private readonly Workbook _book;
    private readonly OdfLosses _losses;
    private readonly OdfAutoStyles _auto = new(), _common = new();
    private readonly Dictionary<int, string> _cells = [];
    private readonly Dictionary<string, string> _numbers = new(StringComparer.Ordinal), _commonNumbers = new(StringComparer.Ordinal);
    private readonly Dictionary<DiffStyle, string> _diffs = [];
    private readonly SortedSet<string> _fonts = new(StringComparer.Ordinal);
    private readonly StringBuilder _named = new(), _numberStyles = new(), _commonNumberStyles = new();
    private readonly List<string> _names = [];

    public OdsStyleWriter(Workbook book, OdfLosses losses)
    {
        (_book, _losses) = (book, losses);
        var taken = new HashSet<string>(StringComparer.Ordinal);
        foreach (var n in book.Styles.Named)
        {
            var name = _names.Count == 0 ? "Default" : OdfStyle.Encode(n.Name);
            for (var i = 2; !taken.Add(name); i++) name = OdfStyle.Encode(n.Name) + "_" + i.ToString(CultureInfo.InvariantCulture);
            _names.Add(name);
            var inside = Properties(n.Style, _names.Count == 1 ? null : book.Styles.Named[0].Style, StyleParts.All);
            _named.Append($"<style:style style:name=\"{XmlText.Attr(name)}\"{(OdfStyle.Decode(name) != n.Name && _names.Count > 1 ? $" style:display-name=\"{XmlText.Attr(n.Name)}\"" : "")} style:family=\"table-cell\"{(_names.Count == 1 ? "" : " style:parent-style-name=\"Default\"")}{Number(n.Style, true)}{(inside.Length == 0 ? "/>" : $">{inside}</style:style>")}");
        }
        if (_names.Count == 0)
        {
            _names.Add("Default");
            _named.Append($"<style:style style:name=\"Default\" style:family=\"table-cell\">{Properties(book.Styles[0], null, StyleParts.All)}</style:style>");
        }
    }

    public OdfAutoStyles Auto => _auto;

    public string AutomaticXml => _numberStyles + _auto.Xml;

    public string CommonXml => _commonNumberStyles.ToString() + _named + _common.Xml;

    public string FontsXml => $"<office:font-face-decls>{string.Concat(_fonts.Select(static f => $"<style:font-face style:name=\"{XmlText.Attr(f)}\" svg:font-family=\"{XmlText.Attr(f.Contains(' ') ? $"'{f}'" : f)}\"/>"))}</office:font-face-decls>";

    /// <summary>The style of cells with this format and conditions.</summary>
    /// <param name="maps">Conditions of the cell, as style:map elements.</param>
    public string Of(int format, string maps)
    {
        if (_mapped.TryGetValue((format, maps), out var known)) return known;
        var parent = Parent(format, out var inside, out var number);
        return _mapped[(format, maps)] = _auto.Style("table-cell", "ce", inside + maps, $" style:parent-style-name=\"{XmlText.Attr(parent)}\"{number}");
    }

    private readonly Dictionary<(int, string), string> _mapped = [];

    /// <summary>The style of cells with this format.</summary>
    public string Of(int format)
    {
        if (_cells.TryGetValue(format, out var known)) return known;
        var parent = Parent(format, out var inside, out var number);
        // nothing of its own: the named style itself
        return _cells[format] = inside.Length + number.Length == 0 ? parent : _auto.Style("table-cell", "ce", inside, $" style:parent-style-name=\"{XmlText.Attr(parent)}\"{number}");
    }

    /// <summary>The named style under a format, and what the format adds to it.</summary>
    private string Parent(int format, out string inside, out string number)
    {
        var style = _book.Styles[format];
        var named = style.Named >= 0 && style.Named < _book.Styles.Named.Count ? style.Named : 0;
        var under = _book.Styles.Named.Count > 0 ? _book.Styles.Named[named].Style : _book.Styles[0];
        inside = Properties(style, under, StyleParts.All);
        number = style.NumberFormat == under.NumberFormat && style.BuiltInFormat == under.BuiltInFormat ? "" : Number(style, false);
        return _names[named];
    }

    /// <summary>A named style for what a condition changes: conditions can only name such ones.</summary>
    public string Of(DiffStyle? diff)
    {
        diff ??= DiffStyle.Empty;
        if (_diffs.TryGetValue(diff, out var known)) return known;
        StringBuilder cell = new(), text = new();
        if (diff.Fill is not null) cell.Append(_book.Palette.Resolve(diff.FillColor) is { } c ? $" fo:background-color=\"{OdfUnits.Color(c)}\"" : " fo:background-color=\"transparent\"");
        if (diff.Border is { } b) cell.Append(Border(b, onlySet: true));
        if (diff.Bold is { } bold) text.Append($" fo:font-weight=\"{(bold ? "bold" : "normal")}\"");
        if (diff.Italic is { } italic) text.Append($" fo:font-style=\"{(italic ? "italic" : "normal")}\"");
        if (diff.Strike is { } strike) text.Append($" style:text-line-through-style=\"{(strike ? "solid" : "none")}\"");
        if (diff.Underline is { } under) text.Append(Underline(under));
        if (_book.Palette.Resolve(diff.FontColor) is { } color) text.Append($" fo:color=\"{OdfUnits.Color(color)}\"");
        if (diff.FontSize is { } size) text.Append($" fo:font-size=\"{OdfUnits.Pt(size)}\"");
        var number = diff.NumberFormat is { } code ? $" style:data-style-name=\"{NumberStyle(code, true)}\"" : "";
        var inside = (cell.Length == 0 ? "" : $"<style:table-cell-properties{cell}/>") + (text.Length == 0 ? "" : $"<style:text-properties{text}/>");
        return _diffs[diff] = _common.Add("ConditionalStyle_5f_", _diffs.Count.ToString(CultureInfo.InvariantCulture), name =>
            $"<style:style style:name=\"{name}\" style:display-name=\"{OdfStyle.Decode(name)}\" style:family=\"table-cell\" style:parent-style-name=\"Default\"{number}{(inside.Length == 0 ? "/>" : $">{inside}</style:style>")}");
    }

    // ───────────── numbers ─────────────

    private string Number(CellStyle style, bool common)
    {
        var code = _book.Styles.CodeOf(style);
        return code == "General" && common ? "" : $" style:data-style-name=\"{NumberStyle(code, common)}\"";
    }

    private string NumberStyle(string code, bool common)
    {
        var known = common ? _commonNumbers : _numbers;
        if (known.TryGetValue(code, out var name)) return name;
        name = (common ? "NC" : "N") + (known.Count + 1).ToString(CultureInfo.InvariantCulture);
        (common ? _commonNumberStyles : _numberStyles).Append(OdfNumbers.ToXml(code, name));
        return known[code] = name;
    }

    // ───────────── looks ─────────────

    private string Properties(CellStyle s, CellStyle? under, StyleParts parts)
    {
        var sb = new StringBuilder();
        var cell = new StringBuilder();
        if (under is null || s.Fill != under.Fill) cell.Append(Fill(s.Fill, under is not null));
        if (under is null ? !s.Border.IsNone : s.Border != under.Border) cell.Append(Border(s.Border, false));
        var aligned = under is null ? s.Alignment != CellAlignment.Default : s.Alignment != under.Alignment;
        if (aligned) cell.Append(Placed(s.Alignment));
        if (under is null ? !s.Locked || s.FormulaHidden : s.Locked != under.Locked || s.FormulaHidden != under.FormulaHidden)
            cell.Append($" style:cell-protect=\"{(s.Locked, s.FormulaHidden) switch { (true, true) => "hidden-and-protected", (true, false) => "protected", (false, true) => "formula-hidden", _ => "none" }}\"");
        if (cell.Length > 0) sb.Append("<style:table-cell-properties").Append(cell).Append("/>");
        if (aligned) sb.Append(Paragraph(s.Alignment));
        if (under is null || s.Font != under.Font) sb.Append($"<style:text-properties{Letters(s.Font, under?.Font)}/>");
        return sb.ToString();
    }

    private string Fill(CellFill f, bool explicitly)
    {
        if (f.IsNone) return explicitly ? " fo:background-color=\"transparent\"" : "";
        Rgba? color;
        if (f.Gradient is { } g)
        {
            _losses.Add(LossKind.CellStyles);
            color = g.Stops.Count == 0 ? null : Mix(_book.Palette.Resolve(g.Stops[0].Color) ?? Rgba.White, _book.Palette.Resolve(g.Stops[^1].Color) ?? Rgba.White, 0.5);
        }
        else if (f.Pattern == FillPattern.Solid) color = _book.Palette.Resolve(f.Foreground);
        else
        {
            // a pattern becomes the shade it makes from afar
            _losses.Add(LossKind.CellStyles);
            var share = f.Pattern switch { FillPattern.DarkGray => 0.75, FillPattern.MediumGray or FillPattern.DarkGrid or FillPattern.DarkHorizontal or FillPattern.DarkVertical or FillPattern.DarkDown or FillPattern.DarkUp => 0.5, FillPattern.DarkTrellis => 0.75, FillPattern.Gray125 => 0.125, FillPattern.Gray0625 => 0.0625, _ => 0.25 };
            color = Mix(_book.Palette.Resolve(f.Background) ?? Rgba.White, _book.Palette.Resolve(f.Foreground) ?? Rgba.Black, share);
        }
        return color is { } c ? $" fo:background-color=\"{OdfUnits.Color(c)}\"" : " fo:background-color=\"transparent\"";

        static Rgba Mix(Rgba a, Rgba b, double share)
        {
            byte M(byte x, byte y) => (byte)Math.Round(x + (y - x) * share);
            return new Rgba(0xFF000000u | (uint)M(a.R, b.R) << 16 | (uint)M(a.G, b.G) << 8 | M(a.B, b.B));
        }
    }

    private string Border(CellBorder b, bool onlySet)
    {
        var sb = new StringBuilder();
        foreach (var (side, line) in new[] { ("bottom", b.Bottom), ("left", b.Left), ("right", b.Right), ("top", b.Top) })
        {
            if (onlySet && !line.IsSet) continue;
            sb.Append($" fo:border-{side}=\"{Line(line)}\"");
            if (line.Kind == LineKind.Double) sb.Append($" style:border-line-width-{side}=\"0.018cm 0.035cm 0.018cm\"");
        }
        if (b.Diagonal.IsSet && b.DiagonalUp) sb.Append($" style:diagonal-bl-tr=\"{Line(b.Diagonal)}\"");
        if (b.Diagonal.IsSet && b.DiagonalDown) sb.Append($" style:diagonal-tl-br=\"{Line(b.Diagonal)}\"");
        return sb.ToString();
    }

    private string Line(BorderLine line)
    {
        if (!line.IsSet) return "none";
        var color = OdfUnits.Color(_book.Palette.Resolve(line.Color) ?? Rgba.Black);
        return line.Kind switch
        {
            LineKind.Hair => "0.06pt solid ", LineKind.Thin => "0.74pt solid ", LineKind.Medium => "1.76pt solid ", LineKind.Thick => "2.49pt solid ", LineKind.Double => "2.01pt double ", LineKind.Dotted => "0.74pt dotted ", LineKind.Dashed => "0.74pt dashed ",
            LineKind.MediumDashed => "1.76pt dashed ", LineKind.DashDot => "0.74pt dash-dot ", LineKind.MediumDashDot or LineKind.SlantDashDot => "1.76pt dash-dot ", LineKind.DashDotDot => "0.74pt dash-dot-dot ", _ => "1.76pt dash-dot-dot ",
        } + color;
    }

    private string Placed(CellAlignment a)
    {
        var sb = new StringBuilder(a.Horizontal is HorizontalAlign.General or HorizontalAlign.Fill ? " style:text-align-source=\"value-type\"" : " style:text-align-source=\"fix\"").Append($" style:repeat-content=\"{(a.Horizontal == HorizontalAlign.Fill ? "true" : "false")}\"");
        sb.Append($" style:vertical-align=\"{a.Vertical switch { VerticalAlign.Top => "top", VerticalAlign.Center => "middle", VerticalAlign.Justify or VerticalAlign.Distributed => "justify", _ => "bottom" }}\"");
        if (a.Vertical == VerticalAlign.Distributed) sb.Append(" loext:vertical-justify=\"distribute\"");
        if (a.Rotation == CellAlignment.Stacked) sb.Append(" style:direction=\"ttb\"");
        else if (a.Rotation != 0) sb.Append($" style:rotation-angle=\"{(a.Rotation + 360) % 360}\" style:rotation-align=\"none\"");
        sb.Append($" fo:wrap-option=\"{(a.Wrap ? "wrap" : "no-wrap")}\"");
        if (a.ShrinkToFit) sb.Append(" style:shrink-to-fit=\"true\"");
        if (a.Horizontal == HorizontalAlign.CenterContinuous) _losses.Add(LossKind.CellStyles);
        return sb.ToString();
    }

    /// <summary>One step of an indent, in points.</summary>
    private const double Step = 9.92;

    private static string Paragraph(CellAlignment a)
    {
        var sb = new StringBuilder();
        var align = a.Horizontal switch { HorizontalAlign.Left => "start", HorizontalAlign.Right => "end", HorizontalAlign.Center or HorizontalAlign.CenterContinuous => "center", HorizontalAlign.Justify or HorizontalAlign.Distributed => "justify", _ => "" };
        if (align.Length > 0) sb.Append($" fo:text-align=\"{align}\"");
        if (a.Horizontal == HorizontalAlign.Distributed) sb.Append(" css3t:text-justify=\"distribute\"");
        sb.Append($" fo:margin-{(a.Horizontal == HorizontalAlign.Right ? "right" : "left")}=\"{OdfUnits.Pt(a.Indent * Step)}\"");
        if (a.ReadingOrder > 0) sb.Append($" style:writing-mode=\"{(a.ReadingOrder == 2 ? "rl-tb" : "lr-tb")}\"");
        return $"<style:paragraph-properties{sb}/>";
    }

    private static string Underline(UnderlineKind u) => u == UnderlineKind.None ? " style:text-underline-style=\"none\""
        : $" style:text-underline-style=\"solid\"{(u is UnderlineKind.Double or UnderlineKind.DoubleAccounting ? " style:text-underline-type=\"double\"" : "")} style:text-underline-width=\"auto\" style:text-underline-color=\"font-color\"";

    /// <summary>The letters of a cell or of a piece of its text, as far as they differ from those under them.</summary>
    private string Letters(CellFont f, CellFont? under)
    {
        var sb = new StringBuilder();
        if (under is null || f.Name != under.Name)
        {
            _fonts.Add(f.Name);
            sb.Append($" style:font-name=\"{XmlText.Attr(f.Name)}\"");
        }
        if (under is null || f.Size != under.Size) sb.Append($" fo:font-size=\"{OdfUnits.Pt(f.Size)}\"");
        if (under is null ? f.Bold : f.Bold != under.Bold) sb.Append(f.Bold ? " fo:font-weight=\"bold\"" : " fo:font-weight=\"normal\"");
        if (under is null ? f.Italic : f.Italic != under.Italic) sb.Append(f.Italic ? " fo:font-style=\"italic\"" : " fo:font-style=\"normal\"");
        if (under is null ? f.Underline != UnderlineKind.None : f.Underline != under.Underline) sb.Append(Underline(f.Underline));
        if (under is null ? f.Strike : f.Strike != under.Strike) sb.Append(f.Strike ? " style:text-line-through-style=\"solid\" style:text-line-through-type=\"single\"" : " style:text-line-through-style=\"none\"");
        if (under is null ? f.Script != ScriptPosition.Baseline : f.Script != under.Script) sb.Append(f.Script switch { ScriptPosition.Superscript => " style:text-position=\"super 58%\"", ScriptPosition.Subscript => " style:text-position=\"sub 58%\"", _ => " style:text-position=\"0% 100%\"" });
        if (under is null ? f.Outline : f.Outline != under.Outline) sb.Append($" style:text-outline=\"{(f.Outline ? "true" : "false")}\"");
        if (under is null ? f.Shadow : f.Shadow != under.Shadow) sb.Append(f.Shadow ? " fo:text-shadow=\"1pt 1pt\"" : " fo:text-shadow=\"none\"");
        if (under is null || f.Color != under.Color) sb.Append(_book.Palette.Resolve(f.Color) is { } c ? $" fo:color=\"{OdfUnits.Color(c)}\"" : " style:use-window-font-color=\"true\"");
        return sb.ToString();
    }

    /// <summary>A text style for a piece of a cell's text; "" when it looks like the rest.</summary>
    public string OfPiece(CellFont? font, CellFont cell) => font is null || Letters(font, cell) is not { Length: > 0 } look ? "" : _auto.Style("text", "T", $"<style:text-properties{look}/>");
}
