using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Sheet.Reading;

/// <summary>What styles.xml holds, as lists in the file's order: the reader makes cell formats of it, the writer looks up what exists already.</summary>
internal sealed class StylesPart
{
    public readonly Dictionary<int, string> NumberFormats = [];
    public readonly List<CellFont> Fonts = [];
    public readonly List<CellFill> Fills = [];
    public readonly List<CellBorder> Borders = [];
    /// <summary>Formats of the named styles (cellStyleXfs).</summary>
    public readonly List<CellStyle> Bases = [];
    public readonly List<StyleParts> BaseParts = [];
    public readonly List<CellStyle> Cells = [];
    public readonly List<NamedStyle> Named = [];
    /// <summary>For every named style its place in cellStyleXfs.</summary>
    public readonly List<int> NamedBase = [];
    public readonly List<DiffStyle> Diffs = [];
    public readonly List<TableStyle> TableStyles = [];
    public string? DefaultTableStyle;
    public List<Rgba>? Palette;
}

/// <summary>Reads styles.xml.</summary>
internal static class StylesReader
{
    public static StylesPart Read(XElem? root)
    {
        var p = new StylesPart();
        if (root is null) return p;
        foreach (var n in Items(root, "x:numFmts"))
            if (n.Int("numFmtId") is { } id && n["formatCode"] is { } code) p.NumberFormats[id] = code;
        foreach (var f in Items(root, "x:fonts")) p.Fonts.Add(Font(f));
        foreach (var f in Items(root, "x:fills")) p.Fills.Add(Fill(f));
        foreach (var b in Items(root, "x:borders")) p.Borders.Add(Border(b));
        foreach (var x in Items(root, "x:cellStyleXfs"))
        {
            p.Bases.Add(Format(x, p, 0));
            p.BaseParts.Add(Applied(x));
        }
        foreach (var s in Items(root, "x:cellStyles"))
        {
            var xf = s.Int("xfId") ?? 0;
            var named = new NamedStyle(s["name"] ?? "", (uint)xf < (uint)p.Bases.Count ? p.Bases[xf] : CellStyle.Default, s.Int("builtinId"))
            {
                Hidden = s.Bool("hidden") ?? false, Custom = s.Bool("customBuiltin") ?? false, FileName = s["name"] ?? "", Applies = (uint)xf < (uint)p.BaseParts.Count ? p.BaseParts[xf] : StyleParts.All,
            };
            // "Normal" always comes first here
            var at = named.BuiltIn == 0 ? 0 : p.Named.Count;
            p.Named.Insert(at, named);
            p.NamedBase.Insert(at, xf);
        }
        if (p.Named.Count == 0 || p.Named[0].BuiltIn != 0)
        {
            p.Named.Insert(0, new NamedStyle("Normal", p.Bases.Count > 0 ? p.Bases[0] : CellStyle.Default with { Font = p.Fonts.Count > 0 ? p.Fonts[0] : CellFont.Default }, 0));
            p.NamedBase.Insert(0, 0);
        }
        for (var i = 0; i < p.Named.Count; i++) p.Named[i] = p.Named[i] with { Style = p.Named[i].Style with { Named = i } };
        foreach (var x in Items(root, "x:cellXfs")) p.Cells.Add(Format(x, p, Math.Max(0, p.NamedBase.IndexOf(x.Int("xfId") ?? 0))));
        foreach (var d in Items(root, "x:dxfs")) p.Diffs.Add(Diff(d));
        if (root.Child("x:tableStyles") is { } ts)
        {
            p.DefaultTableStyle = ts["defaultTableStyle"];
            foreach (var t in ts.ChildrenNamed("x:tableStyle"))
            {
                var parts = new List<TableStylePart>();
                foreach (var e in t.ChildrenNamed("x:tableStyleElement"))
                    if (Part(e["type"]) is { } part && e.Int("dxfId") is { } id && (uint)id < (uint)p.Diffs.Count) parts.Add(new TableStylePart(part, WithNoLines(p.Diffs[id], Items(root, "x:dxfs").ElementAt(id)), Math.Max(1, e.Int("size") ?? 1)));
                p.TableStyles.Add(new TableStyle(t["name"] ?? "", Seq<TableStylePart>.Of(parts)) { ForTables = t.Bool("table") ?? true, ForPivots = t.Bool("pivot") ?? true });
            }
        }
        if (root.Child("x:colors")?.Child("x:indexedColors") is { } palette) p.Palette = [.. palette.ChildrenNamed("x:rgbColor").Select(c => Rgba.Parse(c["rgb"]) ?? Rgba.Black)];
        return p;
    }

    private static IEnumerable<XElem> Items(XElem root, string list) => root.Child(list)?.Children ?? [];

    /// <summary>An empty side in the definition of a table style takes the line of other parts away; elsewhere it says nothing.</summary>
    private static DiffStyle WithNoLines(DiffStyle d, XElem e)
    {
        if (e.Child("x:border") is not { } b || d.Border is not { } r) return d;
        BorderLine Side(string name, BorderLine l) => !l.IsSet && b.Child(name) is not null ? BorderLine.NoLine : l;
        return d with { Border = r with { Left = Side("x:left", r.Left), Right = Side("x:right", r.Right), Top = Side("x:top", r.Top), Bottom = Side("x:bottom", r.Bottom), Vertical = Side("x:vertical", r.Vertical), Horizontal = Side("x:horizontal", r.Horizontal) } };
    }

    private static TableElement? Part(string? type) => type switch
    {
        "wholeTable" => TableElement.Whole, "headerRow" => TableElement.Header, "totalRow" => TableElement.Totals, "firstColumn" => TableElement.FirstColumn, "lastColumn" => TableElement.LastColumn,
        "firstRowStripe" => TableElement.RowStripe1, "secondRowStripe" => TableElement.RowStripe2, "firstColumnStripe" => TableElement.ColumnStripe1, "secondColumnStripe" => TableElement.ColumnStripe2,
        "firstHeaderCell" => TableElement.FirstHeaderCell, "lastHeaderCell" => TableElement.LastHeaderCell, "firstTotalCell" => TableElement.FirstTotalCell, "lastTotalCell" => TableElement.LastTotalCell,
        "firstSubtotalColumn" => TableElement.SubtotalColumn1, "secondSubtotalColumn" => TableElement.SubtotalColumn2, "thirdSubtotalColumn" => TableElement.SubtotalColumn3, "blankRow" => TableElement.BlankRow,
        "firstSubtotalRow" => TableElement.SubtotalRow1, "secondSubtotalRow" => TableElement.SubtotalRow2, "thirdSubtotalRow" => TableElement.SubtotalRow3,
        "firstColumnSubheading" => TableElement.ColumnSubheading1, "secondColumnSubheading" => TableElement.ColumnSubheading2, "thirdColumnSubheading" => TableElement.ColumnSubheading3,
        "firstRowSubheading" => TableElement.RowSubheading1, "secondRowSubheading" => TableElement.RowSubheading2, "thirdRowSubheading" => TableElement.RowSubheading3,
        "pageFieldLabels" => TableElement.PageLabel, "pageFieldValues" => TableElement.PageValue, _ => null,
    };

    private static StyleParts Applied(XElem x)
    {
        // in a named style a missing attribute means yes
        var p = StyleParts.None;
        if (x.Bool("applyNumberFormat") ?? true) p |= StyleParts.Number;
        if (x.Bool("applyFont") ?? true) p |= StyleParts.Font;
        if (x.Bool("applyFill") ?? true) p |= StyleParts.Fill;
        if (x.Bool("applyBorder") ?? true) p |= StyleParts.Border;
        if (x.Bool("applyAlignment") ?? true) p |= StyleParts.Alignment;
        if (x.Bool("applyProtection") ?? true) p |= StyleParts.Protection;
        return p;
    }

    private static CellStyle Format(XElem x, StylesPart p, int named)
    {
        var id = x.Int("numFmtId") ?? 0;
        var custom = p.NumberFormats.TryGetValue(id, out var code);
        return new CellStyle
        {
            Font = At(p.Fonts, x.Int("fontId")) ?? (p.Fonts.Count > 0 ? p.Fonts[0] : CellFont.Default),
            Fill = At(p.Fills, x.Int("fillId")) ?? CellFill.None,
            Border = At(p.Borders, x.Int("borderId")) ?? CellBorder.None,
            Alignment = x.Child("x:alignment") is { } a ? Alignment(a) : CellAlignment.Default,
            NumberFormat = custom ? code! : NumberFormats.BuiltIn(id, SheetCulture.English),
            BuiltInFormat = id < 164 && (!custom || id is 14 or 22) ? id : null, // a file may bring its own code for the money formats
            Locked = x.Child("x:protection")?.Bool("locked") ?? true, FormulaHidden = x.Child("x:protection")?.Bool("hidden") ?? false,
            QuotePrefix = x.Bool("quotePrefix") ?? false, PivotButton = x.Bool("pivotButton") ?? false, Named = named,
        };
    }

    private static T? At<T>(List<T> list, int? i) where T : class => i is { } n && (uint)n < (uint)list.Count ? list[n] : null;

    public static SheetColor Color(XElem? e)
    {
        if (e is null) return SheetColor.None;
        var tint = e.Double("tint") ?? 0;
        if (Rgba.Parse(e["rgb"]) is { } rgb) return SheetColor.Rgb(rgb) with { Tint = tint };
        if (e.Int("theme") is { } theme) return SheetColor.Theme(theme, tint);
        if (e.Int("indexed") is { } i) return new SheetColor(ColorKind.Indexed, (uint)i, tint);
        return e.Bool("auto") == true ? SheetColor.Auto : SheetColor.None;
    }

    private static bool On(XElem e) => e.Bool("val") ?? true;

    private static UnderlineKind Underline(XElem e) => e["val"] switch
    {
        "double" => UnderlineKind.Double, "singleAccounting" => UnderlineKind.SingleAccounting, "doubleAccounting" => UnderlineKind.DoubleAccounting, "none" => UnderlineKind.None, _ => UnderlineKind.Single,
    };

    /// <summary>x:font of a style or x:rPr of a text run.</summary>
    public static CellFont Font(XElem f)
    {
        string name = "Calibri";
        double size = 11;
        bool bold = false, italic = false, strike = false, outline = false, shadow = false, condense = false, extend = false;
        var underline = UnderlineKind.None;
        var script = ScriptPosition.Baseline;
        var color = SheetColor.None;
        var scheme = FontScheme.None;
        int? family = null, charset = null;
        foreach (var e in f.Children)
            switch (e.Name)
            {
                case "x:name" or "x:rFont": name = e["val"] ?? name; break;
                case "x:sz": size = e.Double("val") ?? size; break;
                case "x:b": bold = On(e); break;
                case "x:i": italic = On(e); break;
                case "x:strike": strike = On(e); break;
                case "x:u": underline = Underline(e); break;
                case "x:vertAlign": script = e["val"] switch { "superscript" => ScriptPosition.Superscript, "subscript" => ScriptPosition.Subscript, _ => ScriptPosition.Baseline }; break;
                case "x:color": color = Color(e); break;
                case "x:scheme": scheme = e["val"] switch { "minor" => FontScheme.Minor, "major" => FontScheme.Major, _ => FontScheme.None }; break;
                case "x:family": family = e.Int("val"); break;
                case "x:charset": charset = e.Int("val"); break;
                case "x:outline": outline = On(e); break;
                case "x:shadow": shadow = On(e); break;
                case "x:condense": condense = On(e); break;
                case "x:extend": extend = On(e); break;
            }
        return new CellFont
        {
            Name = name, Size = size, Bold = bold, Italic = italic, Strike = strike, Underline = underline, Script = script, Color = color, Scheme = scheme, Family = family, Charset = charset,
            Outline = outline, Shadow = shadow, Condense = condense, Extend = extend,
        };
    }

    public static CellFill Fill(XElem f)
    {
        if (f.Child("x:gradientFill") is { } g)
            return new CellFill
            {
                Gradient = new GradientFill
                {
                    Path = g["type"] == "path", Degree = g.Double("degree") ?? 0, Left = g.Double("left") ?? 0, Right = g.Double("right") ?? 0, Top = g.Double("top") ?? 0, Bottom = g.Double("bottom") ?? 0,
                    Stops = Seq<GradientStop>.Of(g.ChildrenNamed("x:stop").Select(s => new GradientStop(s.Double("position") ?? 0, Color(s.Child("x:color"))))),
                },
            };
        if (f.Child("x:patternFill") is not { } p) return CellFill.None;
        var fill = new CellFill { Pattern = Pattern(p["patternType"]), Foreground = Color(p.Child("x:fgColor")), Background = Color(p.Child("x:bgColor")) };
        return fill == CellFill.None ? CellFill.None : fill;
    }

    private static FillPattern Pattern(string? s) => s switch
    {
        "solid" => FillPattern.Solid, "mediumGray" => FillPattern.MediumGray, "darkGray" => FillPattern.DarkGray, "lightGray" => FillPattern.LightGray, "darkHorizontal" => FillPattern.DarkHorizontal,
        "darkVertical" => FillPattern.DarkVertical, "darkDown" => FillPattern.DarkDown, "darkUp" => FillPattern.DarkUp, "darkGrid" => FillPattern.DarkGrid, "darkTrellis" => FillPattern.DarkTrellis,
        "lightHorizontal" => FillPattern.LightHorizontal, "lightVertical" => FillPattern.LightVertical, "lightDown" => FillPattern.LightDown, "lightUp" => FillPattern.LightUp, "lightGrid" => FillPattern.LightGrid,
        "lightTrellis" => FillPattern.LightTrellis, "gray125" => FillPattern.Gray125, "gray0625" => FillPattern.Gray0625, _ => FillPattern.None,
    };

    public static CellBorder Border(XElem b)
    {
        BorderLine Line(string name, string? strict = null) => (b.Child(name) ?? (strict is null ? null : b.Child(strict))) is { } e && Kind(e["style"]) is var k && k != LineKind.None ? new BorderLine(k, Color(e.Child("x:color"))) : default;
        var r = new CellBorder
        {
            Left = Line("x:left", "x:start"), Right = Line("x:right", "x:end"), Top = Line("x:top"), Bottom = Line("x:bottom"), Diagonal = Line("x:diagonal"), Vertical = Line("x:vertical"), Horizontal = Line("x:horizontal"),
            DiagonalUp = b.Bool("diagonalUp") ?? false, DiagonalDown = b.Bool("diagonalDown") ?? false,
        };
        return r == CellBorder.None ? CellBorder.None : r;
    }

    private static LineKind Kind(string? s) => s switch
    {
        "thin" => LineKind.Thin, "medium" => LineKind.Medium, "dashed" => LineKind.Dashed, "dotted" => LineKind.Dotted, "thick" => LineKind.Thick, "double" => LineKind.Double, "hair" => LineKind.Hair,
        "mediumDashed" => LineKind.MediumDashed, "dashDot" => LineKind.DashDot, "mediumDashDot" => LineKind.MediumDashDot, "dashDotDot" => LineKind.DashDotDot, "mediumDashDotDot" => LineKind.MediumDashDotDot,
        "slantDashDot" => LineKind.SlantDashDot, _ => LineKind.None,
    };

    public static CellAlignment Alignment(XElem a)
    {
        var rotation = a.Int("textRotation") ?? 0;
        var r = new CellAlignment
        {
            Horizontal = a["horizontal"] switch
            {
                "left" => HorizontalAlign.Left, "center" => HorizontalAlign.Center, "right" => HorizontalAlign.Right, "fill" => HorizontalAlign.Fill, "justify" => HorizontalAlign.Justify,
                "centerContinuous" => HorizontalAlign.CenterContinuous, "distributed" => HorizontalAlign.Distributed, _ => HorizontalAlign.General,
            },
            Vertical = a["vertical"] switch { "top" => VerticalAlign.Top, "center" => VerticalAlign.Center, "justify" => VerticalAlign.Justify, "distributed" => VerticalAlign.Distributed, _ => VerticalAlign.Bottom },
            Rotation = rotation is > 90 and <= 180 ? 90 - rotation : rotation,
            Wrap = a.Bool("wrapText") ?? false, ShrinkToFit = a.Bool("shrinkToFit") ?? false, Indent = a.Int("indent") ?? 0, JustifyLastLine = a.Bool("justifyLastLine") ?? false, ReadingOrder = a.Int("readingOrder") ?? 0,
        };
        return r == CellAlignment.Default ? CellAlignment.Default : r;
    }

    public static DiffStyle Diff(XElem d)
    {
        var f = d.Child("x:font");
        bool? Flag(string name) => f?.Child(name) is { } e ? On(e) : null;
        return new DiffStyle
        {
            Bold = Flag("x:b"), Italic = Flag("x:i"), Strike = Flag("x:strike"), Underline = f?.Child("x:u") is { } u ? Underline(u) : null, FontColor = Color(f?.Child("x:color")),
            FontName = f?.Child("x:name")?["val"], FontSize = f?.Child("x:sz")?.Double("val"),
            Fill = d.Child("x:fill") is { } fill ? DiffFill(fill) : null, Border = d.Child("x:border") is { } b ? Border(b) : null,
            NumberFormat = d.Child("x:numFmt")?["formatCode"], Alignment = d.Child("x:alignment") is { } a ? Alignment(a) : null,
        };
    }

    /// <summary>In a diff a pattern fill without a type but with a color is solid.</summary>
    private static CellFill DiffFill(XElem f)
    {
        var fill = Fill(f);
        return fill is { Pattern: FillPattern.None, Gradient: null } && f.Child("x:patternFill") is { } p && p["patternType"] is null && (fill.Background.IsSet || fill.Foreground.IsSet) ? fill with { Pattern = FillPattern.Solid } : fill;
    }
}
