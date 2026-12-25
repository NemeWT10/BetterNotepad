using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Reading;

/// <summary>Reads w:rPr, w:pPr, w:tblPr… into property records. Children it does not know go to "Extra" as raw XML.</summary>
internal sealed class PropsReader(PartText part, PropPool pool)
{
    public string Raw(XElem e) => part.Cut(e);

    private void Keep(ref StringBuilder? extra, XElem e) => (extra ??= new StringBuilder()).Append(part.Cut(e));

    // ───────────── text ─────────────

    public RunProps Run(XElem? e)
    {
        if (e is null || e.Children.Count == 0) return RunProps.Empty;
        string? style = null, underline = null, highlight = null, vert = null, lig = null, lang = null, langEa = null, langCs = null;
        WFonts? fonts = null;
        bool? b = null, i = null, bCs = null, iCs = null, strike = null, dstrike = null, caps = null, small = null, hidden = null, outline = null, shadow = null, emboss = null, imprint = null,
            rtl = null, cs = null, noProof = null;
        WColor? color = null, ulColor = null;
        int? size = null, sizeCs = null, position = null, spacing = null, scale = null, kern = null;
        WShading? shd = null;
        WBorder? border = null;
        StringBuilder? extra = null;
        foreach (var c in e.Children)
        {
            switch (c.Name)
            {
                case "w:rStyle": style = c["w:val"]; break;
                case "w:rFonts":
                    fonts = new WFonts
                    {
                        Ascii = c["w:ascii"], HAnsi = c["w:hAnsi"], EastAsia = c["w:eastAsia"], Complex = c["w:cs"], AsciiTheme = c["w:asciiTheme"], HAnsiTheme = c["w:hAnsiTheme"],
                        EastAsiaTheme = c["w:eastAsiaTheme"], ComplexTheme = c["w:cstheme"], Hint = c["w:hint"],
                    };
                    break;
                case "w:b": b = On(c); break;
                case "w:bCs": bCs = On(c); break;
                case "w:i": i = On(c); break;
                case "w:iCs": iCs = On(c); break;
                case "w:caps": caps = On(c); break;
                case "w:smallCaps": small = On(c); break;
                case "w:strike": strike = On(c); break;
                case "w:dstrike": dstrike = On(c); break;
                case "w:outline": outline = On(c); break;
                case "w:shadow": shadow = On(c); break;
                case "w:emboss": emboss = On(c); break;
                case "w:imprint": imprint = On(c); break;
                case "w:noProof": noProof = On(c); break;
                case "w:vanish": hidden = On(c); break;
                case "w:color": color = Color(c, "w:val"); break;
                case "w:spacing": spacing = c.Int("w:val"); break;
                case "w:w": scale = XElem.ParseInt(c["w:val"]?.TrimEnd('%')); break;
                case "w:kern": kern = c.Int("w:val"); break;
                case "w:position": position = c.Int("w:val"); break;
                case "w:sz": size = c.Int("w:val"); break;
                case "w:szCs": sizeCs = c.Int("w:val"); break;
                case "w:highlight": highlight = c["w:val"]; break;
                case "w:u":
                    underline = c["w:val"] ?? "single";
                    if (c["w:color"] is not null || c["w:themeColor"] is not null) ulColor = Color(c, "w:color");
                    break;
                case "w:bdr": border = Border(c); break;
                case "w:shd": shd = Shading(c); break;
                case "w:vertAlign": vert = c["w:val"]; break;
                case "w:rtl": rtl = On(c); break;
                case "w:cs": cs = On(c); break;
                case "w:lang": lang = c["w:val"]; langEa = c["w:eastAsia"]; langCs = c["w:bidi"]; break;
                case "w14:ligatures": lig = c["w14:val"]; break;
                default: Keep(ref extra, c); break;
            }
        }
        return pool.Share(new RunProps
        {
            Style = style, Fonts = fonts, Bold = b, Italic = i, BoldComplex = bCs, ItalicComplex = iCs, Underline = underline, UnderlineColor = ulColor, Strike = strike,
            DoubleStrike = dstrike, Caps = caps, SmallCaps = small, Hidden = hidden, Outline = outline, Shadow = shadow, Emboss = emboss, Imprint = imprint, Color = color,
            Size = size, SizeComplex = sizeCs, Highlight = highlight, Shading = shd, Border = border, VertAlign = vert, Position = position, Spacing = spacing, Scale = scale,
            Kern = kern, Ligatures = lig, RightToLeft = rtl, ComplexScript = cs, NoProof = noProof, Lang = lang, LangEastAsia = langEa, LangComplex = langCs, Extra = extra?.ToString(),
        });
    }

    // ───────────── paragraphs ─────────────

    /// <summary>w:pPr without the mark's formatting (w:rPr) and the section (w:sectPr), which the caller reads.</summary>
    public ParaProps Para(XElem? e)
    {
        if (e is null || e.Children.Count == 0) return ParaProps.Empty;
        string? style = null, textAlign = null, textDir = null;
        ParaAlign? align = null;
        int? start = null, end = null, first = null, startC = null, endC = null, firstC = null, before = null, after = null, beforeL = null, afterL = null, line = null, outline = null, numId = null, level = null;
        LineRule? rule = null;
        bool? beforeA = null, afterA = null, keepNext = null, keepLines = null, pageBreak = null, widow = null, contextual = null, noNumbers = null, noHyphens = null, grid = null, bidi = null, mirror = null,
            wordWrap = null, spaceDe = null, spaceDn = null;
        TabStops? tabs = null;
        WBorders? borders = null;
        WShading? shd = null;
        FrameProps? frame = null;
        StringBuilder? extra = null;
        foreach (var c in e.Children)
        {
            switch (c.Name)
            {
                case "w:rPr" or "w:sectPr": break;
                case "w:pStyle": style = c["w:val"]; break;
                case "w:keepNext": keepNext = On(c); break;
                case "w:keepLines": keepLines = On(c); break;
                case "w:pageBreakBefore": pageBreak = On(c); break;
                case "w:widowControl": widow = On(c); break;
                case "w:contextualSpacing": contextual = On(c); break;
                case "w:suppressLineNumbers": noNumbers = On(c); break;
                case "w:suppressAutoHyphens": noHyphens = On(c); break;
                case "w:snapToGrid": grid = On(c); break;
                case "w:bidi": bidi = On(c); break;
                case "w:mirrorIndents": mirror = On(c); break;
                case "w:wordWrap": wordWrap = On(c); break;
                case "w:autoSpaceDE": spaceDe = On(c); break;
                case "w:autoSpaceDN": spaceDn = On(c); break;
                case "w:outlineLvl": outline = c.Int("w:val"); break;
                case "w:textAlignment": textAlign = c["w:val"]; break;
                case "w:textDirection": textDir = c["w:val"]; break;
                case "w:jc": align = Align(c["w:val"]); break;
                case "w:shd": shd = Shading(c); break;
                case "w:pBdr": borders = Borders(c); break;
                case "w:numPr":
                    numId = c.IntVal("w:numId");
                    level = c.IntVal("w:ilvl");
                    if (c.Children.Any(x => x.Name is not ("w:numId" or "w:ilvl"))) goto default;
                    break;
                case "w:ind":
                    start = c.Int("w:start") ?? c.Int("w:left");
                    end = c.Int("w:end") ?? c.Int("w:right");
                    first = c.Int("w:hanging") is { } h ? -h : c.Int("w:firstLine");
                    startC = c.Int("w:startChars") ?? c.Int("w:leftChars");
                    endC = c.Int("w:endChars") ?? c.Int("w:rightChars");
                    firstC = c.Int("w:hangingChars") is { } hc ? -hc : c.Int("w:firstLineChars");
                    break;
                case "w:spacing":
                    before = c.Int("w:before");
                    after = c.Int("w:after");
                    beforeL = c.Int("w:beforeLines");
                    afterL = c.Int("w:afterLines");
                    beforeA = c.Bool("w:beforeAutospacing");
                    afterA = c.Bool("w:afterAutospacing");
                    line = c.Int("w:line");
                    rule = c["w:lineRule"] switch { "exact" => LineRule.Exact, "atLeast" => LineRule.AtLeast, "auto" => LineRule.Auto, _ => null };
                    break;
                case "w:tabs":
                    tabs = pool.Share(new TabStops([.. c.ChildrenNamed("w:tab").Select(t => new TabStop(t.Int("w:pos") ?? 0,
                        t["w:val"] switch { "start" => "left", "end" => "right", { } v => v, _ => "left" }, t["w:leader"] is "none" ? null : t["w:leader"])).OrderBy(t => t.Position)]));
                    break;
                case "w:framePr": frame = Frame(c); break;
                default: Keep(ref extra, c); break;
            }
        }
        return pool.Share(new ParaProps
        {
            Style = style, Align = align, IndentStart = start, IndentEnd = end, IndentFirst = first, IndentStartChars = startC, IndentEndChars = endC, IndentFirstChars = firstC,
            SpaceBefore = before, SpaceAfter = after, SpaceBeforeLines = beforeL, SpaceAfterLines = afterL, SpaceBeforeAuto = beforeA, SpaceAfterAuto = afterA, Line = line, LineRule = rule,
            KeepNext = keepNext, KeepLines = keepLines, PageBreakBefore = pageBreak, WidowControl = widow, ContextualSpacing = contextual, SuppressLineNumbers = noNumbers,
            SuppressHyphens = noHyphens, SnapToGrid = grid, RightToLeft = bidi, MirrorIndents = mirror, WordWrap = wordWrap, AutoSpaceDE = spaceDe, AutoSpaceDN = spaceDn,
            OutlineLevel = outline, NumId = numId, NumLevel = level, Tabs = tabs, Borders = borders, Shading = shd, TextAlignment = textAlign, TextDirection = textDir, Frame = frame,
            Extra = extra?.ToString(),
        });
    }

    private static FrameProps Frame(XElem c) => new()
    {
        DropCap = c["w:dropCap"] is "none" ? null : c["w:dropCap"], Lines = c.Int("w:lines"), Width = c.Int("w:w"), Height = c.Int("w:h"), HeightRule = c["w:hRule"],
        HSpace = c.Int("w:hSpace") ?? 0, VSpace = c.Int("w:vSpace") ?? 0, Wrap = c["w:wrap"], HAnchor = c["w:hAnchor"], VAnchor = c["w:vAnchor"], X = c.Int("w:x"), XAlign = c["w:xAlign"],
        Y = c.Int("w:y"), YAlign = c["w:yAlign"], AnchorLock = c.Bool("w:anchorLock") ?? false,
    };

    // ───────────── tables ─────────────

    public TableProps Table(XElem? e)
    {
        if (e is null || e.Children.Count == 0) return TableProps.Empty;
        var p = TableProps.Empty;
        StringBuilder? extra = null;
        foreach (var c in e.Children)
        {
            switch (c.Name)
            {
                case "w:tblStyle": p = p with { Style = c["w:val"] }; break;
                case "w:tblW": p = p with { Width = Width(c) }; break;
                case "w:jc": p = p with { Align = Align(c["w:val"]) }; break;
                case "w:tblInd": p = p with { Indent = c["w:type"] is "dxa" or null ? c.Int("w:w") : 0 }; break;
                case "w:tblCellSpacing": p = p with { CellSpacing = c.Int("w:w") }; break;
                case "w:tblBorders": p = p with { Borders = Borders(c) }; break;
                case "w:shd": p = p with { Shading = Shading(c) }; break;
                case "w:tblCellMar": p = p with { CellMargins = Margins(c) }; break;
                case "w:tblLayout": p = p with { FixedLayout = c["w:type"] == "fixed" }; break;
                case "w:bidiVisual": p = p with { RightToLeft = On(c) }; break;
                case "w:tblOverlap": p = p with { NoOverlap = c["w:val"] == "never" }; break;
                case "w:tblStyleRowBandSize": p = p with { RowBandSize = c.Int("w:val") }; break;
                case "w:tblStyleColBandSize": p = p with { ColumnBandSize = c.Int("w:val") }; break;
                case "w:tblLook": p = p with { Look = Look(c) }; break;
                case "w:tblpPr":
                    p = p with
                    {
                        Position = new TablePosition
                        {
                            LeftFromText = c.Int("w:leftFromText") ?? 0, RightFromText = c.Int("w:rightFromText") ?? 0, TopFromText = c.Int("w:topFromText") ?? 0,
                            BottomFromText = c.Int("w:bottomFromText") ?? 0, HAnchor = c["w:horzAnchor"] ?? "margin", VAnchor = c["w:vertAnchor"] ?? "page",
                            X = c.Int("w:tblpX") ?? 0, XAlign = c["w:tblpXSpec"], Y = c.Int("w:tblpY") ?? 0, YAlign = c["w:tblpYSpec"],
                        },
                    };
                    break;
                default: Keep(ref extra, c); break;
            }
        }
        return pool.Share(extra is null ? p : p with { Extra = extra.ToString() });
    }

    private static TableLook Look(XElem c)
    {
        var l = TableLook.None;
        if (c["w:firstRow"] is not null || c["w:noHBand"] is not null)
        {
            if (c.Bool("w:firstRow") == true) l |= TableLook.FirstRow;
            if (c.Bool("w:lastRow") == true) l |= TableLook.LastRow;
            if (c.Bool("w:firstColumn") == true) l |= TableLook.FirstColumn;
            if (c.Bool("w:lastColumn") == true) l |= TableLook.LastColumn;
            if (c.Bool("w:noHBand") == true) l |= TableLook.NoRowBands;
            if (c.Bool("w:noVBand") == true) l |= TableLook.NoColumnBands;
            return l;
        }
        if (!int.TryParse(c["w:val"], System.Globalization.NumberStyles.AllowHexSpecifier, System.Globalization.CultureInfo.InvariantCulture, out var v)) return l;
        if ((v & 0x20) != 0) l |= TableLook.FirstRow;
        if ((v & 0x40) != 0) l |= TableLook.LastRow;
        if ((v & 0x80) != 0) l |= TableLook.FirstColumn;
        if ((v & 0x100) != 0) l |= TableLook.LastColumn;
        if ((v & 0x200) != 0) l |= TableLook.NoRowBands;
        if ((v & 0x400) != 0) l |= TableLook.NoColumnBands;
        return l;
    }

    public RowProps Row(XElem? e, XElem? exceptions = null)
    {
        if (e is null && exceptions is null) return RowProps.Empty;
        var p = RowProps.Empty;
        StringBuilder? extra = null;
        foreach (var c in e?.Children ?? [])
        {
            switch (c.Name)
            {
                case "w:trHeight":
                    p = p with { Height = c.Int("w:val"), HeightRule = c["w:hRule"] switch { "exact" => LineRule.Exact, "atLeast" => LineRule.AtLeast, _ => LineRule.Auto } };
                    break;
                case "w:cantSplit": p = p with { CantSplit = On(c) }; break;
                case "w:tblHeader": p = p with { Header = On(c) }; break;
                case "w:gridBefore": p = p with { GridBefore = c.Int("w:val") ?? 0 }; break;
                case "w:gridAfter": p = p with { GridAfter = c.Int("w:val") ?? 0 }; break;
                case "w:wBefore": p = p with { WidthBefore = Width(c) }; break;
                case "w:wAfter": p = p with { WidthAfter = Width(c) }; break;
                case "w:jc": p = p with { Align = Align(c["w:val"]) }; break;
                case "w:tblCellSpacing": p = p with { CellSpacing = c.Int("w:w") }; break;
                case "w:hidden": p = p with { Hidden = On(c) }; break;
                default: Keep(ref extra, c); break;
            }
        }
        if (exceptions is not null) p = p with { TableOverride = Table(exceptions) };
        return pool.Share(extra is null ? p : p with { Extra = extra.ToString() });
    }

    public CellProps Cell(XElem? e)
    {
        if (e is null || e.Children.Count == 0) return CellProps.Empty;
        var p = CellProps.Empty;
        StringBuilder? extra = null;
        foreach (var c in e.Children)
        {
            switch (c.Name)
            {
                case "w:tcW": p = p with { Width = Width(c) }; break;
                case "w:gridSpan": p = p with { Span = Math.Max(1, c.Int("w:val") ?? 1) }; break;
                case "w:vMerge": p = p with { Merge = c["w:val"] == "restart" ? VerticalMerge.Restart : VerticalMerge.Continue }; break;
                case "w:tcBorders": p = p with { Borders = Borders(c) }; break;
                case "w:shd": p = p with { Shading = Shading(c) }; break;
                case "w:tcMar": p = p with { Margins = Margins(c) }; break;
                case "w:vAlign": p = p with { VAlign = VAlign(c["w:val"]) }; break;
                case "w:textDirection": p = p with { TextDirection = c["w:val"] }; break;
                case "w:noWrap": p = p with { NoWrap = On(c) }; break;
                case "w:tcFitText": p = p with { FitText = On(c) }; break;
                case "w:hideMark": p = p with { HideMark = On(c) }; break;
                default: Keep(ref extra, c); break;
            }
        }
        return pool.Share(extra is null ? p : p with { Extra = extra.ToString() });
    }

    // ───────────── sections ─────────────

    public SectionProps Section(XElem e)
    {
        var p = new SectionProps { Raw = Raw(e) };
        var headers = new List<HeaderRef>();
        StringBuilder? extra = null;
        foreach (var c in e.Children)
        {
            switch (c.Name)
            {
                case "w:headerReference" or "w:footerReference":
                    if (c["r:id"] is { } id) headers.Add(new HeaderRef(c.Name == "w:footerReference", c["w:type"] ?? "default", id));
                    break;
                case "w:type":
                    p = p with
                    {
                        Start = c["w:val"] switch
                        {
                            "continuous" => SectionStart.Continuous, "evenPage" => SectionStart.EvenPage, "oddPage" => SectionStart.OddPage, "nextColumn" => SectionStart.NextColumn, _ => SectionStart.NextPage,
                        },
                    };
                    break;
                case "w:pgSz":
                    p = p with { PageWidth = c.Int("w:w") ?? p.PageWidth, PageHeight = c.Int("w:h") ?? p.PageHeight, Landscape = c["w:orient"] == "landscape" };
                    break;
                case "w:pgMar":
                    p = p with
                    {
                        MarginTop = c.Int("w:top") ?? p.MarginTop, MarginBottom = c.Int("w:bottom") ?? p.MarginBottom, MarginLeft = c.Int("w:left") ?? c.Int("w:start") ?? p.MarginLeft,
                        MarginRight = c.Int("w:right") ?? c.Int("w:end") ?? p.MarginRight, HeaderDistance = c.Int("w:header") ?? p.HeaderDistance,
                        FooterDistance = c.Int("w:footer") ?? p.FooterDistance, Gutter = c.Int("w:gutter") ?? 0,
                    };
                    break;
                case "w:cols":
                {
                    var sizes = c.ChildrenNamed("w:col").Select(x => new ColumnSize(x.Int("w:w") ?? 0, x.Int("w:space") ?? 0)).ToArray();
                    var equal = c.Bool("w:equalWidth") ?? sizes.Length == 0;
                    p = p with
                    {
                        Columns = Math.Clamp(!equal && sizes.Length > 0 ? sizes.Length : c.Int("w:num") ?? 1, 1, 45), ColumnSpace = c.Int("w:space") ?? 720, ColumnLine = c.Bool("w:sep") ?? false,
                        ColumnSizes = !equal && sizes.Length > 0 ? sizes : null,
                    };
                    break;
                }
                case "w:titlePg": p = p with { TitlePage = On(c) }; break;
                case "w:pgNumType": p = p with { PageNumberStart = c.Int("w:start"), PageNumberFormat = c["w:fmt"] }; break;
                case "w:pgBorders":
                    p = p with { PageBorders = Borders(c), PageBordersFrom = c["w:offsetFrom"] ?? "text", PageBordersOn = c["w:display"] ?? "allPages" };
                    break;
                case "w:vAlign": p = p with { VAlign = VAlign(c["w:val"]), VJustify = c["w:val"] == "both" }; break;
                case "w:docGrid":
                    p = p with { GridType = c["w:type"] is "default" ? null : c["w:type"], GridLinePitch = c.Int("w:linePitch") ?? 0, GridCharSpace = c.Int("w:charSpace") ?? 0 };
                    break;
                case "w:lnNumType":
                    p = p with
                    {
                        LineNumberEvery = c.Int("w:countBy"), LineNumberStart = (c.Int("w:start") ?? 0) + 1, LineNumberDistance = c.Int("w:distance") ?? 0, LineNumberRestart = c["w:restart"],
                    };
                    break;
                case "w:bidi": p = p with { RightToLeft = On(c) }; break;
                case "w:textDirection": p = p with { TextDirection = c["w:val"] }; break;
                case "w:footnotePr": p = p with { FootnotePr = Raw(c) }; break;
                case "w:endnotePr": p = p with { EndnotePr = Raw(c) }; break;
                default: Keep(ref extra, c); break;
            }
        }
        return p with { Headers = headers, Extra = extra?.ToString() };
    }

    // ───────────── pieces ─────────────

    private static bool On(XElem c) => c.Bool("w:val") ?? true;

    internal static WColor Color(XElem c, string attr)
    {
        var v = c[attr];
        return new WColor(v is null or "auto", Rgba.Parse(v), attr == "w:fill" ? c["w:themeFill"] : c["w:themeColor"], attr == "w:fill" ? c["w:themeFillTint"] : c["w:themeTint"],
            attr == "w:fill" ? c["w:themeFillShade"] : c["w:themeShade"]);
    }

    private static WBorder Border(XElem c) => new(c["w:val"] ?? "single", Color(c, "w:color"), c.Int("w:sz") ?? 4, c.Int("w:space") ?? 0, c.Bool("w:shadow") ?? false);

    private WBorders Borders(XElem c)
    {
        var b = new WBorders();
        foreach (var x in c.Children)
        {
            var v = Border(x);
            b = x.Local switch
            {
                "top" => b with { Top = v }, "left" or "start" => b with { Left = v }, "bottom" => b with { Bottom = v }, "right" or "end" => b with { Right = v },
                "between" => b with { Between = v }, "bar" => b with { Bar = v }, "insideH" => b with { InsideH = v }, "insideV" => b with { InsideV = v },
                "tl2br" => b with { DiagonalDown = v }, "tr2bl" => b with { DiagonalUp = v }, _ => b,
            };
        }
        return pool.Share(b);
    }

    private static WShading Shading(XElem c) => new(c["w:val"] ?? "clear", Color(c, "w:color"), Color(c, "w:fill"));

    private static WMargins Margins(XElem c)
    {
        return new WMargins(Side("w:top"), Side("w:left") ?? Side("w:start"), Side("w:bottom"), Side("w:right") ?? Side("w:end"));

        int? Side(string name) => c.Child(name)?.Int("w:w");
    }

    private static WWidth Width(XElem c)
    {
        var v = c["w:w"];
        if (v is not null && v.EndsWith('%') && double.TryParse(v.AsSpan(0, v.Length - 1), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var pct))
            return new WWidth((int)Math.Round(pct * 50), "pct");
        return new WWidth(XElem.ParseInt(v) ?? 0, c["w:type"] ?? "dxa");
    }

    private static CellAlign VAlign(string? v) => v switch { "center" => CellAlign.Center, "bottom" => CellAlign.Bottom, _ => CellAlign.Top };

    public static ParaAlign Align(string? v) => v switch
    {
        "center" => ParaAlign.Center, "right" or "end" => ParaAlign.Right, "both" or "lowKashida" or "mediumKashida" or "highKashida" => ParaAlign.Justify,
        "distribute" or "thaiDistribute" => ParaAlign.Distribute, _ => ParaAlign.Left,
    };
}
