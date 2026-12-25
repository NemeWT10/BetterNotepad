using System.Globalization;
using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Writing;

/// <summary>
/// Turns property records back into w:rPr, w:pPr, w:tblPr… with the children in the order the schema demands; what the reader
/// kept raw ("Extra") goes to its place between them.
/// </summary>
internal sealed class PropsWriter(bool strict = false)
{
    private static readonly string[] RunOrder =
    [
        "ins", "del", "moveFrom", "moveTo", "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid",
        "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
        "eastAsianLayout", "specVanish", "oMath", "w14:glow", "w14:shadow", "w14:reflection", "w14:textOutline", "w14:textFill", "w14:scene3d", "w14:props3d", "w14:ligatures", "w14:numForm",
        "w14:numSpacing", "w14:stylisticSets", "w14:cntxtAlts", "?", "rPrChange",
    ];

    private static readonly string[] ParaOrder =
    [
        "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
        "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
        "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "?", "rPr", "sectPr", "pPrChange",
    ];

    private static readonly string[] TableOrder =
    [
        "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar",
        "tblLook", "tblCaption", "tblDescription", "?", "tblPrChange", "tblPrExChange",
    ];

    private static readonly string[] RowOrder = ["cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter", "cantSplit", "trHeight", "tblHeader", "tblCellSpacing", "jc", "hidden", "?",
        "ins", "del", "trPrChange"];

    private static readonly string[] CellOrder =
    [
        "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark", "headers", "?", "cellIns", "cellDel",
            "cellMerge", "tcPrChange",
    ];

    private static readonly string[] SectionOrder =
    [
        "headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", "formProt", "vAlign", "noEndnote",
            "titlePg",
        "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings", "?", "sectPrChange",
    ];

    private static readonly Dictionary<string[], Dictionary<string, int>> Places = new[] { RunOrder, ParaOrder, TableOrder, RowOrder, CellOrder, SectionOrder }
        .ToDictionary(o => o, o => o.Select((n, i) => (n, i)).ToDictionary(x => x.n, x => x.i, StringComparer.Ordinal));

    /// <summary>Collects children; the raw extras slip in where the schema wants them.</summary>
    private struct Children(StringBuilder to, string[] order, string? extra)
    {
        private readonly (int Place, string Raw)[] _extra = Sorted(order, extra);
        private int _next;

        private static (int Place, string Raw)[] Sorted(string[] order, string? extra) => extra is null ? []
            : [.. Fragment.Split(extra).Select(e => (Place: PlaceOf(order, e.Name.StartsWith("w:", StringComparison.Ordinal) ? e.Name[2..] : e.Name), e.Raw)).OrderBy(e => e.Place)];

        private static int PlaceOf(string[] order, string name) => Places[order].TryGetValue(name, out var i) ? i : Places[order]["?"];

        /// <summary>Is a child with this name among the raw ones (then it is not written a second time)?</summary>
        public readonly bool Has(string name)
        {
            foreach (var e in _extra)
                if (e.Place == PlaceOf(order, name)) return true;
            return false;
        }

        public StringBuilder At(string name)
        {
            if (_extra.Length == 0) return to;
            var place = PlaceOf(order, name);
            while (_next < _extra.Length && _extra[_next].Place < place) to.Append(_extra[_next++].Raw);
            return to;
        }

        public void Finish()
        {
            while (_next < _extra.Length) to.Append(_extra[_next++].Raw);
        }

        public void OnOff(string name, bool? v)
        {
            if (v is { } on) At(name).Append("<w:").Append(name).Append(on ? "/>" : " w:val=\"0\"/>");
        }

        public void Val(string name, string? v)
        {
            if (v is not null) At(name).Append("<w:").Append(name).Append(" w:val=\"").Append(XmlText.Attr(v)).Append("\"/>");
        }

        public void Val(string name, int? v)
        {
            if (v is { } n) At(name).Append("<w:").Append(name).Append(" w:val=\"").Append(CultureInfo.InvariantCulture, $"{n}").Append("\"/>");
        }
    }

    private static void Attr(StringBuilder sb, string name, string? v)
    {
        if (v is not null) sb.Append(" w:").Append(name).Append("=\"").Append(XmlText.Attr(v)).Append('"');
    }

    private static void Attr(StringBuilder sb, string name, int? v)
    {
        if (v is { } n) sb.Append(CultureInfo.InvariantCulture, $" w:{name}=\"{n}\"");
    }

    /// <summary>The element, or nothing when it would be empty.</summary>
    private static string Element(string name, StringBuilder inside) => inside.Length == 0 ? "" : inside.Insert(0, "<w:" + name + ">").Append("</w:").Append(name).Append('>').ToString();

    // ───────────── text ─────────────

    /// <summary>w:rPr, "" when nothing is set.</summary>
    public string Run(RunProps p) => ReferenceEquals(p, RunProps.Empty) ? "" : Element("rPr", RunInside(p));

    private StringBuilder RunInside(RunProps p)
    {
        var sb = new StringBuilder();
        var c = new Children(sb, RunOrder, p.Extra);
        c.Val("rStyle", p.Style);
        if (p.Fonts is { } f)
        {
            c.At("rFonts").Append("<w:rFonts");
            Attr(sb, "hint", f.Hint);
            Attr(sb, "ascii", f.Ascii);
            Attr(sb, "asciiTheme", f.AsciiTheme);
            Attr(sb, "hAnsi", f.HAnsi);
            Attr(sb, "hAnsiTheme", f.HAnsiTheme);
            Attr(sb, "eastAsia", f.EastAsia);
            Attr(sb, "eastAsiaTheme", f.EastAsiaTheme);
            Attr(sb, "cs", f.Complex);
            Attr(sb, "cstheme", f.ComplexTheme);
            sb.Append("/>");
        }
        c.OnOff("b", p.Bold);
        c.OnOff("bCs", p.BoldComplex);
        c.OnOff("i", p.Italic);
        c.OnOff("iCs", p.ItalicComplex);
        c.OnOff("caps", p.Caps);
        c.OnOff("smallCaps", p.SmallCaps);
        c.OnOff("strike", p.Strike);
        c.OnOff("dstrike", p.DoubleStrike);
        c.OnOff("outline", p.Outline);
        c.OnOff("shadow", p.Shadow);
        c.OnOff("emboss", p.Emboss);
        c.OnOff("imprint", p.Imprint);
        c.OnOff("noProof", p.NoProof);
        c.OnOff("vanish", p.Hidden);
        if (p.Color is { } color)
        {
            c.At("color").Append("<w:color");
            Color(sb, color, "val");
            sb.Append("/>");
        }
        c.Val("spacing", p.Spacing);
        c.Val("w", p.Scale);
        c.Val("kern", p.Kern);
        c.Val("position", p.Position);
        c.Val("sz", p.Size);
        c.Val("szCs", p.SizeComplex);
        c.Val("highlight", p.Highlight);
        if (p.Underline is not null || p.UnderlineColor is not null)
        {
            c.At("u").Append("<w:u");
            Attr(sb, "val", p.Underline ?? "single");
            if (p.UnderlineColor is { } uc) Color(sb, uc, "color");
            sb.Append("/>");
        }
        if (p.Border is { } b) Border(c.At("bdr"), "bdr", b);
        if (p.Shading is { } s) Shading(c.At("shd"), s);
        c.Val("vertAlign", p.VertAlign);
        c.OnOff("rtl", p.RightToLeft);
        c.OnOff("cs", p.ComplexScript);
        if (p.Lang is not null || p.LangEastAsia is not null || p.LangComplex is not null)
        {
            c.At("lang").Append("<w:lang");
            Attr(sb, "val", p.Lang);
            Attr(sb, "eastAsia", p.LangEastAsia);
            Attr(sb, "bidi", p.LangComplex);
            sb.Append("/>");
        }
        if (p.Ligatures is not null) c.At("w14:ligatures").Append("<w14:ligatures w14:val=\"").Append(XmlText.Attr(p.Ligatures)).Append("\"/>");
        c.Finish();
        return sb;
    }

    // ───────────── paragraphs ─────────────

    /// <summary>w:pPr with the mark's formatting and the section inside, "" when nothing is set.</summary>
    public string Para(ParaProps p, RunProps? mark = null, SectionProps? section = null)
    {
        if (ReferenceEquals(p, ParaProps.Empty) && section is null && (mark is null || ReferenceEquals(mark, RunProps.Empty))) return "";
        var sb = new StringBuilder();
        var c = new Children(sb, ParaOrder, p.Extra);
        c.Val("pStyle", p.Style);
        c.OnOff("keepNext", p.KeepNext);
        c.OnOff("keepLines", p.KeepLines);
        c.OnOff("pageBreakBefore", p.PageBreakBefore);
        if (p.Frame is { } f)
        {
            c.At("framePr").Append("<w:framePr");
            Attr(sb, "dropCap", f.DropCap);
            Attr(sb, "lines", f.Lines);
            Attr(sb, "w", f.Width);
            Attr(sb, "h", f.Height);
            Attr(sb, "vSpace", f.VSpace == 0 ? null : f.VSpace);
            Attr(sb, "hSpace", f.HSpace == 0 ? null : f.HSpace);
            Attr(sb, "wrap", f.Wrap);
            Attr(sb, "vAnchor", f.VAnchor);
            Attr(sb, "hAnchor", f.HAnchor);
            Attr(sb, "x", f.X);
            Attr(sb, "xAlign", f.XAlign);
            Attr(sb, "y", f.Y);
            Attr(sb, "yAlign", f.YAlign);
            Attr(sb, "hRule", f.HeightRule);
            Attr(sb, "anchorLock", f.AnchorLock ? 1 : null);
            sb.Append("/>");
        }
        c.OnOff("widowControl", p.WidowControl);
        if ((p.NumId is not null || p.NumLevel is not null) && !c.Has("numPr"))
        {
            c.At("numPr").Append("<w:numPr>");
            if (p.NumLevel is { } l) sb.Append(CultureInfo.InvariantCulture, $"<w:ilvl w:val=\"{l}\"/>");
            if (p.NumId is { } n) sb.Append(CultureInfo.InvariantCulture, $"<w:numId w:val=\"{n}\"/>");
            sb.Append("</w:numPr>");
        }
        c.OnOff("suppressLineNumbers", p.SuppressLineNumbers);
        if (p.Borders is { } b) Borders(c.At("pBdr"), "pBdr", b);
        if (p.Shading is { } shd) Shading(c.At("shd"), shd);
        if (p.Tabs is { Items.Length: > 0 } tabs)
        {
            c.At("tabs").Append("<w:tabs>");
            foreach (var t in tabs.Items)
            {
                sb.Append("<w:tab");
                Attr(sb, "val", Side(t.Kind));
                Attr(sb, "leader", t.Leader);
                Attr(sb, "pos", t.Position);
                sb.Append("/>");
            }
            sb.Append("</w:tabs>");
        }
        c.OnOff("suppressAutoHyphens", p.SuppressHyphens);
        c.OnOff("wordWrap", p.WordWrap);
        c.OnOff("autoSpaceDE", p.AutoSpaceDE);
        c.OnOff("autoSpaceDN", p.AutoSpaceDN);
        c.OnOff("bidi", p.RightToLeft);
        c.OnOff("snapToGrid", p.SnapToGrid);
        if (p.SpaceBefore is not null || p.SpaceAfter is not null || p.SpaceBeforeLines is not null || p.SpaceAfterLines is not null || p.SpaceBeforeAuto is not null || p.SpaceAfterAuto is not null
            || p.Line is not null || p.LineRule is not null)
        {
            c.At("spacing").Append("<w:spacing");
            Attr(sb, "beforeLines", p.SpaceBeforeLines);
            Attr(sb, "before", p.SpaceBefore);
            Attr(sb, "beforeAutospacing", Bit(p.SpaceBeforeAuto));
            Attr(sb, "afterLines", p.SpaceAfterLines);
            Attr(sb, "after", p.SpaceAfter);
            Attr(sb, "afterAutospacing", Bit(p.SpaceAfterAuto));
            Attr(sb, "line", p.Line);
            Attr(sb, "lineRule", p.LineRule switch { LineRule.Exact => "exact", LineRule.AtLeast => "atLeast", LineRule.Auto => "auto", _ => null });
            sb.Append("/>");
        }
        if (p.IndentStart is not null || p.IndentEnd is not null || p.IndentFirst is not null || p.IndentStartChars is not null || p.IndentEndChars is not null || p.IndentFirstChars is not null)
        {
            c.At("ind").Append("<w:ind");
            Attr(sb, strict ? "startChars" : "leftChars", p.IndentStartChars);
            Attr(sb, Start, p.IndentStart);
            Attr(sb, strict ? "endChars" : "rightChars", p.IndentEndChars);
            Attr(sb, End, p.IndentEnd);
            if (p.IndentFirstChars is { } fc) Attr(sb, fc < 0 ? "hangingChars" : "firstLineChars", Math.Abs(fc));
            if (p.IndentFirst is { } fi) Attr(sb, fi < 0 ? "hanging" : "firstLine", Math.Abs(fi));
            sb.Append("/>");
        }
        c.OnOff("contextualSpacing", p.ContextualSpacing);
        c.OnOff("mirrorIndents", p.MirrorIndents);
        c.Val("jc", Align(p.Align));
        c.Val("textDirection", p.TextDirection);
        c.Val("textAlignment", p.TextAlignment);
        c.Val("outlineLvl", p.OutlineLevel);
        if (mark is not null) c.At("rPr").Append(Run(mark));
        if (section is not null) c.At("sectPr").Append(Section(section));
        c.Finish();
        return Element("pPr", sb);
    }

    // ───────────── tables ─────────────

    /// <summary>w:tblPr (always there, a table must have it) or w:tblPrEx of a row.</summary>
    public string Table(TableProps p, string name = "tblPr")
    {
        var sb = new StringBuilder();
        var c = new Children(sb, TableOrder, p.Extra);
        c.Val("tblStyle", p.Style);
        if (p.Position is { } pos)
        {
            c.At("tblpPr").Append("<w:tblpPr");
            Attr(sb, "leftFromText", pos.LeftFromText);
            Attr(sb, "rightFromText", pos.RightFromText);
            Attr(sb, "topFromText", pos.TopFromText == 0 ? null : pos.TopFromText);
            Attr(sb, "bottomFromText", pos.BottomFromText == 0 ? null : pos.BottomFromText);
            Attr(sb, "vertAnchor", pos.VAnchor);
            Attr(sb, "horzAnchor", pos.HAnchor);
            Attr(sb, "tblpXSpec", pos.XAlign);
            if (pos.XAlign is null || pos.X != 0) Attr(sb, "tblpX", pos.X);
            Attr(sb, "tblpYSpec", pos.YAlign);
            if (pos.YAlign is null || pos.Y != 0) Attr(sb, "tblpY", pos.Y);
            sb.Append("/>");
        }
        if (p.NoOverlap is { } no) c.Val("tblOverlap", no ? "never" : "overlap");
        c.OnOff("bidiVisual", p.RightToLeft);
        c.Val("tblStyleRowBandSize", p.RowBandSize);
        c.Val("tblStyleColBandSize", p.ColumnBandSize);
        if (p.Width is { } w) Width(c.At("tblW"), "tblW", w);
        c.Val("jc", Align(p.Align));
        if (p.CellSpacing is { } sp) Width(c.At("tblCellSpacing"), "tblCellSpacing", new WWidth(sp, "dxa"));
        if (p.Indent is { } ind) Width(c.At("tblInd"), "tblInd", new WWidth(ind, "dxa"));
        if (p.Borders is { } b) Borders(c.At("tblBorders"), "tblBorders", b);
        if (p.Shading is { } s) Shading(c.At("shd"), s);
        if (p.FixedLayout is { } fixedLayout) c.At("tblLayout").Append("<w:tblLayout w:type=\"").Append(fixedLayout ? "fixed" : "autofit").Append("\"/>");
        if (p.CellMargins is { } m) Margins(c.At("tblCellMar"), "tblCellMar", m);
        if (p.Look is { } look)
        {
            c.At("tblLook").Append("<w:tblLook");
            var v = 0;
            if (look.HasFlag(TableLook.FirstRow)) v |= 0x20;
            if (look.HasFlag(TableLook.LastRow)) v |= 0x40;
            if (look.HasFlag(TableLook.FirstColumn)) v |= 0x80;
            if (look.HasFlag(TableLook.LastColumn)) v |= 0x100;
            if (look.HasFlag(TableLook.NoRowBands)) v |= 0x200;
            if (look.HasFlag(TableLook.NoColumnBands)) v |= 0x400;
            if (!strict) Attr(sb, "val", v.ToString("X4", CultureInfo.InvariantCulture));
            Attr(sb, "firstRow", look.HasFlag(TableLook.FirstRow) ? 1 : 0);
            Attr(sb, "lastRow", look.HasFlag(TableLook.LastRow) ? 1 : 0);
            Attr(sb, "firstColumn", look.HasFlag(TableLook.FirstColumn) ? 1 : 0);
            Attr(sb, "lastColumn", look.HasFlag(TableLook.LastColumn) ? 1 : 0);
            Attr(sb, "noHBand", look.HasFlag(TableLook.NoRowBands) ? 1 : 0);
            Attr(sb, "noVBand", look.HasFlag(TableLook.NoColumnBands) ? 1 : 0);
            sb.Append("/>");
        }
        c.Finish();
        return sb.Length == 0 && name != "tblPr" ? "" : "<w:" + name + ">" + sb + "</w:" + name + ">";
    }

    public static string Grid(int[] grid)
    {
        var sb = new StringBuilder("<w:tblGrid>");
        foreach (var w in grid) sb.Append(CultureInfo.InvariantCulture, $"<w:gridCol w:w=\"{w}\"/>");
        return sb.Append("</w:tblGrid>").ToString();
    }

    /// <summary>w:tblPrEx and w:trPr.</summary>
    public string Row(RowProps p)
    {
        if (ReferenceEquals(p, RowProps.Empty)) return "";
        var sb = new StringBuilder();
        var c = new Children(sb, RowOrder, p.Extra);
        if (p.GridBefore > 0) c.Val("gridBefore", p.GridBefore);
        if (p.GridAfter > 0) c.Val("gridAfter", p.GridAfter);
        if (p.WidthBefore is { } wb) Width(c.At("wBefore"), "wBefore", wb);
        if (p.WidthAfter is { } wa) Width(c.At("wAfter"), "wAfter", wa);
        c.OnOff("cantSplit", p.CantSplit);
        if (p.Height is not null || p.HeightRule != LineRule.Auto)
        {
            c.At("trHeight").Append("<w:trHeight");
            Attr(sb, "hRule", p.HeightRule switch { LineRule.Exact => "exact", LineRule.AtLeast => "atLeast", _ => null });
            Attr(sb, "val", p.Height);
            sb.Append("/>");
        }
        c.OnOff("tblHeader", p.Header);
        if (p.CellSpacing is { } sp) Width(c.At("tblCellSpacing"), "tblCellSpacing", new WWidth(sp, "dxa"));
        c.Val("jc", Align(p.Align));
        c.OnOff("hidden", p.Hidden);
        c.Finish();
        return (p.TableOverride is { } o ? Table(o, "tblPrEx") : "") + Element("trPr", sb);
    }

    public string Cell(CellProps p, string name = "tcPr")
    {
        if (ReferenceEquals(p, CellProps.Empty)) return "";
        var sb = new StringBuilder();
        var c = new Children(sb, CellOrder, p.Extra);
        if (p.Width is { } w) Width(c.At("tcW"), "tcW", w);
        if (p.Span > 1) c.Val("gridSpan", p.Span);
        if (p.Merge != VerticalMerge.None) c.At("vMerge").Append(p.Merge == VerticalMerge.Restart ? "<w:vMerge w:val=\"restart\"/>" : "<w:vMerge/>");
        if (p.Borders is { } b) Borders(c.At("tcBorders"), "tcBorders", b);
        if (p.Shading is { } s) Shading(c.At("shd"), s);
        c.OnOff("noWrap", p.NoWrap);
        if (p.Margins is { } m) Margins(c.At("tcMar"), "tcMar", m);
        c.Val("textDirection", p.TextDirection);
        c.OnOff("tcFitText", p.FitText);
        c.Val("vAlign", p.VAlign switch { CellAlign.Center => "center", CellAlign.Bottom => "bottom", CellAlign.Top => "top", _ => null });
        c.OnOff("hideMark", p.HideMark);
        c.Finish();
        return Element(name, sb);
    }

    // ───────────── sections ─────────────

    /// <summary>w:sectPr: as in the file while nobody changed it.</summary>
    public string Section(SectionProps p)
    {
        if (p.Raw is not null) return p.Raw;
        var sb = new StringBuilder();
        var c = new Children(sb, SectionOrder, p.Extra);
        foreach (var h in p.Headers.OrderBy(h => h.Footer))
            sb.Append(h.Footer ? "<w:footerReference" : "<w:headerReference").Append(" w:type=\"").Append(XmlText.Attr(h.Type)).Append("\" r:id=\"").Append(XmlText.Attr(h.RelId)).Append("\"/>");
        if (p.FootnotePr is not null) c.At("footnotePr").Append(p.FootnotePr);
        if (p.EndnotePr is not null) c.At("endnotePr").Append(p.EndnotePr);
        c.Val("type", p.Start switch
        {
            SectionStart.Continuous => "continuous", SectionStart.EvenPage => "evenPage", SectionStart.OddPage => "oddPage", SectionStart.NextColumn => "nextColumn", _ => null,
        });
        c.At("pgSz").Append("<w:pgSz");
        Attr(sb, "w", p.PageWidth);
        Attr(sb, "h", p.PageHeight);
        Attr(sb, "orient", p.Landscape ? "landscape" : null);
        sb.Append("/>");
        c.At("pgMar").Append("<w:pgMar");
        Attr(sb, "top", p.MarginTop);
        Attr(sb, "right", p.MarginRight);
        Attr(sb, "bottom", p.MarginBottom);
        Attr(sb, "left", p.MarginLeft);
        Attr(sb, "header", p.HeaderDistance);
        Attr(sb, "footer", p.FooterDistance);
        Attr(sb, "gutter", p.Gutter);
        sb.Append("/>");
        if (p.PageBorders is { } b)
        {
            c.At("pgBorders").Append("<w:pgBorders");
            Attr(sb, "display", p.PageBordersOn == "allPages" ? null : p.PageBordersOn);
            Attr(sb, "offsetFrom", p.PageBordersFrom == "text" ? null : p.PageBordersFrom);
            sb.Append('>');
            BorderSides(sb, b);
            sb.Append("</w:pgBorders>");
        }
        if (p.LineNumberEvery is not null)
        {
            c.At("lnNumType").Append("<w:lnNumType");
            Attr(sb, "countBy", p.LineNumberEvery);
            Attr(sb, "start", p.LineNumberStart == 1 ? null : p.LineNumberStart - 1); // counted from zero
            Attr(sb, "distance", p.LineNumberDistance == 0 ? null : p.LineNumberDistance);
            Attr(sb, "restart", p.LineNumberRestart);
            sb.Append("/>");
        }
        if (p.PageNumberStart is not null || p.PageNumberFormat is not null)
        {
            c.At("pgNumType").Append("<w:pgNumType");
            Attr(sb, "fmt", p.PageNumberFormat);
            Attr(sb, "start", p.PageNumberStart);
            sb.Append("/>");
        }
        c.At("cols").Append("<w:cols");
        if (p.Columns > 1 || p.ColumnSizes is not null) Attr(sb, "num", p.Columns);
        Attr(sb, "sep", p.ColumnLine ? 1 : null);
        Attr(sb, "space", p.ColumnSpace);
        if (p.ColumnSizes is { Count: > 0 } sizes)
        {
            sb.Append(" w:equalWidth=\"0\">");
            foreach (var s in sizes)
            {
                sb.Append("<w:col");
                Attr(sb, "w", s.Width);
                if (s.SpaceAfter != 0) Attr(sb, "space", s.SpaceAfter);
                sb.Append("/>");
            }
            sb.Append("</w:cols>");
        }
        else sb.Append("/>");
        c.Val("vAlign", p.VJustify ? "both" : p.VAlign switch { CellAlign.Center => "center", CellAlign.Bottom => "bottom", CellAlign.Top => "top", _ => null });
        if (p.TitlePage) c.OnOff("titlePg", true);
        c.Val("textDirection", p.TextDirection);
        if (p.RightToLeft) c.OnOff("bidi", true);
        if (p.GridType is not null || p.GridLinePitch != 0 || p.GridCharSpace != 0)
        {
            c.At("docGrid").Append("<w:docGrid");
            Attr(sb, "type", p.GridType);
            Attr(sb, "linePitch", p.GridLinePitch);
            Attr(sb, "charSpace", p.GridCharSpace == 0 ? null : p.GridCharSpace);
            sb.Append("/>");
        }
        c.Finish();
        return Element("sectPr", sb);
    }

    // ───────────── pieces ─────────────

    private string Start => strict ? "start" : "left";
    private string End => strict ? "end" : "right";

    /// <summary>Strict files say "start" and "end" where the others say "left" and "right".</summary>
    private string Side(string side) => strict ? side switch { "left" => "start", "right" => "end", _ => side } : side;

    private string? Align(ParaAlign? a) => a switch
    {
        ParaAlign.Left => Start, ParaAlign.Center => "center", ParaAlign.Right => End, ParaAlign.Justify => "both", ParaAlign.Distribute => "distribute", _ => null,
    };

    private static string? Bit(bool? b) => b is null ? null : b.Value ? "1" : "0";

    private static void Color(StringBuilder sb, WColor c, string attr)
    {
        Attr(sb, attr, c.Rgb is { } rgb ? rgb.Hex : "auto");
        Attr(sb, attr == "fill" ? "themeFill" : "themeColor", c.Theme);
        Attr(sb, attr == "fill" ? "themeFillTint" : "themeTint", c.Tint);
        Attr(sb, attr == "fill" ? "themeFillShade" : "themeShade", c.Shade);
    }

    private static void Border(StringBuilder sb, string name, WBorder b)
    {
        sb.Append("<w:").Append(name);
        Attr(sb, "val", b.Style);
        Attr(sb, "sz", b.Size);
        Attr(sb, "space", b.Space);
        Color(sb, b.Color, "color");
        Attr(sb, "shadow", b.Shadow ? 1 : null);
        sb.Append("/>");
    }

    private void Borders(StringBuilder sb, string name, WBorders b)
    {
        sb.Append("<w:").Append(name).Append('>');
        BorderSides(sb, b, name is not "pBdr");
        sb.Append("</w:").Append(name).Append('>');
    }

    private void BorderSides(StringBuilder sb, WBorders b, bool logical = false)
    {
        if (b.Top is not null) Border(sb, "top", b.Top);
        if (b.Left is not null) Border(sb, logical ? Start : "left", b.Left);
        if (b.Bottom is not null) Border(sb, "bottom", b.Bottom);
        if (b.Right is not null) Border(sb, logical ? End : "right", b.Right);
        if (b.InsideH is not null) Border(sb, "insideH", b.InsideH);
        if (b.InsideV is not null) Border(sb, "insideV", b.InsideV);
        if (b.Between is not null) Border(sb, "between", b.Between);
        if (b.Bar is not null) Border(sb, "bar", b.Bar);
        if (b.DiagonalDown is not null) Border(sb, "tl2br", b.DiagonalDown);
        if (b.DiagonalUp is not null) Border(sb, "tr2bl", b.DiagonalUp);
    }

    private static void Shading(StringBuilder sb, WShading s)
    {
        sb.Append("<w:shd");
        Attr(sb, "val", s.Pattern);
        Color(sb, s.Color, "color");
        Color(sb, s.Fill, "fill");
        sb.Append("/>");
    }

    private static void Width(StringBuilder sb, string name, WWidth w)
    {
        sb.Append("<w:").Append(name);
        Attr(sb, "w", w.Value);
        Attr(sb, "type", w.Type);
        sb.Append("/>");
    }

    private void Margins(StringBuilder sb, string name, WMargins m)
    {
        sb.Append("<w:").Append(name).Append('>');
        if (m.Top is { } t) Width(sb, "top", new WWidth(t, "dxa"));
        if (m.Left is { } l) Width(sb, Start, new WWidth(l, "dxa"));
        if (m.Bottom is { } b) Width(sb, "bottom", new WWidth(b, "dxa"));
        if (m.Right is { } r) Width(sb, End, new WWidth(r, "dxa"));
        sb.Append("</w:").Append(name).Append('>');
    }
}
