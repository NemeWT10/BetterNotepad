using System.Globalization;
using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;

namespace BetterNotepad.OpenDocument.Text;

internal sealed partial class OdtReader
{
    /// <summary>What a section of Word needs to know: the page, the columns, where the pages count from.</summary>
    private sealed record PageState(OdfMasterPage? Master, OdfMasterPage? First, XElem? Columns, int? NumberFrom, bool NewPage, bool RightToLeft);

    private readonly Dictionary<(string Master, string Which), string?> _headers = [];
    private bool _mirrored, _evenPages;
    private readonly HashSet<string> _everHeader = new(StringComparer.Ordinal);
    private string? _background;

    /// <summary>
    /// The master page with a name, and the one of the page after it: a first page that differs only in its header and footer is what Word calls
    /// a different first page.
    /// </summary>
    private (OdfMasterPage? Master, OdfMasterPage? First) MasterFor(string? name)
    {
        var master = _styles.FindMaster(name) ?? _styles.FindMaster("Standard") ?? _styles.MasterPages.FirstOrDefault();
        if (master?.Next is { } next && _styles.FindMaster(next) is { } after && !IsPairOfSides(master, after)) return (after, master);
        return (master, null);
    }

    /// <summary>A left and a right page that take turns.</summary>
    private bool IsPairOfSides(OdfMasterPage a, OdfMasterPage b) =>
        b.Next == a.Name && (_styles.FindLayout(a.LayoutName)?.Usage, _styles.FindLayout(b.LayoutName)?.Usage) is ("left", "right") or ("right", "left");

    /// <summary>Whether any page has a left side of its own: in Word that holds for the whole document.</summary>
    private void ReadPages()
    {
        foreach (var m in _styles.MasterPages)
            if (m.Text("header-left") is not null || m.Text("footer-left") is not null || m.Next is { } next && _styles.FindMaster(next) is { } other && IsPairOfSides(m, other)) _evenPages = true;
    }

    /// <summary>Do two pages leave the same room for the text?</summary>
    private bool SameArea(OdfMasterPage a, OdfMasterPage b)
    {
        var (x, y) = (_styles.FindLayout(a.LayoutName), _styles.FindLayout(b.LayoutName));
        foreach (var name in new[] { "fo:page-width", "fo:page-height", "fo:margin", "fo:margin-top", "fo:margin-bottom", "fo:margin-left", "fo:margin-right" })
            if (Math.Abs((x?.Length(name) ?? 0) - (y?.Length(name) ?? 0)) > 0.5) return false;
        return (a.Text("header") is null) == (b.Text("header") is null) && (a.Text("footer") is null) == (b.Text("footer") is null);
    }

    private string Background()
    {
        if (_background is null) return "";
        return $"<w:background w:color=\"{_background}\"/>";
    }

    private string SectionXml(PageState page)
    {
        var sb = new StringBuilder("<w:sectPr>");
        var layout = _styles.FindLayout(page.Master?.LayoutName);
        // the page after the first decides about the size; one that differs in more than its header cannot be shown
        var other = page.Master is { Next: { } next } master && _styles.FindMaster(next) is { } after && IsPairOfSides(master, after) ? after : null;
        var right = other is not null && layout?.Usage == "left" ? other : page.Master;
        var left = other is not null && right == page.Master ? other : other is not null ? page.Master : null;
        var hasFirst = page.First is not null || right?.Text("header-first") is not null || right?.Text("footer-first") is not null;
        foreach (var kind in new[] { "header", "footer" })
        {
            Reference(sb, kind, "default", right, kind);
            if (left is not null) Reference(sb, kind, "even", left, kind);
            else if (right?.Text(kind + "-left") is not null) Reference(sb, kind, "even", right, kind + "-left");
            else if (_evenPages || _everHeader.Contains(kind + "even")) Reference(sb, kind, "even", right, kind);
            if (page.First is not null) Reference(sb, kind, "first", page.First, page.First.Text(kind + "-first") is not null ? kind + "-first" : kind);
            else if (hasFirst) Reference(sb, kind, "first", right, right?.Text(kind + "-first") is not null || right?.IsOff(kind + "-first") == true ? kind + "-first" : kind);
        }
        sb.Append($"<w:type w:val=\"{(page.NewPage ? "nextPage" : "continuous")}\"/>");

        var props = layout?.Props;
        int Length(string name, double usual) => (int)Math.Round((OdfUnits.Points(props?[name]) ?? usual) * 20);
        int width = Length("fo:page-width", 595.3), height = Length("fo:page-height", 841.9);
        var turned = props?["style:print-orientation"] == "landscape" || width > height && props?["style:print-orientation"] is null;
        sb.Append($"<w:pgSz w:w=\"{width}\" w:h=\"{height}\"{(turned ? " w:orient=\"landscape\"" : "")}/>");
        double Side(string side) => OdfPageLayout.Side(props, "fo:margin", side);
        // a border runs around header, text and footer; its width and the room inside of it count too
        double Room(string side) => OdfPageLayout.Side(props, "fo:padding", side) + BorderWidth(props?["fo:border-" + side] ?? props?["fo:border"]);
        double top = Side("top"), bottom = Side("bottom");
        var hasHeader = HasText(right, left, page.First, "header");
        var hasFooter = HasText(right, left, page.First, "footer");
        double Tallest(string kind) => new[] { right?.Text(kind), left?.Text(kind), right?.Text(kind + "-left") }.Max(HeightOf);
        var header = hasHeader ? Area(layout?.HeaderProps, "bottom", Tallest("header")) : 0;
        var footer = hasFooter ? Area(layout?.FooterProps, "top", Tallest("footer")) : 0;
        int T(double points) => (int)Math.Round(points * 20);
        sb.Append($"<w:pgMar w:top=\"{T(top + header + Room("top"))}\" w:right=\"{T(Side("right") + Room("right"))}\" w:bottom=\"{T(bottom + footer + Room("bottom"))}\" w:left=\"{T(Side("left") + Room("left"))}\" "
            + $"w:header=\"{T(hasHeader ? top + Room("top") : Math.Min(top + Room("top"), 35.4))}\" w:footer=\"{T(hasFooter ? bottom + Room("bottom") : Math.Min(bottom + Room("bottom"), 35.4))}\" w:gutter=\"0\"/>");
        if (layout?.Usage == "mirrored" || left is not null) _mirrored = true;
        PageBorders(sb, props);
        if (_styles.LineNumbering is { } lines && lines.Bool("text:number-lines") != false)
            sb.Append($"<w:lnNumType w:countBy=\"{Math.Clamp(lines.Int("text:increment") ?? 5, 1, 100)}\"{(OdfUnits.Twips(lines["text:offset"]) is > 0 and var distance ? $" w:distance=\"{distance}\"" : "")} w:restart=\"{(lines.Bool("text:restart-on-page") == true ? "newPage" : "continuous")}\"/>");
        var format = props?["style:num-format"] switch { "a" => "lowerLetter", "A" => "upperLetter", "i" => "lowerRoman", "I" => "upperRoman", _ => null };
        var from = page.NumberFrom ?? (props?.Int("style:first-page-number") is { } f && _sections == 0 ? f : null);
        if (format is not null || from is not null) sb.Append($"<w:pgNumType{(format is null ? "" : $" w:fmt=\"{format}\"")}{(from is null ? "" : $" w:start=\"{from}\"")}/>");
        Columns(sb, page.Columns ?? props?.Child("style:columns"), width - T(Side("left") + Side("right") + Room("left") + Room("right")));
        if (hasFirst) sb.Append("<w:titlePg/>");
        if (props?["style:writing-mode"] is { } mode)
        {
            if (mode.StartsWith("tb", StringComparison.Ordinal)) sb.Append("<w:textDirection w:val=\"tbRl\"/>");
            if (mode.StartsWith("rl", StringComparison.Ordinal)) sb.Append("<w:bidi/>");
        }
        if (props?["style:layout-grid-mode"] is "line" or "both" && OdfUnits.Twips(props["style:layout-grid-base-height"]) is > 0 and var pitch) sb.Append($"<w:docGrid w:type=\"lines\" w:linePitch=\"{pitch}\"/>");
        if (OdfUnits.Hex(props?["fo:background-color"]) is { } color && color != "FFFFFF") _background ??= color;
        _sections++;
        return sb.Append("</w:sectPr>").ToString();
    }

    private int _sections;

    private static bool HasText(OdfMasterPage? right, OdfMasterPage? left, OdfMasterPage? first, string kind) =>
        new[] { right, left, first }.Any(m => m is not null && (m.Text(kind) ?? m.Text(kind + "-left") ?? m.Text(kind + "-first")) is not null);

    /// <summary>What a header takes: its height and the gap to the text.</summary>
    private static double Area(XElem? props, string side, double content) =>
        (OdfUnits.Points(props?["svg:height"]) ?? Math.Max(OdfUnits.Points(props?["fo:min-height"]) ?? 0, content)) + OdfPageLayout.Side(props, "fo:margin", side);

    /// <summary>
    /// About how high a header is: most files only say "at least nothing". Word wants to know where the text begins, so its lines are counted, each
    /// as one of the paper; tables and pictures count with their own sizes.
    /// </summary>
    private double HeightOf(XElem? header)
    {
        double sum = 0;
        foreach (var e in header?.Children ?? [])
        {
            if (e.Name is "text:p" or "text:h")
            {
                var style = _styles.Find("paragraph", e["text:style-name"], OdfScope.Styles);
                double Side(string what, string side) => OdfUnits.Points(_styles.GetSide(style, ParaGroup, what, side)) ?? 0;
                var line = (_styles.FontSize(style) ?? 12) * 1.15 * (OdfUnits.Percent(_styles.Get(style, ParaGroup, "fo:line-height")) ?? 1);
                var tallest = e.Descendants().Where(d => d.Name == "draw:frame" && d["text:anchor-type"] == "as-char").Select(d => OdfUnits.Points(d["svg:height"]) ?? 0).Append(0).Max();
                var lines = 1 + e.Descendants().Count(d => d.Name == "text:line-break");
                var rules = new[] { "top", "bottom" }.Sum(s => Side("fo:padding", s) + BorderWidth(_styles.GetSide(style, ParaGroup, "fo:border", s)));
                sum += Math.Max(line, tallest) + (lines - 1) * line + Side("fo:margin", "top") + Side("fo:margin", "bottom") + (_styles.GetSide(style, ParaGroup, "fo:border", "bottom") is null or "none" && _styles.GetSide(style, ParaGroup, "fo:border", "top") is null or "none" ? 0 : rules);
            }
            else if (e.Name == "table:table") sum += e.Descendants().Where(r => r.Name == "table:table-row").Sum(r => r.Children.Count == 0 ? 0 : r.Children.Max(HeightOf) + 4);
            else if (e.Name is "text:list" or "text:list-item" or "text:section") sum += HeightOf(e);
        }
        return Math.Min(sum, 400);
    }

    private static void PageBorders(StringBuilder sb, XElem? props)
    {
        if (props is null) return;
        var sides = new StringBuilder();
        string[] all = ["top", "left", "bottom", "right"];
        // Word measures from the edge of the paper as long as that is no more than 31 points
        var fromPage = all.All(s => OdfPageLayout.Side(props, "fo:margin", s) <= 31);
        foreach (var side in all)
            if (OdtProps.Border(side, props["fo:border-" + side] ?? props["fo:border"], props["style:border-line-width-" + side] ?? props["style:border-line-width"], OdfPageLayout.Side(props, fromPage ? "fo:margin" : "fo:padding", side)) is { } b) sides.Append(b);
        if (sides.Length > 0) sb.Append($"<w:pgBorders w:offsetFrom=\"{(fromPage ? "page" : "text")}\">").Append(sides).Append("</w:pgBorders>");
    }

    private static double BorderWidth(string? border) => border is null or "none" ? 0 : border.Split(' ').Select(OdfUnits.Points).FirstOrDefault(p => p is not null) ?? 0;

    private static int ColumnCount(XElem? columns) => Math.Clamp(columns?.Int("fo:column-count") ?? 1, 1, 45);

    private static void Columns(StringBuilder sb, XElem? columns, int width)
    {
        var count = ColumnCount(columns);
        if (count == 1)
        {
            sb.Append("<w:cols w:space=\"708\"/>");
            return;
        }
        var line = columns!.Child("style:column-sep") is { } sep && sep["style:style"] != "none" ? " w:sep=\"1\"" : "";
        var own = columns.ChildrenNamed("style:column").ToList();
        if (columns["fo:column-gap"] is { } gap && own.Count != count)
        {
            sb.Append($"<w:cols w:num=\"{count}\"{line} w:space=\"{OdfUnits.Twips(gap) ?? 0}\"/>");
            return;
        }
        if (own.Count != count)
        {
            sb.Append($"<w:cols w:num=\"{count}\"{line} w:space=\"0\"/>");
            return;
        }
        // widths are shares of the whole, each with its part of the gaps inside
        var shares = own.Select(c => OdfUnits.Number(c["style:rel-width"]?.TrimEnd('*')) ?? 1).ToArray();
        var starts = own.Select(c => OdfUnits.Twips(c["fo:start-indent"]) ?? 0).ToArray();
        var ends = own.Select(c => OdfUnits.Twips(c["fo:end-indent"]) ?? 0).ToArray();
        var sum = Math.Max(1e-6, shares.Sum());
        var widths = shares.Select((s, i) => (int)Math.Round(width * s / sum) - starts[i] - ends[i]).ToArray();
        var gaps = Enumerable.Range(0, count - 1).Select(i => ends[i] + starts[i + 1]).ToArray();
        if (widths.Max() - widths.Min() <= 4 && gaps.Max() - gaps.Min() <= 2)
        {
            sb.Append($"<w:cols w:num=\"{count}\"{line} w:space=\"{gaps[0]}\"/>");
            return;
        }
        sb.Append($"<w:cols w:num=\"{count}\"{line} w:space=\"{gaps[0]}\" w:equalWidth=\"0\">");
        for (var i = 0; i < count; i++) sb.Append($"<w:col w:w=\"{Math.Max(1, widths[i])}\"{(i < count - 1 ? $" w:space=\"{gaps[i]}\"" : "")}/>");
        sb.Append("</w:cols>");
    }

    /// <summary>Links a header. One that a page does not have is written empty when a section before has it: Word would go on showing that one.</summary>
    private void Reference(StringBuilder sb, string kind, string type, OdfMasterPage? master, string which)
    {
        var key = kind + type;
        var part = HeaderPart(kind, master, which);
        if (part is null && !_everHeader.Contains(key) && !(type != "default" && _everHeader.Contains(kind + "default"))) return;
        part ??= EmptyHeader(kind);
        _everHeader.Add(key);
        sb.Append($"<w:{kind}Reference w:type=\"{type}\" r:id=\"{_package.AddRel(Main, kind, part)}\"/>");
    }

    private string? HeaderPart(string kind, OdfMasterPage? master, string which)
    {
        if (master?.Text(which) is not { } text) return null;
        var key = (master.Name, which);
        if (_headers.TryGetValue(key, out var part)) return part;
        part = $"word/{kind}{_headers.Values.Distinct().Count() + 1}.xml";
        _headers[key] = part;
        var story = new Story(this, part, OdfScope.Styles, StoryPlace.Header);
        story.Blocks(text);
        story.Finish();
        // left, right and first pages often say the same
        if (_package.RelsOf(part).Count == 0)
        {
            if (_headerTexts.TryGetValue(kind + story.Xml, out var same)) return _headers[key] = same;
            _headerTexts[kind + story.Xml] = part;
        }
        WriteHeader(part, kind, story.Xml);
        return part;
    }

    private readonly Dictionary<string, string> _headerTexts = new(StringComparer.Ordinal);

    private string EmptyHeader(string kind)
    {
        if (_headers.TryGetValue(("", kind), out var part)) return part!;
        _headers[("", kind)] = part = $"word/{kind}{_headers.Values.Distinct().Count() + 1}.xml";
        WriteHeader(part, kind, "<w:p/>");
        return part;
    }

    private void WriteHeader(string part, string kind, string inside)
    {
        var root = kind == "header" ? "hdr" : "ftr";
        _package.SetText(part, $"{Head}<w:{root} {Names}>{inside}</w:{root}>", Type + kind + "+xml");
    }
}
