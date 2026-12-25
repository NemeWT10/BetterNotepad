using System.Globalization;
using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;

namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>How a sheet is printed: page layout and master page → margins, scale, header and footer.</summary>
internal sealed class OdsPage
{
    /// <summary>Papers by their number, in millimetres.</summary>
    internal static readonly (int Id, double Width, double Height)[] Papers =
    [
        (9, 210, 297), (1, 215.9, 279.4), (5, 215.9, 355.6), (8, 297, 420), (11, 148, 210), (7, 184.2, 266.7), (3, 279.4, 431.8), (12, 257, 364), (13, 182, 257), (70, 105, 148), (66, 420, 594), (28, 162, 229), (27, 110, 220), (20, 104.8, 241.3),
    ];

    private readonly OdfStyles _styles;
    private readonly string _normalSize;
    private readonly OdfPageLayout? _layout;
    private readonly OdfMasterPage? _master;

    public OdsPage(OdsReader book, OdfStyle? table)
    {
        _styles = book.Styles;
        _normalSize = "&" + Math.Clamp((int)Math.Round(book.CellStyles.NormalFont.Size), 1, 409).ToString(CultureInfo.InvariantCulture);
        _master = _styles.FindMaster(table?.MasterPage ?? "Default") ?? _styles.MasterPages.FirstOrDefault();
        _layout = _styles.FindLayout(_master?.LayoutName);
    }

    private string? this[string attribute] => _layout?.Props?[attribute];

    private static int? Pages(string? s) => int.TryParse(s, NumberStyles.None, CultureInfo.InvariantCulture, out var n) ? Math.Min(n, 32767) : null;

    private (int? Wide, int? High) Fit => (Pages(this["style:scale-to-X"] ?? this["loext:scale-to-X"]), Pages(this["style:scale-to-Y"] ?? this["loext:scale-to-Y"]));

    public bool FitsPages => Fit is var (x, y) && (x ?? y) is not null || Pages(this["style:scale-to-pages"]) is > 0;

    /// <summary>A picture in the header or footer, which is not taken over.</summary>
    public bool HeaderPicture { get; private set; }

    public string ToXml()
    {
        if (_layout is null) return "";
        static string Inch(double points) => (Math.Max(0, points) / 72).ToString("0.######", CultureInfo.InvariantCulture);
        var props = _layout.Props;
        double Side(string side) => OdfPageLayout.Side(props, "fo:margin", side);
        double top = Side("top"), bottom = Side("bottom"), header = 0.3 * 72, footer = 0.3 * 72;
        if (IsOn("header"))
        {
            header = top;
            top += Room(_layout.HeaderProps, "bottom");
        }
        if (IsOn("footer"))
        {
            footer = bottom;
            bottom += Room(_layout.FooterProps, "top");
        }
        var print = this["style:print"] ?? "";
        var options = (this["style:table-centering"] is "horizontal" or "both" ? " horizontalCentered=\"1\"" : "") + (this["style:table-centering"] is "vertical" or "both" ? " verticalCentered=\"1\"" : "") + (Has("headers") ? " headings=\"1\"" : "") + (Has("grid") ? " gridLines=\"1\"" : "");
        var sb = new StringBuilder(options.Length == 0 ? "" : $"<printOptions{options}/>");
        sb.Append($"<pageMargins left=\"{Inch(Side("left"))}\" right=\"{Inch(Side("right"))}\" top=\"{Inch(top)}\" bottom=\"{Inch(bottom)}\" header=\"{Inch(header)}\" footer=\"{Inch(footer)}\"/>");
        var setup = new StringBuilder();
        double? width = _layout.Length("fo:page-width"), height = _layout.Length("fo:page-height");
        var landscape = this["style:print-orientation"] is { } o ? o == "landscape" : width > height;
        if (width is { } w && height is { } h)
        {
            double small = Math.Min(w, h) * 25.4 / 72, large = Math.Max(w, h) * 25.4 / 72;
            var paper = Array.Find(Papers, p => Math.Abs(p.Width - small) < 1.5 && Math.Abs(p.Height - large) < 1.5).Id;
            if (paper > 0) setup.Append($" paperSize=\"{paper}\"");
        }
        // the file leaves it to the program; in a workbook no number would mean Letter
        else setup.Append(RegionInfo.CurrentRegion.IsMetric ? " paperSize=\"9\"" : " paperSize=\"1\"");
        if (OdfUnits.Percent(this["style:scale-to"]) is { } scale && Math.Round(scale * 100) is >= 10 and <= 400 and not 100 and var percent) setup.Append($" scale=\"{percent}\"");
        if (int.TryParse(this["style:first-page-number"], NumberStyles.None, CultureInfo.InvariantCulture, out var first)) setup.Append($" firstPageNumber=\"{first}\"");
        var (wide, high) = Fit;
        if ((wide ?? high) is not null) setup.Append($" fitToWidth=\"{wide ?? 0}\" fitToHeight=\"{high ?? 0}\"");
        else if (Pages(this["style:scale-to-pages"]) is > 0 and var all) setup.Append($" fitToWidth=\"1\" fitToHeight=\"{all}\"");
        if (this["style:print-page-order"] == "ltr") setup.Append(" pageOrder=\"overThenDown\"");
        setup.Append(landscape ? " orientation=\"landscape\"" : " orientation=\"portrait\"");
        if (Has("annotations")) setup.Append(" cellComments=\"atEnd\"");
        if (first > 0) setup.Append(" useFirstPageNumber=\"1\"");
        sb.Append($"<pageSetup{setup}/>");

        var even = Exists("header-left") || Exists("footer-left");
        var firstPage = Exists("header-first") || Exists("footer-first");
        var texts = new StringBuilder();
        void Add(string element, string which)
        {
            if (Text(which) is { Length: > 0 } t) texts.Append($"<{element}>{XmlText.Content(t.Length > 255 ? t[..255] : t)}</{element}>");
        }
        Add("oddHeader", "header");
        Add("oddFooter", "footer");
        if (even)
        {
            Add("evenHeader", "header-left");
            Add("evenFooter", "footer-left");
        }
        if (firstPage)
        {
            Add("firstHeader", "header-first");
            Add("firstFooter", "footer-first");
        }
        if (texts.Length > 0 || even || firstPage) sb.Append($"<headerFooter{(even ? " differentOddEven=\"1\"" : "")}{(firstPage ? " differentFirst=\"1\"" : "")}>{texts}</headerFooter>");
        return sb.ToString();

        bool Has(string what) => print.Split(' ').Contains(what);
        static double Room(XElem? of, string side) => (OdfUnits.Points(of?["svg:height"]) ?? OdfUnits.Points(of?["fo:min-height"]) ?? 0) + (of?["svg:height"] is null ? OdfUnits.Points(of?["fo:margin-" + side]) ?? 0 : 0);
    }

    private XElem? Part(string which) => _master?.Element.Child("style:" + which) ?? _master?.Element.Child("loext:" + which);

    /// <summary>A header that is on takes its room even when it is empty: so Excel leaves it.</summary>
    private bool IsOn(string which) => Part(which) is { } p && p["style:display"] != "false";

    private bool HasText(string which) => Part(which) is { Children.Count: > 0 } p && p["style:display"] != "false";

    private bool Exists(string which) => HasText(which);

    // ───────────── header and footer ─────────────

    private string Text(string which)
    {
        if (Part(which) is not { } part || part["style:display"] == "false") return "";
        var sb = new StringBuilder();
        var regions = part.Children.Where(static c => c.Name.StartsWith("style:region-", StringComparison.Ordinal)).ToList();
        if (regions.Count == 0) Add("&C", part);
        foreach (var r in regions) Add(r.Local switch { "region-left" => "&L", "region-right" => "&R", _ => "&C" }, r);
        return sb.ToString();

        void Add(string side, XElem holder)
        {
            var text = new StringBuilder();
            var number = 0;
            // the letters go on in the next line
            var look = "";
            foreach (var p in holder.ChildrenNamed("text:p"))
            {
                if (number++ > 0) text.Append('\n');
                Inside(p, null, text, ref look, 0);
            }
            if (text.ToString().Trim('\n').Length > 0) sb.Append(side).Append(text);
        }
    }

    /// <summary>The words of a paragraph with Excel's signs for fields and letters.</summary>
    private void Inside(XElem e, OdfStyle? style, StringBuilder to, ref string look, int depth)
    {
        if (depth > 60) return;
        foreach (var n in _styles.Document.StylesPart.Nodes(e))
        {
            if (n.Text is { } words)
            {
                var plain = OdfXml.Collapse(words, to.Length > 0 && to[^1] == ' ');
                if (plain.Length == 0) continue;
                Look(style, to, ref look, char.IsAsciiDigit(plain[0]));
                to.Append(plain.Replace("&", "&&"));
                continue;
            }
            var c = n.Element!;
            var field = c.Name switch
            {
                "text:page-number" => "&P", "text:page-count" => "&N", "text:date" or "text:print-date" or "text:creation-date" or "text:modification-date" => "&D", "text:time" or "text:print-time" => "&T", "text:sheet-name" => "&A",
                "text:file-name" => c["text:display"] switch { "full" => "&Z&F", "path" => "&Z", _ => "&F" }, _ => null,
            };
            if (field is not null)
            {
                Look(style, to, ref look, false);
                to.Append(field);
                continue;
            }
            switch (c.Name)
            {
                case "text:s": to.Append(' ', Math.Clamp(c.Int("text:c") ?? 1, 1, 200)); break;
                case "text:tab": to.Append(' '); break;
                case "text:line-break": to.Append('\n'); break;
                case "text:span": Inside(c, _styles.Find("text", c["text:style-name"], OdfScope.Styles) ?? style, to, ref look, depth + 1); break;
                case "draw:frame" or "draw:image": HeaderPicture = true; break;
                default: Inside(c, style, to, ref look, depth + 1); break;
            }
        }
    }

    private static bool HasSize(string look)
    {
        for (var i = 0; i + 1 < look.Length; i++)
            if (look[i] == '&' && char.IsAsciiDigit(look[i + 1])) return true;
        return false;
    }

    /// <summary>Signs that change the letters: font and face, size, color, lines.</summary>
    private void Look(OdfStyle? style, StringBuilder to, ref string look, bool digitFollows)
    {
        var now = "";
        if (style is not null)
        {
            string? T(string attribute) => _styles.Get(style, "style:text-properties", attribute, withDefault: false);
            bool bold = T("fo:font-weight") == "bold", italic = T("fo:font-style") == "italic";
            var family = OdfStyles.Family(T("fo:font-family")) ?? _styles.FindFont(T("style:font-name"))?.Family;
            if (family is not null || bold || italic) now += $"&\"{family?.Replace("\"", "") ?? "-"},{(bold ? italic ? "Bold Italic" : "Bold" : italic ? "Italic" : "Regular")}\"";
            if (OdfUnits.Points(T("fo:font-size")) is { } size) now += "&" + Math.Clamp((int)Math.Round(size), 1, 409).ToString(CultureInfo.InvariantCulture);
            if (OdfUnits.Hex(T("fo:color")) is { } color && color != "000000") now += "&K" + color;
            if (T("style:text-underline-style") is { } under and not "none") now += T("style:text-underline-type") == "double" ? "&E" : "&U";
            if (T("style:text-line-through-style") is { } through and not "none") now += "&S";
        }
        // what was set before goes on until something else is said
        if (look.Contains("&\"") && !now.Contains("&\"")) now = "&\"-,Regular\"" + now;
        if (HasSize(look) && !HasSize(now)) now = now.Contains("&\"") ? now.Insert(now.LastIndexOf('"') + 1, _normalSize) : _normalSize + now;
        if (look.Contains("&K") && !now.Contains("&K")) now += "&K000000";
        if (now == look) return;
        // lines are switched off by the same sign
        var off = new[] { "&U", "&E", "&S" }.Where(look.EndsWith).ToArray();
        to.Append(string.Concat(off)).Append(now);
        if (digitFollows && char.IsAsciiHexDigit(to[^1]) && !now.EndsWith('U')) to.Append(' ');
        look = now;
    }
}
