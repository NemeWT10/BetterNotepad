using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Word.Model;
using static BetterNotepad.OpenDocument.Common.OdfUnits;

namespace BetterNotepad.OpenDocument.Text;

internal sealed partial class OdtWriter
{
    private List<SectionProps>? _sections;

    /// <summary>The sections in their order, with the headers each one shows: Word leaves out what goes on from the section before.</summary>
    private List<SectionProps> Sections()
    {
        if (_sections is not null) return _sections;
        _sections = [];
        IReadOnlyList<HeaderRef> last = [];
        void Add(SectionProps s)
        {
            var all = s.Headers.ToList();
            foreach (var h in last)
                if (!all.Exists(x => x.Footer == h.Footer && x.Type == h.Type)) all.Add(h);
            last = all;
            _sections.Add(s with { Headers = all });
        }
        void Walk(IEnumerable<Block> blocks)
        {
            foreach (var b in blocks)
                if (b is Paragraph { Section: { } s }) Add(s);
        }
        Walk(_document.Body.Blocks);
        Add(_document.LastSection);
        return _sections;
    }

    private readonly List<(string Name, SectionProps Section)> _masters = [];

    /// <summary>The page style for a section; sections that look the same share one.</summary>
    private string MasterFor(SectionProps s)
    {
        var plain = s with { Raw = null, Columns = 1, ColumnSizes = null, ColumnLine = false, ColumnSpace = 0, Start = SectionStart.NextPage, PageNumberStart = null, FootnotePr = null, EndnotePr = null, LineNumberEvery = null, LineNumberRestart = null, LineNumberDistance = 0, LineNumberStart = 1, Headers = [], Extra = null };
        foreach (var (name, other) in _masters)
            if (other with { Headers = [] } == plain && other.Headers.OrderBy(h => h.Type + h.Footer).SequenceEqual(s.Headers.OrderBy(h => h.Type + h.Footer))) return name;
        var made = _masters.Count == 0 ? "Standard" : "MP" + N(_masters.Count);
        _masters.Add((made, plain with { Headers = s.Headers }));
        return made;
    }

    private string MastersXml(out string layouts)
    {
        var sb = new StringBuilder();
        var all = new StringBuilder();
        for (var i = 0; i < _masters.Count; i++)
        {
            var (name, s) = _masters[i];
            all.Append(LayoutXml("Mpm" + N(i + 1), s));
            sb.Append($"<style:master-page style:name=\"{name}\" style:page-layout-name=\"Mpm{i + 1}\">");
            foreach (var footer in new[] { false, true })
            {
                if (!HasHeader(s, footer)) continue;
                var kind = footer ? "footer" : "header";
                string Text(string type) => s.Headers.FirstOrDefault(h => h.Footer == footer && h.Type == type) is { RelId: { } rel } && _document.Get(new StoryId(footer ? StoryKind.Footer : StoryKind.Header, rel)) is { } story ? HeaderXml(story) : "<text:p/>";
                sb.Append($"<style:{kind}>{Text("default")}</style:{kind}>");
                if (_document.Settings.EvenAndOddHeaders) sb.Append($"<style:{kind}-left>{Text("even")}</style:{kind}-left>");
                if (s.TitlePage) sb.Append($"<style:{kind}-first>{Text("first")}</style:{kind}-first>");
            }
            sb.Append("</style:master-page>");
        }
        layouts = all.ToString();
        return sb.ToString();
    }

    private readonly Dictionary<StoryId, string> _headerXml = [];

    private string HeaderXml(Story story)
    {
        if (_headerXml.TryGetValue(story.Id, out var xml)) return xml;
        var w = new Flow(this, story.Part, _shared, StoryPlace.Header);
        w.Blocks(story.Blocks);
        w.Finish();
        return _headerXml[story.Id] = w.Xml.Length == 0 ? "<text:p/>" : w.Xml;
    }

    private bool HasHeader(SectionProps s, bool footer) => s.Headers.Any(h => h.Footer == footer && (h.Type == "default" || h.Type == "first" && s.TitlePage || h.Type == "even" && _document.Settings.EvenAndOddHeaders));

    private string LayoutXml(string name, SectionProps s)
    {
        var sb = new StringBuilder($"<style:page-layout style:name=\"{name}\"{(_document.Settings.MirrorMargins ? " style:page-usage=\"mirrored\"" : "")}><style:page-layout-properties fo:page-width=\"{TwipsToPt(s.PageWidth)}\" fo:page-height=\"{TwipsToPt(s.PageHeight)}\"");
        sb.Append($" style:num-format=\"{(s.PageNumberFormat is { } f ? NumFormat(f).Format : "1")}\" style:print-orientation=\"{(s.Landscape || s.PageWidth > s.PageHeight ? "landscape" : "portrait")}\"");
        // a border goes around header, text and footer: what lies between it and the paper is the margin of the page
        var b = s.PageBorders;
        var sides = new Dictionary<string, (double Margin, double Padding)>();
        bool header = HasHeader(s, false), footer = HasHeader(s, true);
        double top = Math.Abs(s.MarginTop) / 20.0, bottom = Math.Abs(s.MarginBottom) / 20.0, headerAt = s.HeaderDistance / 20.0, footerAt = s.FooterDistance / 20.0;
        double outerTop = header ? Math.Min(headerAt, top) : top, outerBottom = footer ? Math.Min(footerAt, bottom) : bottom;
        foreach (var (side, line, room) in new[] { ("top", b?.Top, outerTop), ("left", b?.Left, (s.MarginLeft + s.Gutter) / 20.0), ("bottom", b?.Bottom, outerBottom), ("right", b?.Right, s.MarginRight / 20.0) })
        {
            if (line is not { Visible: true })
            {
                sides[side] = (room, 0);
                continue;
            }
            var width = OdtLook.WidthOf(line);
            var margin = s.PageBordersFrom == "page" ? Math.Min(line.Space, Math.Max(0, room - width)) : Math.Max(0, room - width - line.Space);
            sides[side] = (margin, Math.Max(0, room - width - margin));
        }
        foreach (var (side, (margin, _)) in sides) sb.Append($" fo:margin-{side}=\"{Pt(margin)}\"");
        if (b is not null)
        {
            sb.Append(_look.Borders(b.Top, b.Left, b.Bottom, b.Right, side => sides[side].Padding));
            if (s.PageBordersOn != "allPages" || new[] { b.Top, b.Left, b.Bottom, b.Right }.Any(x => x is { Visible: true, Style: not ("single" or "double" or "dotted" or "dashed" or "thick" or "triple") } && !x.Style.StartsWith("th", StringComparison.Ordinal))) _losses.Add(LossKind.PageBorders);
        }
        if (_look.Color(_document.Background) is { } ground) sb.Append($" fo:background-color=\"{ground}\" draw:fill=\"solid\" draw:fill-color=\"{ground}\"");
        sb.Append($" style:writing-mode=\"{(s.TextDirection?.StartsWith("tbRl", StringComparison.Ordinal) == true ? "tb-rl" : s.RightToLeft ? "rl-tb" : "lr-tb")}\"");
        if (s.GridType is "lines" && s.GridLinePitch > 0) sb.Append($" style:layout-grid-mode=\"line\" style:layout-grid-base-height=\"{TwipsToPt(s.GridLinePitch)}\"");
        sb.Append("><style:footnote-sep style:width=\"0.5pt\" style:distance-before-sep=\"3pt\" style:distance-after-sep=\"3pt\" style:line-style=\"solid\" style:adjustment=\"left\" style:rel-width=\"33%\" style:color=\"#000000\"/></style:page-layout-properties>");
        // from the edge of the header to the text; it grows with what stands in it, as in Word
        sb.Append(header ? $"<style:header-style><style:header-footer-properties fo:min-height=\"{Pt(Math.Max(0, top - outerTop))}\" style:dynamic-spacing=\"true\"/></style:header-style>" : "<style:header-style/>");
        sb.Append(footer ? $"<style:footer-style><style:header-footer-properties fo:min-height=\"{Pt(Math.Max(0, bottom - outerBottom))}\" style:dynamic-spacing=\"true\"/></style:footer-style>" : "<style:footer-style/>");
        return sb.Append("</style:page-layout>").ToString();
    }

    // ───────────── columns ─────────────

    private string ColumnsXml(SectionProps s)
    {
        var line = s.ColumnLine ? "<style:column-sep style:width=\"0.5pt\" style:color=\"#000000\" style:height=\"100%\" style:style=\"solid\"/>" : "";
        if (s.ColumnSizes is not { Count: > 1 } sizes)
        {
            var half = s.ColumnSpace / 2.0;
            var each = string.Concat(Enumerable.Range(0, s.Columns).Select(i =>
            {
                // equal widths of the text: the outer columns have a gap on one side only
                double left = i == 0 ? 0 : half, right = i == s.Columns - 1 ? 0 : half;
                var width = (s.PageWidth - s.MarginLeft - s.MarginRight - s.ColumnSpace * (s.Columns - 1.0)) / s.Columns + left + right;
                return $"<style:column style:rel-width=\"{N((int)Math.Round(width))}*\" fo:start-indent=\"{TwipsToPt(left)}\" fo:end-indent=\"{TwipsToPt(right)}\"/>";
            }));
            return $"<style:columns fo:column-count=\"{s.Columns}\" fo:column-gap=\"{TwipsToPt(s.ColumnSpace)}\">{line}{each}</style:columns>";
        }
        var sb = new StringBuilder($"<style:columns fo:column-count=\"{sizes.Count}\">{line}");
        for (var i = 0; i < sizes.Count; i++)
        {
            double left = i == 0 ? 0 : sizes[i - 1].SpaceAfter / 2.0, right = i == sizes.Count - 1 ? 0 : sizes[i].SpaceAfter / 2.0;
            sb.Append($"<style:column style:rel-width=\"{N((int)Math.Round(sizes[i].Width + left + right))}*\" fo:start-indent=\"{TwipsToPt(left)}\" fo:end-indent=\"{TwipsToPt(right)}\"/>");
        }
        return sb.Append("</style:columns>").ToString();
    }

    private string SectionStyle(SectionProps s, OdfAutoStyles auto) =>
        auto.Style("section", "Sect", $"<style:section-properties text:dont-balance-text-columns=\"false\" style:editable=\"false\">{ColumnsXml(s)}</style:section-properties>");
}
