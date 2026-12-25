using System.Collections.Immutable;
using System.Globalization;
using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View.Clipboard;

/// <summary>A link inside of pasted text: it can only be made when the text stands in the presentation.</summary>
internal readonly record struct ClipLink(int Paragraph, int From, int To, string Address);

/// <summary>
/// Turns what was found on the clipboard (Word, Excel, a browser, an editor of code) into text and tables of a slide. Fonts and sizes of
/// the source are left behind unless they are wanted; bold, colors that mean something, lists and links stay. Code keeps everything:
/// its font, its colors and every space.
/// </summary>
internal static class ClipSlides
{
    /// <summary>The paragraphs of all text outside of tables.</summary>
    /// <param name="keep">The look of the source: fonts, sizes, colors.</param>
    public static (ImmutableArray<TextParagraph> Paragraphs, List<ClipLink> Links) TextOf(ClipContent content, bool keep)
    {
        var list = ImmutableArray.CreateBuilder<TextParagraph>();
        var links = new List<ClipLink>();
        foreach (var b in content.Blocks)
            if (b is ClipParagraph p) list.Add(Paragraph(p, keep, list.Count, links));
            else if (b is ClipTable t)
                foreach (var row in t.Rows)
                {
                    // a table in the middle of text: its rows as lines with tabs
                    var line = string.Join('\t', row.Cells.Select(static c => Flat(c.Blocks)));
                    list.Add(new TextParagraph(line, line.Length == 0 ? [] : [new TextSpan(line.Length, RunProps.Empty)], [], ParaProps.Empty, RunProps.Empty));
                }
        // the empty line many programs put behind the last paragraph
        while (list.Count > 1 && list[^1].Length == 0) list.RemoveAt(list.Count - 1);
        return (list.ToImmutable(), links);
    }

    private static TextParagraph Paragraph(ClipParagraph p, bool keep, int index, List<ClipLink> links)
    {
        var text = new StringBuilder();
        var spans = ImmutableArray.CreateBuilder<TextSpan>();
        foreach (var r in p.Runs)
        {
            var s = r.Text.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n').Replace('\v', '\n').Replace(TextParagraph.Object, ' ');
            if (s.Length == 0) continue;
            if (r.Look.Link is { Length: > 0 } link) links.Add(new ClipLink(index, text.Length, text.Length + s.Length, link));
            text.Append(s);
            // a slide has no styles for headings
            var xml = RunXml(p is { Heading: > 0, IsLight: false } ? r.Look with { Bold = true } : r.Look, keep);
            var props = xml.Length == 0 ? RunProps.Empty : RunProps.From(xml);
            if (spans.Count > 0 && spans[^1].Props.Equals(props)) spans[^1] = new TextSpan(text.Length, props);
            else spans.Add(new TextSpan(text.Length, props));
        }
        return new TextParagraph(text.ToString(), spans.ToImmutable(), [], ParaProps.From(ParagraphXml(p, keep)), spans.Count > 0 ? spans[^1].Props : RunProps.Empty);
    }

    private static bool IsCode(ClipLook l) => l.Code || l.Font is { } f && SlidesView.CodeFonts.Contains(f);

    private static string RunXml(ClipLook l, bool keep)
    {
        var code = IsCode(l);
        var a = new StringBuilder("<a:rPr");
        if ((keep || code) && l.Size is { } size) a.Append(CultureInfo.InvariantCulture, $" sz=\"{(int)Math.Round(Math.Clamp(size, 1, 4000) * 100)}\"");
        if (l.Bold) a.Append(" b=\"1\"");
        if (l.Italic) a.Append(" i=\"1\"");
        if (l.Underline && l.Link is null) a.Append(" u=\"sng\"");
        if (l.Strike) a.Append(" strike=\"sngStrike\"");
        if (l.Superscript) a.Append(" baseline=\"30000\"");
        else if (l.Subscript) a.Append(" baseline=\"-25000\"");
        // code is not checked for spelling
        if (code) a.Append(" noProof=\"1\"");
        a.Append('>');
        var children = new StringBuilder();
        // black text takes the color of the slide: on a dark one it would be gone
        if (l.Color is { } color && l.Link is null && (keep || code || !IsPlain(color))) children.Append("<a:solidFill><a:srgbClr val=\"").Append(color.Hex).Append("\"/></a:solidFill>");
        if (l.Background is { } ground && (keep || code) && ground.Hex != "FFFFFF") children.Append("<a:highlight><a:srgbClr val=\"").Append(ground.Hex).Append("\"/></a:highlight>");
        var font = keep && l.Font is not null || code ? l.Font ?? "Consolas" : null;
        if (font is not null)
        {
            var name = XmlText.Attr(font);
            children.Append($"<a:latin typeface=\"{name}\"/><a:ea typeface=\"{name}\"/><a:cs typeface=\"{name}\"/>");
        }
        return children.Length == 0 && a.Length == "<a:rPr>".Length ? "" : a.Append(children).Append("</a:rPr>").ToString();
    }

    private static bool IsPlain(Rgba c) => c.Luma < 0.16 || c.Luma > 0.92;

    private static string ParagraphXml(ClipParagraph p, bool keep)
    {
        var a = new StringBuilder("<a:pPr");
        if (p.List != ClipList.None && p.Level > 0) a.Append(CultureInfo.InvariantCulture, $" lvl=\"{Math.Clamp(p.Level, 0, 8)}\"");
        if (p.Align is { } align && (keep || align != ClipAlign.Left)) a.Append(" algn=\"").Append(align switch { ClipAlign.Center => "ctr", ClipAlign.Right => "r", ClipAlign.Justify => "just", _ => "l" }).Append('"');
        if (p.List != ClipList.None) a.Append(CultureInfo.InvariantCulture, $" marL=\"{(p.Level + 1) * 285750}\" indent=\"-285750\"");
        a.Append('>');
        if (p.List == ClipList.Bullet) a.Append("<a:buFont typeface=\"Arial\"/><a:buChar char=\"•\"/>");
        else if (p.List == ClipList.Number)
        {
            var scheme = p.NumberFormat switch { "lowerLetter" => "alphaLcPeriod", "upperLetter" => "alphaUcPeriod", "lowerRoman" => "romanLcPeriod", "upperRoman" => "romanUcPeriod", _ => "arabicPeriod" };
            a.Append("<a:buFont typeface=\"+mj-lt\"/><a:buAutoNum type=\"").Append(scheme).Append(p.Start > 1 ? string.Create(CultureInfo.InvariantCulture, $"\" startAt=\"{p.Start}\"/>") : "\"/>");
        }
        return a.ToString() == "<a:pPr>" ? "" : a.Append("</a:pPr>").ToString();
    }

    /// <summary>The only table of the clipboard, when there is nothing else worth keeping beside it; null = it is text.</summary>
    public static ClipTable? OnlyTable(ClipContent content)
    {
        var tables = content.Blocks.OfType<ClipTable>().ToList();
        return tables.Count == 1 && tables[0].Rows.Count > 0 && content.Blocks.OfType<ClipParagraph>().All(static p => p.Runs.All(static r => string.IsNullOrWhiteSpace(r.Text))) ? tables[0] : null;
    }

    /// <summary>Cells with the texts as the source showed them: numbers of Excel stay what one saw.</summary>
    public static TableData TableOf(ClipTable t)
    {
        var columns = t.Rows.Max(static r => r.Cells.Sum(static c => Math.Max(1, c.Span)));
        var rows = new List<IReadOnlyList<CellData?>>();
        foreach (var r in t.Rows)
        {
            var line = new List<CellData?>();
            foreach (var c in r.Cells)
            {
                line.Add(c.Merged ? null : Cell(c));
                for (var i = 1; i < c.Span; i++) line.Add(null);
            }
            while (line.Count < columns) line.Add(new CellData(""));
            rows.Add(line);
        }
        var widths = Enumerable.Range(0, columns).Select(i => i < t.Widths.Count ? t.Widths[i] : 0).ToList();
        return new TableData(rows) { ColumnShares = widths.TrueForAll(static w => w > 0) ? widths : [], HeaderRow = t.Rows[0].Header || t.Rows.Count > 1 && t.Rows[0].Cells.TrueForAll(static c => c.Blocks.OfType<ClipParagraph>().SelectMany(static p => p.Runs).All(static x => x.Look.Bold || x.Text.Trim().Length == 0)) };
    }

    private static CellData Cell(ClipCell c)
    {
        var runs = c.Blocks.OfType<ClipParagraph>().SelectMany(static p => p.Runs).Where(static r => r.Text.Trim().Length > 0).ToList();
        var align = c.Blocks.OfType<ClipParagraph>().Select(static p => p.Align).FirstOrDefault(static a => a is not null);
        return new CellData(Flat(c.Blocks).Trim())
        {
            Bold = runs.Count > 0 && runs.TrueForAll(static r => r.Look.Bold), Italic = runs.Count > 0 && runs.TrueForAll(static r => r.Look.Italic), RowSpan = Math.Max(1, c.Rows), ColumnSpan = Math.Max(1, c.Span),
            Align = align switch { ClipAlign.Center => TextAlign.Center, ClipAlign.Right => TextAlign.Right, ClipAlign.Justify => TextAlign.Justify, ClipAlign.Left => TextAlign.Left, _ => null },
            Fill = c.Fill is { } f && f.Hex != "FFFFFF" ? new ObjectColor(f) : null, Color = runs.Count > 0 && runs[0].Look.Color is { } color && !IsPlain(color) ? new ObjectColor(color) : null,
        };
    }

    private static string Flat(IEnumerable<ClipBlock> blocks) => string.Join('\n', blocks.Select(static b => b switch
    {
        ClipParagraph p => string.Concat(p.Runs.Select(static r => r.Text)), ClipTable t => string.Join('\n', t.Rows.Select(static r => string.Join('\t', r.Cells.Select(static c => Flat(c.Blocks))))), _ => "",
    }));

    /// <summary>Lines with tabs between: a table copied as text. Null = it is not one.</summary>
    public static TableData? TableOf(string text)
    {
        var lines = text.Replace("\r\n", "\n", StringComparison.Ordinal).TrimEnd('\n').Split('\n').Select(static l => l.Split('\t')).ToList();
        if (lines[0].Length < 2 || lines.Any(l => l.Length != lines[0].Length)) return null;
        return new TableData([.. lines.Select(static l => (IReadOnlyList<CellData?>)[.. l.Select(static c => new CellData(c.Trim()))])]);
    }
}
