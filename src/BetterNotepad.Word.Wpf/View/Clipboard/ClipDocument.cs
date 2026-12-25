using System.Globalization;
using System.Text;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Writing;

namespace BetterNotepad.Word.Wpf.View.Clipboard;

/// <summary>
/// Turns clipboard content into a fragment the editor can paste: writes it as the body of a small new document and copies that. Lists,
/// links and pictures so take the same way as between two Word files.
/// </summary>
internal sealed class ClipDocument
{
    private const string Main = "word/document.xml";

    private readonly OfficePackage _package;
    private readonly double _room;
    private readonly StringBuilder _xml = new();
    private readonly Dictionary<(int Id, int Level), (ClipList Kind, string? Format, int Start)> _levels = [];
    private readonly Dictionary<int, int> _lists = [];
    private int _drawings;

    private ClipDocument(OfficePackage package, double room)
    {
        _package = package;
        _room = room;
    }

    /// <param name="content">What was read.</param>
    /// <param name="room">Width of the text where it goes, in points: larger pictures and tables are fitted.</param>
    public static WordFragment ToFragment(ClipContent content, double room)
    {
        var package = NewDocument.Create();
        var w = new ClipDocument(package, room);
        w.Collect(content.Blocks);
        w.Blocks(content.Blocks);
        if (!content.Inline) w._xml.Append("<w:p/>");
        w.Numbering();
        var xml = package.ReadText(Main);
        package.SetText(Main, xml.Replace("<w:p/>", w._xml.Length == 0 ? "<w:p/>" : w._xml.ToString(), StringComparison.Ordinal));
        var d = WordReader.Read(package);
        var editor = new DocumentEditor(d, package);
        // the empty paragraph at the end is only there to take in the end of the one before
        return editor.Copy(new DocRange(d.Start(StoryId.Body), content.Inline ? d.End(StoryId.Body) : d.End(StoryId.Body).At(0)));
    }

    private static string I(double v) => ((long)Math.Round(v)).ToString(CultureInfo.InvariantCulture);

    // ───────────── blocks ─────────────

    private void Blocks(List<ClipBlock> blocks)
    {
        for (var i = 0; i < blocks.Count; i++)
            if (blocks[i] is ClipParagraph p) Paragraph(p);
            else if (blocks[i] is ClipTable t)
            {
                Table(t);
                // two tables in a row would melt into one
                if (i + 1 < blocks.Count && blocks[i + 1] is ClipTable) _xml.Append("<w:p/>");
            }
    }

    private void Paragraph(ClipParagraph p)
    {
        _xml.Append("<w:p><w:pPr>");
        if (p.Heading > 0) _xml.Append("<w:pStyle w:val=\"Heading").Append(p.Heading).Append("\"/>");
        else if (p.Quote) _xml.Append("<w:pStyle w:val=\"Quote\"/>");
        else if (p.List != ClipList.None) _xml.Append("<w:pStyle w:val=\"ListParagraph\"/>");
        if (p.PageBreakBefore) _xml.Append("<w:pageBreakBefore/>");
        if (p.List != ClipList.None) _xml.Append("<w:numPr><w:ilvl w:val=\"").Append(p.Level).Append("\"/><w:numId w:val=\"").Append(_lists[p.ListId]).Append("\"/></w:numPr>");
        if (p.Shading is { } sh) _xml.Append("<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"").Append(Hex(sh)).Append("\"/>");
        if ((p.Before ?? p.After ?? p.Line) is not null)
        {
            _xml.Append("<w:spacing");
            if (p.Before is { } b) _xml.Append(" w:before=\"").Append(I(b * 20)).Append('"');
            if (p.After is { } a) _xml.Append(" w:after=\"").Append(I(a * 20)).Append('"');
            if (p.Line is { } l) _xml.Append(" w:line=\"").Append(I(l * 240)).Append("\" w:lineRule=\"auto\"");
            _xml.Append("/>");
        }
        if ((p.Left ?? p.Right ?? p.First) is not null && p.List == ClipList.None )
        {
            _xml.Append("<w:ind");
            if (p.Left is { } l) _xml.Append(" w:left=\"").Append(I(l * 20)).Append('"');
            if (p.Right is { } r) _xml.Append(" w:right=\"").Append(I(r * 20)).Append('"');
            if (p.First is { } f) _xml.Append(f < 0 ? " w:hanging=\"" : " w:firstLine=\"").Append(I(Math.Abs(f) * 20)).Append('"');
            _xml.Append("/>");
        }
        if (p.Align is { } align && align != ClipAlign.Left) _xml.Append("<w:jc w:val=\"").Append(align switch { ClipAlign.Center => "center", ClipAlign.Right => "right", _ => "both" }).Append("\"/>");
        _xml.Append("</w:pPr>");
        string? link = null;
        foreach (var r in p.Runs)
        {
            if (r.Look.Link != link)
            {
                if (link is not null) _xml.Append("</w:hyperlink>");
                link = r.Look.Link;
                if (link is not null) _xml.Append("<w:hyperlink r:id=\"").Append(_package.AddRel(Main, "hyperlink", link, external: true)).Append("\">");
            }
            if (r.Picture is { } picture) Picture(picture);
            else Text(r.Text, r.Look, p);
        }
        if (link is not null) _xml.Append("</w:hyperlink>");
        _xml.Append("</w:p>");
    }

    private void Text(string text, ClipLook l, ClipParagraph p)
    {
        if (text.Length == 0) return;
        var start = _xml.Length;
        _xml.Append("<w:r><w:rPr>");
        var empty = _xml.Length;
        if (l.Link is not null) _xml.Append("<w:rStyle w:val=\"Hyperlink\"/>");
        var font = l.Font ?? (l.Code ? "Consolas" : null);
        if (font is not null)
        {
            var f = XmlText.Attr(font);
            _xml.Append("<w:rFonts w:ascii=\"").Append(f).Append("\" w:hAnsi=\"").Append(f).Append("\" w:cs=\"").Append(f).Append("\"/>");
        }
        if (l.Bold) _xml.Append("<w:b/><w:bCs/>");
        if (l.Italic) _xml.Append("<w:i/><w:iCs/>");
        if (l.Strike) _xml.Append("<w:strike/>");
        // black is what text is anyway; written down it would stay black on a dark page
        if (l.Link is null && l.Color is { } c && (c.Value & 0xFFFFFF) != 0) _xml.Append("<w:color w:val=\"").Append(Hex(c)).Append("\"/>");
        if (l.Size is { } s) _xml.Append("<w:sz w:val=\"").Append(I(s * 2)).Append("\"/><w:szCs w:val=\"").Append(I(s * 2)).Append("\"/>");
        if (l.Underline && l.Link is null) _xml.Append("<w:u w:val=\"single\"/>");
        if (l.Background is { } b && (b.Value & 0xFFFFFF) != 0xFFFFFF) _xml.Append("<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"").Append(Hex(b)).Append("\"/>");
        if (l.Superscript || l.Subscript) _xml.Append("<w:vertAlign w:val=\"").Append(l.Superscript ? "superscript" : "subscript").Append("\"/>");
        if (_xml.Length == empty)
        {
            _xml.Length = start;
            _xml.Append("<w:r>");
        }
        else _xml.Append("</w:rPr>");
        var from = 0;
        for (var i = 0; i <= text.Length; i++)
        {
            var ch = i < text.Length ? text[i] : '\0';
            if (i < text.Length && ch is not ('\n' or '\t' or '\r') && (ch >= ' ' && ch is not ('\uFFFC' or '\uFFFE' or '\uFFFF'))) continue;
            if (i > from) _xml.Append("<w:t xml:space=\"preserve\">").Append(XmlText.Content(text[from..i])).Append("</w:t>");
            if (ch == '\n') _xml.Append("<w:br/>");
            else if (ch == '\t') _xml.Append("<w:tab/>");
            from = i + 1;
        }
        _xml.Append("</w:r>");
    }

    private void Picture(ClipPicture p)
    {
        if (PictureFile.Prepare(p.Bytes) is not { } file) return;
        double w = p.Width ?? 0, h = p.Height ?? 0;
        if (w <= 0 && h <= 0) (w, h) = (file.Width, file.Height);
        else if (h <= 0) h = w * file.Height / file.Width;
        else if (w <= 0) w = h * file.Width / file.Height;
        if (w > _room) (w, h) = (_room, h * _room / w);
        var name = "word/media/clip" + (++_drawings).ToString(CultureInfo.InvariantCulture) + file.Extension;
        _package.SetPart(name, file.Bytes, file.ContentType);
        var rel = _package.AddRel(Main, "image", name);
        string cx = Units.PtToEmu(w).ToString(CultureInfo.InvariantCulture), cy = Units.PtToEmu(h).ToString(CultureInfo.InvariantCulture), n = _drawings.ToString(CultureInfo.InvariantCulture), alt = XmlText.Attr(p.Alt);
        _xml.Append("<w:r><w:rPr><w:noProof/></w:rPr><w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"" + cx + "\" cy=\"" + cy + "\"/><wp:docPr id=\"" + n + "\" name=\"Picture " + n + "\" descr=\"" + alt + "\"/>"
            + "<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:nvPicPr><pic:cNvPr id=\"" + n
            + "\" name=\"Picture " + n + "\"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed=\"" + rel + "\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"" + cx + "\" cy=\"" + cy
            + "\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>");
    }

    // ───────────── tables ─────────────

    private void Table(ClipTable t)
    {
        var columns = t.Rows.Max(static r => r.Cells.Sum(static c => c.Span));
        var widths = new double[columns];
        for (var i = 0; i < Math.Min(columns, t.Widths.Count); i++) widths[i] = t.Widths[i];
        foreach (var r in t.Rows)
        {
            var at = 0;
            foreach (var c in r.Cells)
            {
                if (c.Span == 1 && widths[at] <= 0) widths[at] = c.Width;
                at += c.Span;
            }
        }
        // unknown columns share what the known ones leave
        var known = widths.Where(static w => w > 0).Sum();
        var open = widths.Count(static w => w <= 0);
        if (open > 0)
        {
            var each = Math.Max(30, (Math.Max(_room, known) - known) / open);
            for (var i = 0; i < columns; i++)
                if (widths[i] <= 0) widths[i] = each;
        }
        var total = widths.Sum();
        if (total > _room)
            for (var i = 0; i < columns; i++) widths[i] *= _room / total;

        _xml.Append("<w:tbl><w:tblPr>");
        _xml.Append("<w:tblStyle w:val=\"TableGrid\"/><w:tblW w:w=\"0\" w:type=\"auto\"/>");
        if (!t.Borders) _xml.Append("<w:tblBorders><w:top w:val=\"nil\"/><w:left w:val=\"nil\"/><w:bottom w:val=\"nil\"/><w:right w:val=\"nil\"/><w:insideH w:val=\"nil\"/><w:insideV w:val=\"nil\"/></w:tblBorders>");
        _xml.Append("<w:tblLook w:val=\"04A0\"/></w:tblPr><w:tblGrid>");
        foreach (var w in widths) _xml.Append("<w:gridCol w:w=\"").Append(I(w * 20)).Append("\"/>");
        _xml.Append("</w:tblGrid>");
        foreach (var r in t.Rows)
        {
            _xml.Append("<w:tr>");
            if (r.Header) _xml.Append("<w:trPr><w:tblHeader/></w:trPr>");
            var at = 0;
            foreach (var c in r.Cells)
            {
                Cell(c, widths.Skip(at).Take(c.Span).Sum());
                at += c.Span;
            }
            if (at < columns) Cell(new ClipCell { Span = columns - at }, widths.Skip(at).Sum());
            _xml.Append("</w:tr>");
        }
        _xml.Append("</w:tbl>");
    }

    private void Cell(ClipCell c, double width)
    {
        _xml.Append("<w:tc><w:tcPr><w:tcW w:w=\"").Append(I(width * 20)).Append("\" w:type=\"dxa\"/>");
        if (c.Span > 1) _xml.Append("<w:gridSpan w:val=\"").Append(c.Span).Append("\"/>");
        if (c.Merged) _xml.Append("<w:vMerge/>");
        else if (c.Rows > 1) _xml.Append("<w:vMerge w:val=\"restart\"/>");
        if (c.Fill is { } f && (f.Value & 0xFFFFFF) != 0xFFFFFF) _xml.Append("<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"").Append(Hex(f)).Append("\"/>");
        if (c.VAlign is { } v && v != ClipVAlign.Top) _xml.Append("<w:vAlign w:val=\"").Append(v == ClipVAlign.Center ? "center" : "bottom").Append("\"/>");
        _xml.Append("</w:tcPr>");
        // lines in cells stand close unless the source says otherwise
        foreach (var p in c.Blocks.OfType<ClipParagraph>())
        {
            p.After ??= 0;
            p.Line ??= 1;
        }
        Blocks(c.Blocks);
        if (c.Blocks.Count == 0 || c.Blocks[^1] is ClipTable) _xml.Append("<w:p><w:pPr><w:spacing w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr></w:p>");
        _xml.Append("</w:tc>");
    }

    private static string Hex(Rgba c) => (c.Value & 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture);

    // ───────────── lists ─────────────

    private void Collect(List<ClipBlock> blocks)
    {
        foreach (var b in blocks)
            if (b is ClipParagraph { List: not ClipList.None } p)
            {
                _lists.TryAdd(p.ListId, _lists.Count + 1);
                _levels.TryAdd((p.ListId, p.Level), (p.List, p.NumberFormat, p.Start));
            }
            else if (b is ClipTable t)
                foreach (var c in t.Rows.SelectMany(static r => r.Cells)) Collect(c.Blocks);
    }

    private void Numbering()
    {
        if (_lists.Count == 0) return;
        var sb = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:numbering xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">");
        foreach (var (id, number) in _lists)
        {
            sb.Append("<w:abstractNum w:abstractNumId=\"").Append(number).Append("\"><w:multiLevelType w:val=\"hybridMultilevel\"/>");
            // levels nobody used go on like the closest one above
            (ClipList Kind, string? Format, int Start) kind = (ClipList.Bullet, null, 1);
            for (var l = 0; l < 9; l++)
            {
                var said = _levels.TryGetValue((id, l), out var k);
                if (said) kind = k;
                var bullet = kind.Kind == ClipList.Bullet;
                var form = said && kind.Format is not null ? kind.Format : bullet ? (l % 3) switch { 0 => "disc", 1 => "circle", _ => "square" } : (l % 3) switch { 0 => "decimal", 1 => "lowerLetter", _ => "lowerRoman" };
                sb.Append("<w:lvl w:ilvl=\"").Append(l).Append("\"><w:start w:val=\"").Append(said ? Math.Max(0, kind.Start) : 1).Append("\"/><w:numFmt w:val=\"").Append(bullet ? "bullet" : form).Append("\"/><w:lvlText w:val=\"");
                sb.Append(bullet ? form switch { "circle" => "o", "square" => "\uF0A7", _ => "\uF0B7" } : "%" + (l + 1) + ".").Append("\"/><w:lvlJc w:val=\"left\"/><w:pPr><w:ind w:left=\"").Append(720 * (l + 1)).Append("\" w:hanging=\"360\"/></w:pPr>");
                if (bullet)
                {
                    var font = form switch { "circle" => "Courier New", "square" => "Wingdings", _ => "Symbol" };
                    sb.Append("<w:rPr><w:rFonts w:ascii=\"").Append(font).Append("\" w:hAnsi=\"").Append(font).Append("\" w:hint=\"default\"/></w:rPr>");
                }
                sb.Append("</w:lvl>");
            }
            sb.Append("</w:abstractNum>");
        }
        foreach (var number in _lists.Values) sb.Append("<w:num w:numId=\"").Append(number).Append("\"><w:abstractNumId w:val=\"").Append(number).Append("\"/></w:num>");
        _package.SetText("word/numbering.xml", sb.Append("</w:numbering>").ToString(), "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml");
        _package.AddRel(Main, "numbering", "word/numbering.xml");
    }
}

/// <summary>A prepared picture as the editor of Word documents takes it.</summary>
internal static class PictureFiles
{
    public static ImageData ToImage(this PictureFile file, string name = "", string description = "") => new(file.Bytes) { Name = name, Description = description };
}
