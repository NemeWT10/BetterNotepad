using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;

namespace BetterNotepad.Pdf;

public sealed class DocxWriterOptions
{
    /// <summary>Embed raster images of the pages (JPEGs are copied untouched).</summary>
    public bool IncludeImages { get; init; } = true;
    public long MaxImagePixels { get; init; } = 30_000_000;
}

/// <summary>
/// Built-in PDF -> DOCX converter (used when Word is not installed): one Word section per PDF page (same page size and margins),
/// paragraphs rebuilt from the extracted lines (line breaks merged, hyphenation removed, indents / alignment / font size / bold
/// approximated from geometry) and page images in reading order. The few parts of the file are written directly; pictures go
/// into it one by one as they come, so large PDFs stay cheap.
/// No tables, columns or vector graphics - for those Microsoft Word gives better results.
/// </summary>
public static class FallbackDocxWriter
{
    private const double TwipsPerPoint = 20;
    private const double EmuPerPoint = 12700;

    private sealed record Line(PdfRect Box, string Text, double Size, bool Bold);

    private sealed class Para
    {
        public readonly List<Line> Lines = [];
        public PdfRect Box;
    }

    private abstract record Block(float Top, float Bottom);
    private sealed record TextBlock(Para Para, float Top2, float Bottom2) : Block(Top2, Bottom2);
    private sealed record ImageBlock(PdfPageImage Image, float Top2, float Bottom2) : Block(Top2, Bottom2);

    private static readonly Regex s_bullet = new(@"^\s*([•●◦▪■□‣∙·\-–—\*]|\d{1,3}[.)]|[A-Za-z][.)]|\(\d{1,3}\)|\([a-zA-Z]\))(\s|$)", RegexOptions.Compiled);
    private static readonly Regex s_badXml = new(@"[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]", RegexOptions.Compiled);

    public static async Task<PdfToWordResult> WriteAsync(PdfDocumentHandle pdf, string docxPath, DocxWriterOptions? options = null,
        IProgress<int>? progress = null, CancellationToken ct = default)
    {
        options ??= new DocxWriterOptions();
        string full = Path.GetFullPath(docxPath);
        string tmp = Path.Combine(Path.GetDirectoryName(full) ?? ".", "~bn_" + Guid.NewGuid().ToString("N")[..8] + ".docx");
        int paragraphs = 0, images = 0;
        try
        {
            using (var zip = ZipFile.Open(tmp, ZipArchiveMode.Create))
            {
                var body = new StringBuilder();
                var rels = new StringBuilder(Declaration + "<Relationships xmlns=\"" + PackageRels + "\"><Relationship Id=\"rId1\" Type=\"" + OfficeRels + "/styles\" Target=\"styles.xml\"/>");
                using var document = new MemoryStream(); // only one part of the zip can be open at a time, and the pictures come in between
                using (var w = new StreamWriter(document, Utf8, 32 << 10, leaveOpen: true))
                {
                    w.Write(Declaration + "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"" + OfficeRels + "\" xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"><w:body>");
                    for (int p = 0; p < pdf.PageCount; p++)
                    {
                        ct.ThrowIfCancellationRequested();
                        var size = pdf.PageSizes[p];
                        var text = await pdf.GetPageTextLayoutAsync(p, includeFontInfo: true, ct).ConfigureAwait(false);
                        IReadOnlyList<PdfPageImage> imgs = options.IncludeImages
                            ? await pdf.GetPageImagesAsync(p, options.MaxImagePixels, ct).ConfigureAwait(false) : [];

                        var lines = ExtractLines(text);
                        var (mL, mR, mT, mB) = Margins(size, lines, imgs);
                        double textW = Math.Max(72, size.Width - mL - mR);
                        var paras = GroupParagraphs(lines, textW);
                        var blocks = Layout(paras, imgs);

                        bool last = p == pdf.PageCount - 1;
                        string section = Section(size, mL, mR, mT, mB);
                        float prevBottom = float.NaN;
                        double colLeft = lines.Count > 0 ? lines.Min(l => l.Box.Left) : mL;
                        double colRight = lines.Count > 0 ? lines.Max(l => l.Box.Right) : size.Width - mR;
                        for (int i = 0; i < blocks.Count; i++)
                        {
                            var b = blocks[i];
                            double before = float.IsNaN(prevBottom) ? 0 : Math.Clamp(b.Top - prevBottom, 0, 40);
                            string end = !last && i == blocks.Count - 1 ? section : ""; // a section ends with its last paragraph
                            switch (b)
                            {
                                case TextBlock tb:
                                    AddParagraph(body, tb.Para, mL, colLeft, colRight, textW, before, end);
                                    paragraphs++;
                                    break;
                                case ImageBlock ib:
                                    images++;
                                    string name = $"media/image{images}." + (ib.Image.ContentType == "image/jpeg" ? "jpeg" : "png");
                                    using (var to = zip.CreateEntry("word/" + name, CompressionLevel.Fastest).Open()) to.Write(ib.Image.Data);
                                    rels.Append(CultureInfo.InvariantCulture, $"<Relationship Id=\"rId{images + 1}\" Type=\"{OfficeRels}/image\" Target=\"{name}\"/>");
                                    AddImageParagraph(body, images, ib.Image, mL, textW, size.Height - mT - mB - 6, before, end);
                                    break;
                            }
                            prevBottom = b.Bottom;
                        }
                        if (blocks.Count == 0) body.Append(last ? "<w:p/>" : "<w:p><w:pPr>" + section + "</w:pPr></w:p>");
                        if (last) body.Append(section);
                        w.Write(body);
                        body.Clear();
                        progress?.Report(p + 1);
                    }
                    if (pdf.PageCount == 0) w.Write("<w:p/>");
                    w.Write("</w:body></w:document>");
                }
                document.Position = 0;
                using (var to = zip.CreateEntry("word/document.xml").Open()) document.CopyTo(to);
                AddPart(zip, "word/_rels/document.xml.rels", rels.Append("</Relationships>").ToString());
                AddPart(zip, "word/styles.xml", Styles);
                AddPart(zip, "docProps/core.xml", CoreProperties(pdf.Metadata));
                AddPart(zip, "_rels/.rels", Declaration + "<Relationships xmlns=\"" + PackageRels + "\"><Relationship Id=\"rId1\" Type=\"" + OfficeRels + "/officeDocument\" Target=\"word/document.xml\"/>"
                    + "<Relationship Id=\"rId2\" Type=\"" + PackageRels + "/metadata/core-properties\" Target=\"docProps/core.xml\"/></Relationships>");
                AddPart(zip, "[Content_Types].xml", ContentTypes);
            }
            File.Move(tmp, full, true);
            return new PdfToWordResult { Status = PdfToWordStatus.Ok, Method = PdfToWordMethod.BuiltIn, OutputPath = full, Pages = pdf.PageCount, Paragraphs = paragraphs, Images = images };
        }
        catch (OperationCanceledException)
        {
            TryDelete(tmp);
            return new PdfToWordResult { Status = PdfToWordStatus.Canceled, Method = PdfToWordMethod.None, OutputPath = full };
        }
        catch (Exception ex)
        {
            TryDelete(tmp);
            return new PdfToWordResult { Status = PdfToWordStatus.Failed, Method = PdfToWordMethod.None, OutputPath = full, Detail = ex.GetType().Name + ": " + ex.Message, Error = ex };
        }
    }

    private static void TryDelete(string p) { try { File.Delete(p); } catch { } }

    // ------------------------------------------------------------ parts of the file

    private static readonly UTF8Encoding Utf8 = new(encoderShouldEmitUTF8Identifier: false);

    private const string Declaration = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>";
    private const string OfficeRels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string PackageRels = "http://schemas.openxmlformats.org/package/2006/relationships";

    private const string ContentTypes = Declaration + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
        + "<Default Extension=\"xml\" ContentType=\"application/xml\"/><Default Extension=\"jpeg\" ContentType=\"image/jpeg\"/><Default Extension=\"png\" ContentType=\"image/png\"/>"
        + "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>"
        + "<Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>"
        + "<Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/></Types>";

    private const string Styles = Declaration + "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:docDefaults><w:rPrDefault><w:rPr>"
        + "<w:rFonts w:ascii=\"Calibri\" w:hAnsi=\"Calibri\" w:eastAsia=\"Calibri\" w:cs=\"Calibri\"/><w:sz w:val=\"22\"/><w:szCs w:val=\"22\"/><w:lang w:val=\"en-US\" w:eastAsia=\"en-US\" w:bidi=\"ar-SA\"/></w:rPr></w:rPrDefault>"
        + "<w:pPrDefault><w:pPr><w:spacing w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr></w:pPrDefault></w:docDefaults>"
        + "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/><w:qFormat/></w:style></w:styles>";

    private static void AddPart(ZipArchive zip, string name, string xml)
    {
        using var w = new StreamWriter(zip.CreateEntry(name).Open(), Utf8);
        w.Write(xml);
    }

    private static string CoreProperties(PdfMetadata meta)
    {
        static string Element(string name, string? value) => string.IsNullOrEmpty(value) ? "" : $"<{name}>{Escaped(s_badXml.Replace(value, " "))}</{name}>";
        string created = (meta.CreationDate?.UtcDateTime ?? DateTime.UtcNow).ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);
        return Declaration + "<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">"
            + Element("dc:title", meta.Title) + Element("dc:subject", meta.Subject) + Element("dc:creator", meta.Author) + Element("cp:keywords", meta.Keywords)
            + $"<dcterms:created xsi:type=\"dcterms:W3CDTF\">{created}</dcterms:created></cp:coreProperties>";
    }

    private static string Escaped(string text) => text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");

    // ------------------------------------------------------------ geometry / text analysis

    private static List<Line> ExtractLines(PdfPageText t)
    {
        var res = new List<Line>();
        string s = t.Text;
        int i = 0;
        while (i <= s.Length)
        {
            int e = i;
            while (e < s.Length && s[e] is not ('\r' or '\n')) e++;
            if (e > i)
            {
                PdfRect box = default;
                double sizeSum = 0; int n = 0, bold = 0;
                for (int k = i; k < e; k++)
                {
                    char c = s[k];
                    if (char.IsWhiteSpace(c)) continue;
                    var b = t.CharBoxes[k];
                    if (!b.IsEmpty) box = box.Union(b);
                    if (t.FontSizes != null && t.FontSizes[k] > 0) { sizeSum += t.FontSizes[k]; n++; if (t.Bold![k]) bold++; }
                }
                string line = Clean(s[i..e]);
                if (line.Length > 0 && !box.IsEmpty)
                    res.Add(new Line(box, line, n > 0 ? sizeSum / n : Math.Max(6, box.Height / 1.2), n > 0 && bold * 2 > n));
            }
            i = e + 1;
            if (e < s.Length && s[e] == '\r' && i < s.Length && s[i] == '\n') i++;
            if (e >= s.Length) break;
        }
        return res;
    }

    private static string Clean(string raw)
    {
        raw = s_badXml.Replace(raw, " ");
        var sb = new StringBuilder(raw.Length);
        bool sp = false;
        foreach (char c in raw)
        {
            if (c == '\t' || (char.IsWhiteSpace(c) && c != '\u00AD')) { if (!sp && sb.Length > 0) sb.Append(' '); sp = true; }
            else { sb.Append(c); sp = false; }
        }
        return sb.ToString().TrimEnd();
    }

    private static (double L, double R, double T, double B) Margins(PdfPageSize size, List<Line> lines, IReadOnlyList<PdfPageImage> imgs)
    {
        double l = double.MaxValue, r = double.MaxValue, t = double.MaxValue, b = double.MaxValue;
        foreach (var ln in lines)
        {
            l = Math.Min(l, ln.Box.Left); r = Math.Min(r, size.Width - ln.Box.Right);
            t = Math.Min(t, ln.Box.Top); b = Math.Min(b, size.Height - ln.Box.Bottom);
        }
        foreach (var im in imgs)
        {
            l = Math.Min(l, im.Bounds.Left); r = Math.Min(r, size.Width - im.Bounds.Right);
            t = Math.Min(t, im.Bounds.Top); b = Math.Min(b, size.Height - im.Bounds.Bottom);
        }
        if (l == double.MaxValue) return (36, 36, 36, 36);
        double mx = size.Width * 0.35, my = size.Height * 0.3;
        return (Math.Clamp(l, 18, mx), Math.Clamp(r, 18, mx), Math.Clamp(t, 18, my), Math.Clamp(b, 18, my));
    }

    private static List<Para> GroupParagraphs(List<Line> lines, double textW)
    {
        var paras = new List<Para>();
        if (lines.Count == 0) return paras;
        double colRight = lines.Max(l => l.Box.Right);
        Para? cur = null;
        foreach (var c in lines)
        {
            if (cur != null && Continues(cur, c, colRight, textW)) { cur.Lines.Add(c); cur.Box = cur.Box.Union(c.Box); }
            else { cur = new Para(); cur.Lines.Add(c); cur.Box = c.Box; paras.Add(cur); }
        }
        return paras;
    }

    private static bool Continues(Para para, Line c, double colRight, double textW)
    {
        var p = para.Lines[^1];
        double h = Math.Max(p.Box.Height, c.Box.Height);
        double gap = c.Box.Top - p.Box.Bottom;
        if (Math.Abs(p.Size - c.Size) > 0.9 || p.Bold != c.Bold) return false;
        if (gap > 0.45 * h || gap < -0.9 * h || c.Box.Top < p.Box.Top) return false;
        if (s_bullet.IsMatch(c.Text)) return false;   // list item / numbered heading starts a new paragraph
        // Previous line clearly short (did not reach the right edge): paragraph ended there.
        if (p.Box.Right < colRight - 0.18 * textW)
        {
            char last = p.Text[^1];
            if (last is '.' or '!' or '?' or ':' or ';' or '…' || p.Box.Right < colRight - 0.35 * textW) return false;
        }
        double bodyLeft = para.Lines.Count >= 2 ? para.Lines[1].Box.Left : p.Box.Left;
        if (para.Lines.Count == 1)
        {
            if (c.Box.Left > p.Box.Left + h) return false;   // deeper indent: new block
        }
        else if (Math.Abs(c.Box.Left - bodyLeft) > 0.6 * h) return false;
        return true;
    }

    private static List<Block> Layout(List<Para> paras, IReadOnlyList<PdfPageImage> imgs)
    {
        var blocks = new List<Block>();
        var sortedImgs = imgs.OrderBy(i => i.Bounds.Top).ToList();
        int ii = 0;
        foreach (var p in paras)
        {
            while (ii < sortedImgs.Count && sortedImgs[ii].Bounds.Top <= p.Box.Top + 1)
            {
                var im = sortedImgs[ii++];
                blocks.Add(new ImageBlock(im, im.Bounds.Top, im.Bounds.Bottom));
            }
            blocks.Add(new TextBlock(p, p.Box.Top, p.Box.Bottom));
        }
        while (ii < sortedImgs.Count) { var im = sortedImgs[ii++]; blocks.Add(new ImageBlock(im, im.Bounds.Top, im.Bounds.Bottom)); }
        return blocks;
    }

    // ------------------------------------------------------------ paragraphs, pictures, sections

    /// <param name="section">Properties of the section that ends with this paragraph, or empty.</param>
    private static void AddParagraph(StringBuilder to, Para para, double marginLeft, double colLeft, double colRight, double textW, double spaceBeforePt, string section)
    {
        var lines = para.Lines;
        // text with line merging / de-hyphenation
        var sb = new StringBuilder();
        foreach (var l in lines)
        {
            string t = l.Text;
            if (sb.Length == 0) { sb.Append(t); continue; }
            if (sb[^1] == '\u00AD') { sb.Length--; sb.Append(t.TrimStart()); }
            else if (sb[^1] == '-' && sb.Length >= 2 && char.IsLetter(sb[^2]) && t.Length > 0 && char.IsLower(t[0])) { sb.Length--; sb.Append(t); }
            else { sb.Append(' ').Append(t); }
        }
        string text = sb.ToString().Replace("\u00AD", "");

        double size = lines.Average(l => l.Size);
        bool bold = lines.Count(l => l.Bold) * 2 > lines.Count;

        double bodyLeft = lines.Count >= 2 ? lines.Skip(1).Min(l => l.Box.Left) : lines[0].Box.Left;
        double first = lines[0].Box.Left - bodyLeft;
        double leftIndent = Math.Max(0, bodyLeft - marginLeft);
        string ind = leftIndent > 4 ? $" w:left=\"{Tw(leftIndent)}\"" : "";
        if (first > 3) ind += $" w:firstLine=\"{Tw(first)}\"";
        else if (first < -3) ind += $" w:hanging=\"{Tw(-first)}\"";

        string pPr = Spacing(spaceBeforePt);
        if (ind.Length > 0) pPr += $"<w:ind{ind}/>";
        if (DetectAlignment(para, colLeft, colRight, textW) is { } jc) pPr += $"<w:jc w:val=\"{jc}\"/>";
        int hp = (int)Math.Clamp(Math.Round(size * 2), 8, 144);
        AddProperties(to.Append("<w:p>"), pPr + section);
        to.Append("<w:r><w:rPr>").Append(bold ? "<w:b/>" : "").Append(CultureInfo.InvariantCulture, $"<w:sz w:val=\"{hp}\"/><w:szCs w:val=\"{hp}\"/></w:rPr><w:t xml:space=\"preserve\">").Append(Escaped(text)).Append("</w:t></w:r></w:p>");
    }

    private static void AddProperties(StringBuilder to, string pPr)
    {
        if (pPr.Length > 0) to.Append("<w:pPr>").Append(pPr).Append("</w:pPr>");
    }

    private static string Spacing(double beforePt) => beforePt > 2 ? $"<w:spacing w:before=\"{Tw(beforePt)}\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/>" : "";

    /// <summary>The value of w:jc, null = left.</summary>
    private static string? DetectAlignment(Para para, double colLeft, double colRight, double textW)
    {
        var lines = para.Lines;
        double colCenter = (colLeft + colRight) / 2;
        if (lines.Count <= 4 && lines.All(l => Math.Abs((l.Box.Left + l.Box.Right) / 2 - colCenter) < 3) && para.Box.Left - colLeft > 0.06 * textW)
            return "center";
        if (lines.All(l => Math.Abs(l.Box.Right - colRight) < 2) && para.Box.Left - colLeft > 0.3 * textW)
            return "right";
        if (lines.Count >= 3)
        {
            int flush = lines.Take(lines.Count - 1).Count(l => Math.Abs(l.Box.Right - colRight) < 2.5);
            if (flush >= (lines.Count - 1) * 0.7) return "both";
        }
        return null;
    }

    /// <param name="number">1 for the first picture of the document; its relationship is the one behind (rId1 is the styles).</param>
    private static void AddImageParagraph(StringBuilder to, int number, PdfPageImage img, double marginLeft, double textW, double maxH, double spaceBeforePt, string section)
    {
        double w = Math.Max(4, img.Bounds.Width), h = Math.Max(4, img.Bounds.Height);
        double k = Math.Min(1.0, Math.Min(textW / w, maxH / h));
        w *= k; h *= k;
        long cx = (long)(w * EmuPerPoint), cy = (long)(h * EmuPerPoint);

        string pPr = Spacing(spaceBeforePt);
        double off = img.Bounds.Left - marginLeft;
        double centerOff = Math.Abs((img.Bounds.Left + img.Bounds.Width / 2) - (marginLeft + textW / 2));
        if (centerOff < 8 && w < textW * 0.95) pPr += "<w:jc w:val=\"center\"/>";
        else if (off > 6) pPr += $"<w:ind w:left=\"{Tw(Math.Min(off, textW - w))}\"/>";
        AddProperties(to.Append("<w:p>"), pPr + section);
        to.Append(CultureInfo.InvariantCulture, $"<w:r><w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"{cx}\" cy=\"{cy}\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/><wp:docPr id=\"{number}\" name=\"Picture {number}\"/>");
        to.Append("<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a=\"" + Drawing + "\" noChangeAspect=\"1\"/></wp:cNvGraphicFramePr><a:graphic xmlns:a=\"" + Drawing + "\"><a:graphicData uri=\"" + Picture + "\"><pic:pic xmlns:pic=\"" + Picture + "\">");
        to.Append(CultureInfo.InvariantCulture, $"<pic:nvPicPr><pic:cNvPr id=\"0\" name=\"image{number}\"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed=\"rId{number + 1}\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>");
        to.Append(CultureInfo.InvariantCulture, $"<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{cx}\" cy=\"{cy}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>");
    }

    private const string Drawing = "http://schemas.openxmlformats.org/drawingml/2006/main", Picture = "http://schemas.openxmlformats.org/drawingml/2006/picture";

    private static string Section(PdfPageSize size, double mL, double mR, double mT, double mB)
    {
        uint w = (uint)Math.Round(size.Width * TwipsPerPoint), h = (uint)Math.Round(size.Height * TwipsPerPoint);
        return $"<w:sectPr><w:type w:val=\"nextPage\"/><w:pgSz w:w=\"{w}\" w:h=\"{h}\" w:orient=\"{(w > h ? "landscape" : "portrait")}\"/>"
            + $"<w:pgMar w:top=\"{Tw(mT)}\" w:right=\"{Tw(mR)}\" w:bottom=\"{Tw(mB)}\" w:left=\"{Tw(mL)}\" w:header=\"360\" w:footer=\"360\" w:gutter=\"0\"/></w:sectPr>";
    }

    private static string Tw(double pt) => ((long)Math.Round(pt * TwipsPerPoint)).ToString(CultureInfo.InvariantCulture);
}
