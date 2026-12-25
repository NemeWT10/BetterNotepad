using System.Text;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Writing;

namespace BetterNotepad.Office.Tests.Word;

/// <summary>Documents for the tests: one with a bit of everything, the same as other programs would write it, and the corpus when it is there.</summary>
internal static class Samples
{
    /// <summary>A PNG of two pixels, red and blue.</summary>
    public static readonly byte[] Png = MakePng();

    private static byte[] MakePng()
    {
        using var packed = new MemoryStream();
        using (var z = new System.IO.Compression.ZLibStream(packed, System.IO.Compression.CompressionLevel.Optimal, true)) z.Write([0, 220, 40, 40, 40, 80, 220]);
        return [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, .. Chunk("IHDR", [0, 0, 0, 2, 0, 0, 0, 1, 8, 2, 0, 0, 0]), .. Chunk("IDAT", packed.ToArray()), .. Chunk("IEND", [])];

        static byte[] Chunk(string type, byte[] data)
        {
            byte[] body = [.. Encoding.ASCII.GetBytes(type), .. data];
            var result = new byte[body.Length + 8];
            System.Buffers.Binary.BinaryPrimitives.WriteInt32BigEndian(result, data.Length);
            body.CopyTo(result, 4);
            System.Buffers.Binary.BinaryPrimitives.WriteUInt32BigEndian(result.AsSpan(body.Length + 4), ZipOutput.Crc32(body));
            return result;
        }
    }

    private static string Field(string code, string result) =>
        $"<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> {code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>{result}<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";

    private static string R(string text, string rpr = "") => $"<w:r>{(rpr.Length > 0 ? "<w:rPr>" + rpr + "</w:rPr>" : "")}<w:t xml:space=\"preserve\">{text}</w:t></w:r>";

    private const string Inline = "<w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"914400\" cy=\"457200\"/><wp:docPr id=\"1\" name=\"Picture 1\" descr=\"A dot\"/>"
        + "<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">"
        + "<pic:nvPicPr><pic:cNvPr id=\"1\" name=\"dot.png\"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed=\"rId20\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>"
        + "<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"914400\" cy=\"457200\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>";

    private const string TextBox = "<mc:AlternateContent><mc:Choice Requires=\"wps\"><w:drawing><wp:anchor distT=\"45720\" distB=\"45720\" distL=\"114300\" distR=\"114300\" simplePos=\"0\" relativeHeight=\"251659264\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\">"
        + "<wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"column\"><wp:posOffset>100000</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>50000</wp:posOffset></wp:positionV><wp:extent cx=\"2000000\" cy=\"800000\"/>"
        + "<wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/><wp:wrapSquare wrapText=\"bothSides\"/><wp:docPr id=\"2\" name=\"Text Box 2\"/><wp:cNvGraphicFramePr/><a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">"
        + "<a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp><wps:cNvSpPr txBox=\"1\"/><wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"2000000\" cy=\"800000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></wps:spPr>"
        + "<wps:txbx><w:txbxContent><w:p><w:r><w:t>In a box</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice>"
        + "<mc:Fallback><w:pict><v:shape id=\"b\" style=\"width:100pt;height:40pt\"><v:textbox><w:txbxContent><w:p><w:r><w:t>In a box</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent>";

    private const string Math = "<m:oMath><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:oMath>";

    private static string Body() =>
        "<w:p w14:paraId=\"10000001\" w:rsidR=\"00AA00BB\"><w:pPr><w:pStyle w:val=\"Title\"/></w:pPr>" + R("The title of it all") + "</w:p>\n  "
        + "<w:sdt><w:sdtPr><w:id w:val=\"123\"/><w:docPartObj><w:docPartGallery w:val=\"Table of Contents\"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent><w:p><w:pPr><w:pStyle w:val=\"TOCHeading\"/></w:pPr>" + R("Contents") + "</w:p>"
        + "<w:p><w:pPr><w:pStyle w:val=\"TOC1\"/><w:tabs><w:tab w:val=\"right\" w:leader=\"dot\" w:pos=\"9062\"/></w:tabs></w:pPr><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC \\o \"1-3\" \\h \\z \\u </w:instrText></w:r>"
        + "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:hyperlink w:anchor=\"_Toc1\" w:history=\"1\">" + R("First chapter", "<w:rStyle w:val=\"Hyperlink\"/>") + "<w:r><w:tab/></w:r>"
            + Field("PAGEREF _Toc1 \\h", R("1")) + "</w:hyperlink></w:p>"
        + "<w:p><w:pPr><w:pStyle w:val=\"TOC1\"/></w:pPr><w:hyperlink w:anchor=\"_Toc2\">" + R("Second chapter") + "<w:r><w:tab/></w:r>" + Field("PAGEREF _Toc2 \\h", R("2"))
            + "</w:hyperlink></w:p><w:p><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p></w:sdtContent></w:sdt>"
        + "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:bookmarkStart w:id=\"0\" w:name=\"_Toc1\"/>" + R("First chapter") + "<w:bookmarkEnd w:id=\"0\"/></w:p>\r\n"
        + "<w:p><w:pPr><w:jc w:val=\"both\"/><w:rPr><w:b/></w:rPr></w:pPr>" + R("Plain and ") + R("bold", "<w:b/><w:bCs/>") + R(" and ") + R("italic red",
            "<w:i/><w:color w:val=\"FF0000\"/><w:sz w:val=\"28\"/>") + "<w:proofErr w:type=\"spellStart\"/>" + R(" zażółć gęślą jaźń ")
        + "<w:proofErr w:type=\"spellEnd\"/><w:hyperlink r:id=\"rId21\" w:tooltip=\"tip\">" + R("a link", "<w:rStyle w:val=\"Hyperlink\"/>") + "</w:hyperlink>" + R(" &amp; &lt;more&gt;. ")
            + "<w:commentRangeStart w:id=\"0\"/>" + R("commented") + "<w:commentRangeEnd w:id=\"0\"/>"
        + "<w:r><w:rPr><w:rStyle w:val=\"CommentReference\"/></w:rPr><w:commentReference w:id=\"0\"/></w:r>" + R(" note")
            + "<w:r><w:rPr><w:rStyle w:val=\"FootnoteReference\"/></w:rPr><w:footnoteReference w:id=\"1\"/></w:r>" + R(" end")
        + "<w:r><w:rPr><w:rStyle w:val=\"FootnoteReference\"/></w:rPr><w:endnoteReference w:id=\"1\"/></w:r>" + R(".") + "</w:p>"
        + "<w:p><w:r><w:t>Tabs</w:t><w:tab/><w:t>and</w:t><w:br/><w:t>breaks</w:t><w:noBreakHyphen/><w:t>x</w:t><w:softHyphen/><w:t>y</w:t><w:sym w:font=\"Wingdings\" w:char=\"F04A\"/></w:r><w:r>"
            + Inline + "</w:r><w:r><w:rPr><w:noProof/></w:rPr>" + TextBox + "</w:r></w:p>"
        + "<w:p>" + R("An equation ") + Math + R(" in the line, a date ") + "<w:fldSimple w:instr=\" DATE \\@ &quot;d.MM.yyyy&quot; \">" + R("1.02.2025") + "</w:fldSimple>" + R(" and a ")
            + "<w:sdt><w:sdtPr><w:alias w:val=\"Name\"/><w:id w:val=\"77\"/><w:text/></w:sdtPr><w:sdtContent>" + R("control")
        + "</w:sdtContent></w:sdt>" + R(" with ") + "<w:ins w:id=\"90\" w:author=\"Author\" w:date=\"2025-01-01T00:00:00Z\">" + R("new")
            + "</w:ins><w:del w:id=\"91\" w:author=\"Author\" w:date=\"2025-01-01T00:00:00Z\"><w:r><w:delText>old</w:delText></w:r></w:del>"
        + "<w:smartTag w:uri=\"urn:x\" w:element=\"place\"><w:smartTagPr><w:attr w:name=\"a\" w:val=\"b\"/></w:smartTagPr>" + R(" text") + "</w:smartTag></w:p>"
        + "<w:p><m:oMathPara>" + Math + "</m:oMathPara></w:p>" // Word refuses one that stands in the body itself
        + "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr>" + R("One") + "</w:p><w:p><w:pPr><w:numPr><w:ilvl w:val=\"1\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr>"
            + R("Sub") + "</w:p><w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr></w:p>"
        + "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:bookmarkStart w:id=\"5\" w:name=\"_Toc2\"/>" + R("Second chapter") + "<w:bookmarkEnd w:id=\"5\"/></w:p>"
        + "<w:tbl><w:tblPr><w:tblStyle w:val=\"TableGrid\"/><w:tblW w:w=\"0\" w:type=\"auto\"/><w:tblLook w:val=\"04A0\" w:firstRow=\"1\" w:lastRow=\"0\" w:firstColumn=\"1\" w:lastColumn=\"0\" w:noHBand=\"0\" w:noVBand=\"1\"/><w:tblCaption w:val=\"Kept\"/></w:tblPr>"
        + "<w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid>\n"
        + "<w:tr w:rsidR=\"00AA00BB\"><w:trPr><w:tblHeader/></w:trPr>" + Cell("3000", "Head A") + Cell("3000", "Head B") + Cell("3000", "Head C") + "</w:tr>\n"
        + "<w:tr><w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/><w:vMerge w:val=\"restart\"/><w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"DDEEFF\"/></w:tcPr><w:p>" + R("Tall")
            + "</w:p></w:tc><w:tc><w:tcPr><w:tcW w:w=\"6000\" w:type=\"dxa\"/><w:gridSpan w:val=\"2\"/></w:tcPr><w:p>" + R("Wide") + "</w:p>"
        + "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"1000\"/><w:gridCol w:w=\"1000\"/></w:tblGrid><w:tr>" + Cell("1000", "n1") + Cell("1000", "n2")
            + "</w:tr></w:tbl><w:p/></w:tc></w:tr>"
        + "<w:tr><w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/><w:vMerge/></w:tcPr><w:p/></w:tc>" + Cell("3000", "x") + Cell("3000", "y") + "</w:tr>"
        + "<w:sdt><w:sdtPr><w:id w:val=\"9\"/></w:sdtPr><w:sdtContent><w:tr>" + Cell("3000", "r1") + Cell("3000", "r2") + Cell("3000", "r3") + "</w:tr></w:sdtContent></w:sdt></w:tbl>"
        + "<w:p><w:pPr><w:pStyle w:val=\"Caption\"/></w:pPr>" + R("Table ") + Field("SEQ Table \\* ARABIC", R("1")) + R(". Values") + "</w:p>"
        + "<w:p><w:pPr><w:sectPr><w:headerReference w:type=\"default\" r:id=\"rId10\"/><w:footerReference w:type=\"default\" r:id=\"rId11\"/><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1417\" w:right=\"1417\" w:bottom=\"1417\" w:left=\"1417\" w:header=\"708\" w:footer=\"708\" w:gutter=\"0\"/><w:cols w:space=\"708\"/></w:sectPr></w:pPr>"
        + R("Last of the section") + "</w:p><w:bookmarkStart w:id=\"7\" w:name=\"between\"/><w:p>" + R("After the break ") + "</w:p><w:bookmarkEnd w:id=\"7\"/><w:p/>"
        + "<w:p><w:pPr><w:pBdr><w:top w:val=\"single\" w:sz=\"4\" w:space=\"1\" w:color=\"auto\"/></w:pBdr><w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"FFFF00\"/><w:spacing w:before=\"120\" w:after=\"240\" w:line=\"360\" w:lineRule=\"auto\"/><w:ind w:left=\"720\" w:hanging=\"360\"/></w:pPr>"
        + R("The end", "<w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:cs=\"Arial\"/><w:u w:val=\"double\" w:color=\"00FF00\"/><w:highlight w:val=\"yellow\"/><w:vertAlign w:val=\"superscript\"/><w:lang w:val=\"pl-PL\"/>") + "</w:p>"
        + "<w:sectPr w:rsidR=\"00AA00BB\"><w:headerReference w:type=\"default\" r:id=\"rId10\"/><w:pgSz w:w=\"16838\" w:h=\"11906\" w:orient=\"landscape\"/><w:pgMar w:top=\"1417\" w:right=\"1417\" w:bottom=\"1417\" w:left=\"1417\" w:header=\"708\" w:footer=\"708\" w:gutter=\"0\"/><w:cols w:num=\"2\" w:space=\"708\"/><w:docGrid w:linePitch=\"360\"/></w:sectPr>";

    private static string Cell(string width, string text) => $"<w:tc><w:tcPr><w:tcW w:w=\"{width}\" w:type=\"dxa\"/></w:tcPr><w:p>{R(text)}</w:p></w:tc>";

    private const string Wordprocessing = "application/vnd.openxmlformats-officedocument.wordprocessingml.";

    private static string Fill(string root, string content)
    {
        var t = Templates.Root(root, false);
        return t.Insert(t.LastIndexOf("</", StringComparison.Ordinal), content);
    }

    /// <summary>A document with everything the model knows and some things it does not.</summary>
    public static OfficePackage Rich()
    {
        using var p = NewDocument.Create("pl-PL");
        p.SetText("word/document.xml", Fill("w:document", "<w:body>" + Body() + "</w:body>"));
        p.SetPart("word/media/image1.png", Png, "image/png");
        p.SetText("word/header1.xml", Fill("w:hdr", "<w:p><w:pPr><w:pStyle w:val=\"Header\"/></w:pPr>" + R("A header") + "</w:p>"), Wordprocessing + "header+xml");
        p.SetText("word/footer1.xml", Fill("w:ftr", "<w:p><w:pPr><w:pStyle w:val=\"Footer\"/><w:jc w:val=\"center\"/></w:pPr>" + R("Page ") + Field("PAGE", R("1")) + "</w:p>"), Wordprocessing
            + "footer+xml");
        const string sep = "<w:p><w:r><w:separator/></w:r></w:p>", cont = "<w:p><w:r><w:continuationSeparator/></w:r></w:p>";
        p.SetText("word/footnotes.xml", Fill("w:footnotes",
            $"<w:footnote w:type=\"separator\" w:id=\"-1\">{sep}</w:footnote><w:footnote w:type=\"continuationSeparator\" w:id=\"0\">{cont}</w:footnote>"
            + "<w:footnote w:id=\"1\"><w:p><w:pPr><w:pStyle w:val=\"FootnoteText\"/></w:pPr><w:r><w:rPr><w:rStyle w:val=\"FootnoteReference\"/></w:rPr><w:footnoteRef/></w:r>" + R(" The footnote.")
                + "</w:p></w:footnote>"), Wordprocessing + "footnotes+xml");
        p.SetText("word/endnotes.xml", Fill("w:endnotes", $"<w:endnote w:type=\"separator\" w:id=\"-1\">{sep}</w:endnote><w:endnote w:type=\"continuationSeparator\" w:id=\"0\">{cont}</w:endnote>"
            + "<w:endnote w:id=\"1\"><w:p>" + R("The endnote.") + "</w:p></w:endnote>"), Wordprocessing + "endnotes+xml");
        p.SetText("word/comments.xml", Fill("w:comments",
            "<w:comment w:id=\"0\" w:author=\"Author\" w:date=\"2025-01-02T03:04:05Z\" w:initials=\"A\"><w:p w14:paraId=\"20000001\"><w:r><w:rPr><w:sz w:val=\"16\"/></w:rPr><w:annotationRef/></w:r>"
            + R("Really?") + "</w:p></w:comment>"), Wordprocessing + "comments+xml");
        p.SetText("word/commentsExtended.xml", Fill("w15:commentsEx", "<w15:commentEx w15:paraId=\"20000001\" w15:done=\"0\"/>"), Wordprocessing + "commentsExtended+xml");
        p.SetText("word/numbering.xml", Fill("w:numbering", "<w:abstractNum w:abstractNumId=\"0\"><w:nsid w:val=\"11111111\"/><w:multiLevelType w:val=\"multilevel\"/>"
            + "<w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/><w:lvlJc w:val=\"left\"/><w:pPr><w:ind w:left=\"720\" w:hanging=\"360\"/></w:pPr></w:lvl>"
            + "<w:lvl w:ilvl=\"1\"><w:start w:val=\"1\"/><w:numFmt w:val=\"lowerLetter\"/><w:lvlText w:val=\"%2)\"/><w:lvlJc w:val=\"left\"/><w:pPr><w:ind w:left=\"1440\" w:hanging=\"360\"/></w:pPr></w:lvl></w:abstractNum>"
            + "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num>"), Wordprocessing + "numbering+xml");
        p.SetText("customXml/item1.xml", "<?xml version=\"1.0\"?><stuff xmlns=\"urn:stuff\">kept</stuff>");
        (string Id, string Kind, string Target, bool External)[] links =
        [
            ("rId10", "header", "header1.xml", false), ("rId11", "footer", "footer1.xml", false), ("rId12", "footnotes", "footnotes.xml", false), ("rId13", "endnotes", "endnotes.xml", false),
            ("rId14", "comments", "comments.xml", false), ("rId15", "numbering", "numbering.xml", false), ("rId16", "customXml", "../customXml/item1.xml", false),
            ("rId17", "http://schemas.microsoft.com/office/2011/relationships/commentsExtended", "commentsExtended.xml", false), ("rId20", "image", "media/image1.png", false),
            ("rId21", "hyperlink", "https://example.org/?a=1&amp;b=2", true),
        ];
        const string rels = "word/_rels/document.xml.rels";
        var text = p.ReadText(rels);
        p.SetText(rels, text.Insert(text.LastIndexOf("</", StringComparison.Ordinal), string.Concat(links.Select(l =>
            $"<Relationship Id=\"{l.Id}\" Type=\"{(l.Kind.Contains(':') ? l.Kind : OfficePackage.DocRels + l.Kind)}\" Target=\"{l.Target}\"{(l.External ? " TargetMode=\"External\"" : "")}/>"))));
        return OfficePackage.Open(p.ToBytes());
    }

    // ───────────── the same from other programs ─────────────

    /// <summary>Every XML part rewritten by a function of its name and text.</summary>
    private static OfficePackage Rewritten(OfficePackage of, Func<string, string, string> change)
    {
        using var p = of;
        using var ms = new MemoryStream();
        using (var zip = new System.IO.Compression.ZipArchive(ms, System.IO.Compression.ZipArchiveMode.Create, true))
            foreach (var name in p.PartNames.ToList())
            {
                using var s = zip.CreateEntry(name).Open();
                s.Write(name.EndsWith(".xml", StringComparison.Ordinal) || name.EndsWith(".rels", StringComparison.Ordinal) ? Encoding.UTF8.GetBytes(change(name, p.ReadText(name)))
                    : p.ReadBytes(name));
            }
        return OfficePackage.Open(ms.ToArray());
    }

    private static bool IsWordPart(string name) => name.StartsWith("word/", StringComparison.Ordinal) && !name.EndsWith(".rels", StringComparison.Ordinal) && !name.Contains("theme",
        StringComparison.Ordinal);

    /// <summary>Prefixes as an XML library without a feeling for them writes them: ns0, ns1…</summary>
    public static OfficePackage OddPrefixes() => Rewritten(Rich(), (name, xml) =>
    {
        if (!IsWordPart(name)) return xml;
        foreach (var (from, to) in new[] { ("w", "ns0"), ("r", "ns1"), ("m", "ns2"), ("wp", "ns3"), ("w14", "ns4") })
            xml = Regex.Replace(Regex.Replace(xml, $@"(</?|\s){from}:(?=[A-Za-z])", $"$1{to}:"), $@"xmlns:{from}=", $"xmlns:{to}=");
        return xml.Replace("mc:Ignorable=\"w14 w15 wp14\"", "mc:Ignorable=\"ns4 w15 wp14\"", StringComparison.Ordinal);
    });

    /// <summary>WordprocessingML as the default namespace: elements without any prefix.</summary>
    public static OfficePackage DefaultNamespace() => Rewritten(Rich(), (name, xml) =>
        !IsWordPart(name) ? xml : Regex.Replace(xml, "(</?)w:", "$1").Replace("xmlns:w=", "xmlns=\"" + Namespaces.W + "\" xmlns:w=", StringComparison.Ordinal));

    /// <summary>ISO strict: other addresses for the same namespaces.</summary>
    public static OfficePackage Strict() => Rewritten(Rich(), (_, xml) =>
    {
        foreach (var p in new[] { "w", "r", "m", "wp", "a", "pic" }) xml = xml.Replace("\"" + Namespaces.UriOf(p) + "\"", "\"" + Namespaces.StrictUriOf(p) + "\"", StringComparison.Ordinal);
        return xml.Replace(OfficePackage.DocRels, "http://purl.oclc.org/ooxml/officeDocument/relationships/", StringComparison.Ordinal).Replace("<w:ind w:left=", "<w:ind w:start=",
            StringComparison.Ordinal);
    });

    /// <summary>A long document: chapters with paragraphs, some tables. 1500 paragraphs are about 60 pages of text.</summary>
    public static OfficePackage Long(int paragraphs)
    {
        var sb = new StringBuilder("<w:body>");
        for (var i = 0; i < paragraphs; i++)
        {
            if (i % 25 == 0) sb.Append("<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr>").Append(R($"Chapter {i / 25 + 1}")).Append("</w:p>");
            if (i % 60 == 30)
                sb.Append("<w:tbl><w:tblPr><w:tblStyle w:val=\"TableGrid\"/><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4500\"/><w:gridCol w:w=\"4500\"/></w:tblGrid>")
                    .Append(string.Concat(Enumerable.Range(0, 8).Select(r => "<w:tr>" + Cell("4500", $"row {r}") + Cell("4500", $"value {r * i}") + "</w:tr>"))).Append("</w:tbl>");
            sb.Append("<w:p><w:pPr><w:jc w:val=\"both\"/></w:pPr>").Append(R("Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. ")).Append(R("Ut enim ad minim veniam", "<w:b/>"))
                .Append(R($", quis nostrud exercitation {i} ullamco laboris nisi ut aliquip ex ea commodo consequat.")).Append("</w:p>");
        }
        sb.Append("<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1417\" w:right=\"1417\" w:bottom=\"1417\" w:left=\"1417\" w:header=\"708\" w:footer=\"708\" w:gutter=\"0\"/><w:cols w:space=\"708\"/></w:sectPr></w:body>");
        using var p = NewDocument.Create("pl-PL");
        p.SetText("word/document.xml", Fill("w:document", sb.ToString()));
        return OfficePackage.Open(p.ToBytes());
    }

    // ───────────── all of them ─────────────

    private static readonly (string Name, Func<OfficePackage> Make)[] Own =
    [
        ("rich", Rich), ("odd prefixes", OddPrefixes), ("default namespace", DefaultNamespace), ("strict", Strict), ("new", () => NewDocument.Create("en-US", "Somebody")), ("long", () => Long(200)), ("boxes", Boxes),
    ];

    /// <summary>Text boxes and shapes of every kind, also in a header.</summary>
    internal static OfficePackage Boxes()
    {
        var p = NewDocument.Create("pl-PL");
        p.SetText("word/document.xml", p.ReadText("word/document.xml").Replace("<w:p/>", string.Concat(WordViews.BoxSamples.All), StringComparison.Ordinal));
        var e = new DocumentEditor(WordReader.Read(p), p);
        e.EditHeader(HeaderKind.Default, false);
        e.TypeText("nagłówek");
        var d = e.Document;
        var bytes = WordWriter.Save(d, p);
        var q = OfficePackage.Open(bytes);
        var header = q.PartNames.First(static n => n.StartsWith("word/header", StringComparison.Ordinal));
        q.SetText(header, q.ReadText(header).Replace("</w:p>", WordViews.BoxSamples.Float(WordViews.BoxSamples.Shape(120, 30, WordViews.BoxSamples.P("pole w nagłówku")), 120, 30, 200, 0) + "</w:p>", StringComparison.Ordinal));
        return OfficePackage.Open(q.ToBytes());
    }

    private static readonly string? CorpusFolder = FindCorpus();

    /// <summary>The corpus lies next to the sources (not in the repository) on machines that have it.</summary>
    private static string? FindCorpus()
    {
        for (var d = new DirectoryInfo(AppContext.BaseDirectory); d is not null; d = d.Parent)
            foreach (var sub in new[] { "artifacts/office-corpus/docx", "corpus/docx" })
                if (Path.Combine(d.FullName, sub) is var folder && Directory.Exists(folder) && Directory.EnumerateFiles(folder, "*.docx").Any()) return folder;
        return null;
    }

    public static IEnumerable<string> CorpusFiles => CorpusFolder is null ? [] : Directory.EnumerateFiles(CorpusFolder, "*.docx", SearchOption.AllDirectories).Where(f =>
        !Path.GetFileName(f).StartsWith('~')).Order();

    public static IEnumerable<object[]> Names => Own.Select(o => o.Name).Concat(CorpusFiles.Select(f => Path.GetRelativePath(CorpusFolder!, f))).Select(n => new object[] { n });

    public static OfficePackage Open(string name) =>
        Own.FirstOrDefault(o => o.Name == name) is { Make: { } make } ? make() : OfficePackage.Open(Path.Combine(CorpusFolder!, name));
}
