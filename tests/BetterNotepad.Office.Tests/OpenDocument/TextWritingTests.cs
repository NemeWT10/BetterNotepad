using System.Text;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Tests.Word;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;

namespace BetterNotepad.Office.Tests.OpenDocument;

/// <summary>Documents written as OpenDocument texts: the files hold together, and what is read from them is what was written.</summary>
public class TextWritingTests
{
    private static readonly OpenDocumentConverter Converter = new();

    public static TheoryData<string> LibreFiles() => [.. TextReadingTests.Files()];

    public static TheoryData<string> Documents() => [.. Samples.Names.Select(n => (string)n[0])];

    private static WordDocument Document(byte[] docx) => WordReader.Read(OfficePackage.Open(docx));

    private static byte[] FromOdf(byte[] file, ForeignFormat format = ForeignFormat.Odt) => Converter.Read(format, file, new ForeignOptions()).Bytes;

    /// <summary>A document with these paragraphs; the rest is that of the sample with everything.</summary>
    private static byte[] Docx(string body)
    {
        var package = Samples.Rich();
        var xml = package.ReadText("word/document.xml");
        var from = xml.IndexOf("<w:body>", StringComparison.Ordinal) + 8;
        package.SetText("word/document.xml", xml[..from] + body + "<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1417\" w:right=\"1417\" w:bottom=\"1417\" w:left=\"1417\" w:header=\"708\" w:footer=\"708\" w:gutter=\"0\"/></w:sectPr></w:body></w:document>");
        return package.ToBytes();
    }

    private static string P(string runs, string props = "") => $"<w:p>{(props.Length == 0 ? "" : $"<w:pPr>{props}</w:pPr>")}{runs}</w:p>";

    private static string R(string text, string props = "") => $"<w:r>{(props.Length == 0 ? "" : $"<w:rPr>{props}</w:rPr>")}<w:t xml:space=\"preserve\">{text}</w:t></w:r>";

    private static (string Content, WordDocument Back, IReadOnlyList<ForeignLoss> Losses) Around(string body)
    {
        var written = Converter.Write(ForeignFormat.Fodt, Docx(body), new ForeignOptions());
        return (Encoding.UTF8.GetString(written.Bytes), Document(FromOdf(written.Bytes, ForeignFormat.Fodt)), written.Losses);
    }

    /// <summary>What a document shows, in lines: texts with the looks of their letters, numbers, tables, sections.</summary>
    private static string Shown(WordDocument d)
    {
        var sb = new StringBuilder();
        var numbers = TextReadingTests.Numbers(d);
        void Walk(IEnumerable<Block> blocks, string indent)
        {
            foreach (var b in blocks)
            {
                if (b is Table t)
                {
                    sb.AppendLine($"{indent}table {string.Join(' ', t.Grid)}");
                    foreach (var r in t.Rows)
                    {
                        sb.AppendLine($"{indent} row head {r.Props.Header} split {r.Props.CantSplit} height {r.Props.Height} {r.Props.HeightRule}");
                        foreach (var c in r.Cells)
                        {
                            sb.AppendLine($"{indent}  cell {c.Props.Span} {c.Props.Merge} {c.Props.VAlign} {c.Props.Shading}");
                            Walk(c.Blocks, indent + "   ");
                        }
                    }
                    continue;
                }
                if (b is not Paragraph p) continue;
                var f = d.Styles.Resolve(p.Props);
                sb.Append($"{indent}{d.Styles.Get(f.StyleId)?.Name}|{numbers.GetValueOrDefault(p)}|{f.Align}|{f.IndentStart},{f.IndentEnd},{f.IndentFirst}|{f.SpaceBefore},{f.SpaceAfter},{f.Line},{f.LineRule}|{f.KeepNext},{f.KeepLines},{f.PageBreakBefore}|");
                sb.Append(string.Join(';', f.Tabs.Select(x => $"{x.Kind}{x.Position}"))).Append('|');
                var from = 0;
                var last = "";
                foreach (var r in p.Runs)
                {
                    var l = d.Styles.Resolve(r.Props, f.StyleId);
                    var look = $"{l.Size}{(l.Bold ? "b" : "")}{(l.Italic ? "i" : "")}{(l.Caps ? "C" : "")}{(l.SmallCaps ? "c" : "")}{(l.Hidden ? "h" : "")}{r.Props.Underline}{r.Props.Color}{r.Props.Highlight}";
                    if (look != last) sb.Append($"[{last = look}]");
                    sb.Append(p.Text[from..Math.Min(p.Text.Length, r.End)].Replace('\uFFFC', '¤'));
                    from = r.End;
                }
                foreach (var o in p.Objects) sb.Append($" {o.Object.GetType().Name}");
                foreach (var m in p.Marks) if (m.Mark.Kind is MarkKind.FieldStart or MarkKind.LinkStart or MarkKind.CommentStart) sb.Append($" {m.Mark.Kind}@{m.Offset}={m.Mark.FieldType}");
                if (p.Section is { } s) sb.Append($" section {s.Start} {s.PageWidth}x{s.PageHeight} {s.Columns}");
                sb.AppendLine();
            }
        }
        Walk(d.Body.Blocks, "");
        foreach (var s in d.Stories.Values.OrderBy(s => s.Id.Key, StringComparer.Ordinal))
            if (s.Id.Kind is StoryKind.Footnote or StoryKind.Endnote or StoryKind.Comment)
            {
                sb.AppendLine($"== {s.Id.Kind}");
                Walk(s.Blocks, "");
            }
        return sb.ToString();
    }

    [Theory]
    [MemberData(nameof(LibreFiles))]
    public void What_was_read_is_written_and_read_the_same(string name)
    {
        var first = FromOdf(TextReadingTests.File(name), ForeignFormat.Fodt);
        var written = Converter.Write(ForeignFormat.Odt, first, new ForeignOptions());
        Assert.Equal(Shown(Document(first)), Shown(Document(FromOdf(written.Bytes))));
        // flat and packed say the same
        var flat = Converter.Write(ForeignFormat.Fodt, first, new ForeignOptions());
        Assert.Equal(Shown(Document(first)), Shown(Document(FromOdf(flat.Bytes, ForeignFormat.Fodt))));
    }

    /// <summary>Every document of the tests, and those of the corpus where it is: names lead somewhere, and a second time changes nothing more.</summary>
    [Theory]
    [MemberData(nameof(Documents))]
    public void Every_document_can_be_written_and_settles(string name)
    {
        if (name.Contains("18-long", StringComparison.Ordinal)) return; // large; measured apart
        var one = Converter.Write(ForeignFormat.Odt, Samples.Open(name).ToBytes(), new ForeignOptions()).Bytes;
        HoldsTogether(one);
        var docx = FromOdf(one);
        Invariants.Check(Document(docx), Invariants.Loose(Document(docx)));
        var two = Converter.Write(ForeignFormat.Odt, docx, new ForeignOptions()).Bytes;
        HoldsTogether(two);
        Assert.Equal(Shown(Document(docx)), Shown(Document(FromOdf(two))));
    }

    /// <summary>Parts are XML, every style, list, page style, font and picture that is named is there, and no name stands for two things.</summary>
    private static void HoldsTogether(byte[] odt)
    {
        var zip = new ZipInput(new ZipSource(odt));
        Assert.Equal("mimetype", zip.Items[0].Name);
        var parts = zip.Items.Select(i => i.Name).ToHashSet();
        XElem Part(string name) => OdfXml.Parse(zip.ReadAll(zip.Items.First(i => i.Name == name))).Root;
        XElem content = Part("content.xml"), styles = Part("styles.xml");
        foreach (var i in zip.Items.Where(i => i.Name.EndsWith(".xml", StringComparison.Ordinal))) System.Xml.Linq.XDocument.Load(new MemoryStream(zip.ReadAll(i)));
        var manifest = Part("META-INF/manifest.xml").Descendants().Where(e => e.Name == "manifest:file-entry").Select(e => e["manifest:full-path"]).ToHashSet();
        Assert.All(parts.Where(p => p != "mimetype" && !p.StartsWith("META-INF/", StringComparison.Ordinal) && !p.EndsWith('/')), p => Assert.Contains(p, manifest));

        HashSet<(string, string)> Defined(params XElem[] roots)
        {
            var all = new HashSet<(string, string)>();
            foreach (var e in roots.SelectMany(r => r.Descendants()))
                if (e["style:name"] is { } n && e.Name is "style:style" or "text:list-style" or "style:page-layout" or "style:master-page" or "style:font-face")
                    Assert.True(all.Add((e.Name == "style:style" ? e["style:family"]! : e.Name, e["style:name"]!)) || e.Name == "style:font-face", "Twice: " + e["style:name"]);
            return all;
        }
        var shared = Defined(styles);
        var own = Defined(content);
        void Check(XElem root, HashSet<(string, string)> known)
        {
            foreach (var e in root.Descendants())
            {
                void Is(string attribute, string family)
                {
                    if (e[attribute] is { Length: > 0 } n) Assert.True(known.Contains((family, n)), $"{e.Name} names the {family} {n}, which is not there.");
                }
                if (e.Name is "text:p" or "text:h") Is("text:style-name", "paragraph");
                if (e.Name is "text:span" or "text:a") Is("text:style-name", "text");
                if (e.Name == "text:list") Is("text:style-name", "text:list-style");
                if (e.Name == "text:section") Is("text:style-name", "section");
                if (e.Name == "table:table-cell") Is("table:style-name", "table-cell");
                if (e.Name == "table:table-column") Is("table:style-name", "table-column");
                if (e.Name == "table:table-row") Is("table:style-name", "table-row");
                if (e.Name == "table:table") Is("table:style-name", "table");
                Is("style:master-page-name", "style:master-page");
                Is("style:page-layout-name", "style:page-layout");
                Is("style:list-style-name", "text:list-style");
                Is("style:font-name", "style:font-face");
                if (e.Name == "style:style") Is("style:parent-style-name", e["style:family"]!);
                if (e.Name is "draw:image" or "draw:object" && e["xlink:href"] is { } href)
                    Assert.True(parts.Contains(href) || parts.Contains(href.TrimStart('.', '/') + "/content.xml"), "Not there: " + href);
            }
        }
        Check(content, [.. own, .. shared]);
        Check(styles, shared);
        var ids = content.Descendants().Select(e => e["xml:id"]).Where(i => i is not null).ToList();
        Assert.Equal(ids.Count, ids.Distinct().Count());
        // notes, changes and marks of comments have their other half
        var regions = content.Descendants().Where(e => e.Name == "text:changed-region").Select(e => e["text:id"]).ToHashSet();
        Assert.All(content.Descendants().Where(e => e.Name is "text:change" or "text:change-start" or "text:change-end"), e => Assert.Contains(e["text:change-id"], regions));
        Assert.Equal(content.Descendants().Count(e => e.Name == "text:change-start"), content.Descendants().Count(e => e.Name == "text:change-end"));
    }

    [Fact]
    public void Breaks_part_paragraphs()
    {
        var (xml, back, _) = Around(P(R("one") + "<w:r><w:br w:type=\"page\"/></w:r>" + R("two")) + P(R("three") + "<w:r><w:br w:type=\"page\"/></w:r>") + P(R("four")));
        var texts = back.Body.Blocks.OfType<Paragraph>().Select(p => (p.Text, back.Styles.Resolve(p.Props).PageBreakBefore)).ToList();
        Assert.Equal([("one", false), ("two", true), ("three", false), ("four", true)], texts);
        Assert.Equal(2, Regex.Count(xml, "fo:break-before=\"page\""));
    }

    [Fact]
    public void Blanks_tabs_and_special_letters_stay()
    {
        const string text = "  a   b\u00A0cd\u2011e &lt;&amp;&gt; \"q\" ż ";
        var (_, back, _) = Around(P("<w:r><w:t>so</w:t><w:softHyphen/><w:t>ft</w:t></w:r>" + R(text) + "<w:r><w:tab/><w:t>x</w:t><w:br/><w:t>y</w:t></w:r>"));
        var p = Assert.IsType<Paragraph>(back.Body.Blocks[0]);
        Assert.Equal("so\u00ADft  a   b\u00A0cd\u2011e <&> \"q\" ż " + Paragraph.Tab + "x" + Paragraph.LineBreak + "y", p.Text);
    }

    [Fact]
    public void Inserted_and_deleted_text_stays_a_change()
    {
        const string who = "w:author=\"Anna &amp; Co\" w:date=\"2026-05-04T10:20:00Z\"";
        var (xml, back, losses) = Around(P(R("a ") + $"<w:ins w:id=\"1\" {who}>{R("new ")}</w:ins><w:del w:id=\"2\" {who}><w:r><w:delText>old</w:delText></w:r></w:del>" + R(" z")));
        Assert.DoesNotContain(losses, l => l.Kind == LossKind.TrackedChanges);
        Assert.Contains("<text:insertion>", xml);
        Assert.Contains("Anna &amp; Co", xml);
        var p = (Paragraph)back.Body.Blocks[0];
        Assert.Equal("a new  z", p.Text);
        Assert.Contains(p.Marks, m => m.Mark is { Kind: MarkKind.WrapStart, Value: "ins" });
        Assert.Contains(p.Marks, m => m.Mark.Kind == MarkKind.Raw && m.Mark.Raw.Contains("old", StringComparison.Ordinal));
    }

    [Fact]
    public void A_deleted_row_does_not_come_back_and_is_named()
    {
        static string Row(string text, string props = "") => $"<w:tr>{props}<w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>{P(R(text))}</w:tc></w:tr>";
        var (_, back, losses) = Around("<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid>" + Row("stays") + Row("gone", "<w:trPr><w:del w:id=\"1\" w:author=\"A\" w:date=\"2026-05-04T10:20:00Z\"/></w:trPr>") + "</w:tbl>" + P(""));
        Assert.Single(Assert.IsType<Table>(back.Body.Blocks[0]).Rows);
        Assert.Contains(losses, l => l.Kind == LossKind.TrackedChanges);
    }

    [Fact]
    public void Joined_cells_and_nested_tables()
    {
        static string C(string props, string inside) => $"<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/>{props}</w:tcPr>{inside}</w:tc>";
        var inner = $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"900\"/></w:tblGrid><w:tr>{C("", P(R("deep")))}</w:tr></w:tbl>";
        var (xml, back, _) = Around("<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>"
            + $"<w:tr><w:trPr><w:tblHeader/></w:trPr>{C("<w:gridSpan w:val=\"2\"/>", P(R("wide")))}{C("<w:vMerge w:val=\"restart\"/>", P(R("tall")))}</w:tr>"
            + $"<w:tr>{C("", P(R("a")))}{C("", inner + P(""))}{C("<w:vMerge/>", P(""))}</w:tr></w:tbl>" + P(""));
        Assert.Contains("table:number-columns-spanned=\"2\"", xml);
        Assert.Contains("table:number-rows-spanned=\"2\"", xml);
        Assert.Contains("<table:table-header-rows>", xml);
        var t = Assert.IsType<Table>(back.Body.Blocks[0]);
        Assert.Equal(2, t.Rows[0].Cells[0].Props.Span);
        Assert.Equal(VerticalMerge.Restart, t.Rows[0].Cells[1].Props.Merge);
        Assert.Equal(VerticalMerge.Continue, t.Rows[1].Cells[2].Props.Merge);
        Assert.Equal("deep", Assert.IsType<Table>(t.Rows[1].Cells[1].Blocks[0]).Rows[0].Cells[0].Blocks.OfType<Paragraph>().First().Text);
    }

    [Theory]
    [InlineData("PAGE", "PAGE")]
    [InlineData("NUMPAGES", "NUMPAGES")]
    [InlineData("DATE \\@ \"d MMMM yyyy\"", "DATE")]
    [InlineData("SEQ Rysunek \\* ARABIC", "SEQ")]
    [InlineData("REF Here \\h", "REF")]
    [InlineData("PAGEREF Here \\h", "PAGEREF")]
    [InlineData("DOCPROPERTY Client", "DOCPROPERTY")]
    [InlineData("IF 1 = 1 \"yes\" \"no\"", "IF")]
    public void Fields_come_back_with_what_they_show(string code, string kind)
    {
        var field = $"<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> {XmlText.Content(code)} </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>{R("shown")}<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        var (_, back, _) = Around(P("<w:bookmarkStart w:id=\"1\" w:name=\"Here\"/>" + R("place") + "<w:bookmarkEnd w:id=\"1\"/>") + P(R("a ") + field + R(" z")));
        var p = (Paragraph)back.Body.Blocks[1];
        Assert.Equal("a shown z", p.Text);
        Assert.Equal(kind, Assert.Single(p.Marks, m => m.Mark.Kind == MarkKind.FieldStart).Mark.FieldType);
    }

    [Theory]
    [InlineData("<m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f>")]
    [InlineData("<m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup>")]
    [InlineData("<m:rad><m:radPr><m:degHide m:val=\"1\"/></m:radPr><m:deg/><m:e><m:r><m:t>y</m:t></m:r></m:e></m:rad>")]
    [InlineData("<m:nary><m:naryPr><m:chr m:val=\"∑\"/></m:naryPr><m:sub><m:r><m:t>i=1</m:t></m:r></m:sub><m:sup><m:r><m:t>n</m:t></m:r></m:sup><m:e><m:r><m:t>i</m:t></m:r></m:e></m:nary>")]
    [InlineData("<m:d><m:e><m:r><m:t>a+b</m:t></m:r></m:e></m:d>")]
    [InlineData("<m:m><m:mr><m:e><m:r><m:t>1</m:t></m:r></m:e><m:e><m:r><m:t>2</m:t></m:r></m:e></m:mr><m:mr><m:e><m:r><m:t>3</m:t></m:r></m:e><m:e><m:r><m:t>4</m:t></m:r></m:e></m:mr></m:m>")]
    public void Equations_go_to_MathML_and_back(string inside)
    {
        static XElem Office(string xml) => XmlParser.Parse($"<x xmlns:m=\"{Namespaces.M}\" xmlns:w=\"{Namespaces.W}\">{xml}</x>").Children[0];
        // the parts and letters in their order; how a program marks its runs says nothing
        static string Bones(XElem e) => e.Name.EndsWith("Pr", StringComparison.Ordinal) ? "" : e.Name == "m:t" ? e.Text : e.Name == "m:r" ? string.Concat(e.Children.Select(Bones)) : $"{e.Name[2..]}({string.Concat(e.Children.Select(Bones))})";
        var math = OdfMath.ToMathMl(Office($"<m:oMath>{inside}</m:oMath>"), display: true);
        System.Xml.Linq.XDocument.Parse(math);
        var back = Office(OdfMath.ToOffice(OdfXml.Parse(Encoding.UTF8.GetBytes(math)).Root));
        Assert.Equal(Bones(Office($"<m:oMath>{inside}</m:oMath>")), Bones(back));
    }

    [Fact]
    public void A_watermark_of_Word_becomes_text_drawn_as_a_shape()
    {
        const string mark = "<w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"position:absolute;margin-left:0;margin-top:0;width:400pt;height:80pt;rotation:315;z-index:-5;mso-position-horizontal:center;"
            + "mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin\" fillcolor=\"silver\" stroked=\"f\"><v:fill opacity=\".5\"/><v:textpath style=\"font-family:&quot;Calibri&quot;;font-size:1pt\" string=\"DRAFT\"/></v:shape></w:pict></w:r>";
        var (xml, back, losses) = Around(P(mark + R("text")));
        Assert.DoesNotContain(losses, l => l.Kind is LossKind.Watermark or LossKind.Shapes);
        Assert.Contains("draw:text-path=\"true\"", xml);
        Assert.Contains("style:horizontal-pos=\"center\"", xml);
        Assert.Contains("draw:fill-color=\"#c0c0c0\"", xml);
        var raw = Assert.Single(((Paragraph)back.Body.Blocks[0]).Objects.Select(o => o.Object).OfType<DrawingObject>()).Raw;
        Assert.Contains("DRAFT", raw);
        Assert.Contains("prstTxWarp", raw);
        // half of it can be seen through: lighter on white paper
        Assert.Contains("w:val=\"DFDFDF\"", raw);
    }

    [Fact]
    public void Lines_of_a_table_style_stand_at_the_edge_of_their_part()
    {
        // two repeated rows are one head: the line below it is drawn once, not between them
        const string line = "w:val=\"single\" w:sz=\"12\" w:space=\"0\" w:color=\"FF0000\"";
        var package = OfficePackage.Open(Docx("<w:tbl><w:tblPr><w:tblStyle w:val=\"Edge\"/><w:tblLook w:val=\"0020\" w:firstRow=\"1\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid>"
            + string.Concat(Enumerable.Range(0, 3).Select(i => $"<w:tr>{(i < 2 ? "<w:trPr><w:tblHeader/></w:trPr>" : "")}<w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr>{P(R("row " + i))}</w:tc></w:tr>")) + "</w:tbl>" + P("")));
        package.SetText("word/styles.xml", package.ReadText("word/styles.xml").Replace("</w:styles>",
            $"<w:style w:type=\"table\" w:customStyle=\"1\" w:styleId=\"Edge\"><w:name w:val=\"Edge\"/><w:tblStylePr w:type=\"firstRow\"><w:tcPr><w:tcBorders><w:bottom {line}/></w:tcBorders></w:tcPr></w:tblStylePr></w:style></w:styles>", StringComparison.Ordinal));
        var back = Document(FromOdf(Converter.Write(ForeignFormat.Odt, package.ToBytes(), new ForeignOptions()).Bytes));
        var rows = Assert.IsType<Table>(back.Body.Blocks[0]).Rows;
        Assert.True(rows[0].Cells[0].Props.Borders?.Bottom is null or { Style: "nil" or "none" });
        Assert.Equal("single", rows[1].Cells[0].Props.Borders?.Bottom?.Style);
    }

    [Fact]
    public void A_password_protects_and_opens()
    {
        var docx = Docx(P(R("secret words")));
        var odt = Converter.Write(ForeignFormat.Odt, docx, new ForeignOptions { Password = "zażółć" }).Bytes;
        Assert.DoesNotContain("secret words", Encoding.Latin1.GetString(odt));
        Assert.Equal(ForeignProblem.Encrypted, Assert.Throws<ForeignException>(() => Converter.Read(ForeignFormat.Odt, odt, new ForeignOptions())).Problem);
        Assert.Equal(ForeignProblem.WrongPassword, Assert.Throws<ForeignException>(() => Converter.Read(ForeignFormat.Odt, odt, new ForeignOptions { Password = "other" })).Problem);
        Assert.Equal("secret words", ((Paragraph)Document(Converter.Read(ForeignFormat.Odt, odt, new ForeignOptions { Password = "zażółć" }).Bytes).Body.Blocks[0]).Text);
        // one flat file has no place for a protection, which is said
        Assert.Contains(Converter.Write(ForeignFormat.Fodt, docx, new ForeignOptions { Password = "x" }).Losses, l => l.Kind == LossKind.Password);
    }

    [Fact]
    public void A_template_says_that_it_is_one()
    {
        var ott = Converter.Write(ForeignFormat.Ott, Docx(P(R("x"))), new ForeignOptions()).Bytes;
        Assert.True(OdfPackage.Open(ott).IsTemplate);
        Assert.False(OdfPackage.Open(Converter.Write(ForeignFormat.Odt, Docx(P(R("x"))), new ForeignOptions()).Bytes).IsTemplate);
    }
}
