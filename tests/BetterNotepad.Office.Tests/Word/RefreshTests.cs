using System.Xml.Linq;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Legacy;
using BetterNotepad.Office.Legacy.Rtf;
using BetterNotepad.Office.Package;
using BetterNotepad.OpenDocument;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Writing;

namespace BetterNotepad.Office.Tests.Word;

/// <summary>
/// Fields are brought up to date at every saving, printing and exporting without anybody asking: nothing may change but their results. What
/// stands outside of them is read here from the saved XML, not from the model.
/// </summary>
public class RefreshTests(Xunit.Abstractions.ITestOutputHelper output)
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    /// <summary>Every paragraph with something outside of fields: its style, its numbering, the text; and the names of the bookmarks.</summary>
    private static (List<string> Paragraphs, HashSet<string> Bookmarks) Outside(byte[] file)
    {
        using var p = OfficePackage.Open(file);
        var (paragraphs, bookmarks) = (new List<string>(), new HashSet<string>());
        foreach (var part in p.PartNames.Where(static n => n.StartsWith("word/", StringComparison.Ordinal) && n.EndsWith(".xml", StringComparison.Ordinal) && !n.Contains('_')).Order(StringComparer.Ordinal))
        {
            var root = XDocument.Parse(System.Text.Encoding.UTF8.GetString(p.ReadBytes(part)).TrimStart('\uFEFF'), LoadOptions.PreserveWhitespace).Root!;
            if (!root.Descendants(W + "p").Any()) continue;
            // begins that have an end
            var (waiting, whole) = (new Stack<XElement>(), new HashSet<XElement>());
            foreach (var c in root.Descendants(W + "fldChar"))
                if ((string?)c.Attribute(W + "fldCharType") == "begin") waiting.Push(c);
                else if ((string?)c.Attribute(W + "fldCharType") == "end" && waiting.TryPop(out var begin)) whole.UnionWith([begin, c]);
            var depth = 0;
            foreach (var para in root.Descendants(W + "p").Where(static x => !x.Ancestors().Any(static a => a.Name.LocalName is "Fallback" or "txbxContent")))
            {
                var (text, field) = ("", depth > 0);
                foreach (var e in para.Descendants())
                {
                    if (e.Name == W + "fldChar" && whole.Contains(e))
                    {
                        depth += (string?)e.Attribute(W + "fldCharType") == "begin" ? 1 : -1;
                        field = true;
                    }
                    else if (e.Name == W + "fldSimple") field = true;
                    else if (e.Name == W + "bookmarkStart" && depth == 0 && (string?)e.Attribute(W + "name") is { } name && !name.StartsWith("_Toc", StringComparison.Ordinal)) bookmarks.Add(name);
                    else if (depth == 0 && !e.Ancestors(W + "fldSimple").Any() && !e.Ancestors().TakeWhile(a => a != para).Any(static a => a.Name.LocalName is "txbxContent" or "Fallback"))
                    {
                        if (e.Name == W + "t") text += e.Value;
                        else if (e.Name.LocalName is "tab" or "br" && e.Parent?.Name == W + "r" || e.Name.LocalName is "drawing" or "pict" or "object" or "oMath") text += "<" + e.Name.LocalName + ">";
                    }
                }
                var props = para.Element(W + "pPr");
                if (text.Length > 0 || !field) paragraphs.Add($"{(string?)props?.Element(W + "pStyle")?.Attribute(W + "val")}|{props?.Element(W + "numPr")}|{text}");
            }
        }
        return (paragraphs, bookmarks);
    }

    /// <summary>One edit, then what saving does; the text outside of fields is the same as when it is saved without that.</summary>
    private static DocumentEditor Refreshed(OfficePackage p, string name)
    {
        var e = new DocumentEditor(WordReader.Read(p), p);
        e.Select(e.Document.End(StoryId.Body));
        e.TypeText("!");
        var loose = Invariants.Loose(e.Document);
        var (was, marks) = Outside(WordWriter.Save(e.Document, p));
        for (var round = 0; round < 3; round++) e.UpdateFields(at => (at.Path.Top % 9 + 1).ToString(System.Globalization.CultureInfo.InvariantCulture), 7);
        var (now, left) = Outside(Invariants.SavesAndReads(e.Document, p));
        var at = Enumerable.Range(0, Math.Max(was.Count, now.Count)).FirstOrDefault(i => was.ElementAtOrDefault(i) != now.ElementAtOrDefault(i), -1);
        Assert.True(at < 0, $"{name}: paragraph {at} was “{was.ElementAtOrDefault(at)}”, is “{now.ElementAtOrDefault(at)}”");
        Assert.True(marks.IsSubsetOf(left), $"{name}: bookmarks gone: {string.Join(", ", marks.Except(left))}");
        Invariants.Check(e.Document, loose);
        return e;
    }

    public static IEnumerable<object[]> Folders => new[] { "docx", "odf", "odf-libre", "odf-libre-ref", "odf-ours-ref", "odf-ours2-ref", "odf-ours3-ref", "rtf", "legacy", "ref" }.Select(static f => new object[] { f });

    [Theory]
    [MemberData(nameof(Folders))]
    public void Nothing_outside_of_fields_changes_in_any_document_of_the_corpus(string folder)
    {
        if (Samples.CorpusFolder is not { } docx || Path.Combine(Path.GetDirectoryName(docx.TrimEnd('\\', '/'))!, folder) is var root && !Directory.Exists(root)) return;
        var faults = new System.Collections.Concurrent.ConcurrentBag<string>();
        var files = Directory.EnumerateFiles(root, "*", SearchOption.AllDirectories).Where(static f => !Path.GetFileName(f).StartsWith('~')).ToList();
        var done = 0;
        Parallel.ForEach(files, new ParallelOptions { MaxDegreeOfParallelism = 4 }, file =>
        {
            try
            {
                if (Docx(file) is not { } bytes) return;
                using var p = OfficePackage.Open(bytes);
                Refreshed(p, Path.GetRelativePath(root, file));
                Interlocked.Increment(ref done);
            }
            catch (Exception e) when (e is Xunit.Sdk.XunitException or InvalidCastException or ArgumentException or InvalidOperationException or IndexOutOfRangeException or NullReferenceException)
            {
                faults.Add(Path.GetRelativePath(root, file) + ": " + e.Message);
            }
            catch (ForeignException)
            {
                // damaged on purpose, or with a password
            }
        });
        Assert.True(faults.IsEmpty, string.Join("\n", faults.Order()));
        Assert.True(done > (folder == "ref" ? -1 : 5), $"{folder}: only {done} documents");
        output.WriteLine($"{folder}: {done} of {files.Count} files");
    }

    /// <summary>LibreOffice shows the text of a caption without what separates it from the number, and so it stays.</summary>
    [Fact]
    public void The_text_of_a_caption_begins_at_its_first_word()
    {
        const string odt = "<office:document xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.3\" office:mimetype=\"application/vnd.oasis.opendocument.text\"><office:body><office:text>"
            + "<text:sequence-decls><text:sequence-decl text:display-outline-level=\"0\" text:name=\"Table\"/></text:sequence-decls><text:p>Table <text:sequence text:ref-name=\"refTable0\" text:name=\"Table\" text:formula=\"ooow:Table+1\" style:num-format=\"1\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\">1</text:sequence><text:span>: </text:span>Second one</text:p>"
            + "<text:p>Table <text:sequence text:ref-name=\"refTable1\" text:name=\"Table\" text:formula=\"ooow:Table+1\">2</text:sequence></text:p>"
            + "<text:p>See “<text:sequence-ref text:reference-format=\"caption\" text:ref-name=\"refTable0\">Second one</text:sequence-ref>”, “<text:sequence-ref text:reference-format=\"caption\" text:ref-name=\"refTable1\">kept</text:sequence-ref>”</text:p></office:text></office:body></office:document>";
        using var p = OfficePackage.Open(new OpenDocumentConverter().Read(ForeignFormat.Fodt, System.Text.Encoding.UTF8.GetBytes(odt), new ForeignOptions()).Bytes);
        Assert.Equal("Table 1: Second one|Table 2|See “Second one”, “kept”!", Texts(Refreshed(p, "captions")));
    }

    /// <summary>A caption in a text box: the box is another object afterwards, its text is what counts.</summary>
    [Fact]
    public void Fields_in_a_text_box_are_brought_up_to_date()
    {
        using var p = Samples.Rich();
        var xml = p.ReadText("word/document.xml");
        p.SetText("word/document.xml", xml.Replace(R("In a box").Replace(" xml:space=\"preserve\"", "", StringComparison.Ordinal), R("Box ") + Begin("SEQ Box \\* ARABIC") + R("9") + End + R(" here"), StringComparison.Ordinal));
        var e = Refreshed(p, "box");
        Assert.Contains(e.Document.AllStories().Where(static s => s.Id.Kind == StoryKind.TextBox), static s => s.Blocks[0] is Paragraph { Text: "Box 1 here" });
    }

    private static byte[]? Docx(string file)
    {
        var bytes = File.ReadAllBytes(file);
        ForeignResult From(IForeignConverter c, ForeignFormat f) => c.Read(f, bytes, new ForeignOptions());
        return Path.GetExtension(file).ToLowerInvariant() switch
        {
            ".docx" => bytes.AsSpan().StartsWith("PK"u8) ? bytes : null,
            ".odt" => From(new OpenDocumentConverter(), ForeignFormat.Odt).Bytes,
            ".ott" => From(new OpenDocumentConverter(), ForeignFormat.Ott).Bytes,
            ".fodt" => From(new OpenDocumentConverter(), ForeignFormat.Fodt).Bytes,
            ".rtf" => From(new RtfConverter(), ForeignFormat.Rtf).Bytes,
            ".doc" or ".dot" => From(new LegacyConverter(), ForeignFormat.Word).Bytes,
            _ => null,
        };
    }

    // ───────────── small ones ─────────────

    private static string R(string text) => $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>";

    private const string End = "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";

    private static string Begin(string code) => $"<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> {code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>";

    private static string P(string content, string style = "") => $"<w:p>{(style.Length > 0 ? $"<w:pPr><w:pStyle w:val=\"{style}\"/></w:pPr>" : "")}{content}</w:p>";

    private static string Entry(string text, string page) => R(text) + "<w:r><w:tab/></w:r>" + R(page);

    private const string Toc = "TOC \\o &quot;1-3&quot; \\h \\z \\u";

    private static DocumentEditor Run(string body, string name = "")
    {
        var p = Samples.Rich();
        var xml = p.ReadText("word/document.xml");
        var from = xml.IndexOf("<w:body>", StringComparison.Ordinal) + 8;
        p.SetText("word/document.xml", xml[..from] + body + P(R("last")) + "<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1417\" w:right=\"1417\" w:bottom=\"1417\" w:left=\"1417\" w:header=\"708\" w:footer=\"708\" w:gutter=\"0\"/></w:sectPr>" + xml[xml.IndexOf("</w:body>", StringComparison.Ordinal)..]);
        return Refreshed(p, name);
    }

    private static string Texts(DocumentEditor e) => string.Join("|", e.Document.Paragraphs(StoryId.Body).Select(static x => x.Paragraph.Text));

    private static string Style(DocumentEditor e, string text) => e.Document.Paragraphs(StoryId.Body).Single(x => x.Paragraph.Text == text).Paragraph.Props.Style ?? "";

    /// <summary>Contents put in directly in front of a heading, without an empty line between: the end of the field stands in the heading.</summary>
    [Fact]
    public void A_heading_that_holds_the_end_of_the_contents_stays()
    {
        var e = Run(P(Begin(Toc) + Entry("Old", "4"), "TOC1") + P(Entry("Older", "5"), "TOC1") + P(End + "<w:bookmarkStart w:id=\"40\" w:name=\"mine\"/>" + R("First") + "<w:bookmarkEnd w:id=\"40\"/>", "Heading1") + P(R("text")) + P(R("Second"), "Heading1"));
        Assert.Equal("First\t3|Second\t5|First|text|Second|last!", Texts(e));
        Assert.Equal("Heading1", Style(e, "First"));
        Assert.Equal(["First", "Second"], e.Headings().Select(static h => h.Text));
    }

    /// <summary>As Word saves a document of LibreOffice: the title is part of the field.</summary>
    [Fact]
    public void The_title_within_the_field_stays()
    {
        var e = Run(P(Begin(Toc) + R("Contents"), "Title") + P(Entry("Old", "4")) + P(End + R("First"), "Heading1") + P(R("Second"), "Heading1"));
        Assert.Equal("Contents|First\t4|Second\t5|First|Second|last!", Texts(e));
        Assert.Equal("Title", Style(e, "Contents"));
        // a heading of the same name is an entry, not a title
        e = Run(P(Begin(Toc) + R("First"), "Title") + P(Entry("Old", "4")) + P(End) + P(R("First"), "Heading1"));
        Assert.Equal("First\t3||First|last!", Texts(e));
    }

    [Theory]
    [InlineData("in the middle of the heading", "<b>Fir<e>st")]
    [InlineData("at the end of the heading", "<b>First<e>")]
    [InlineData("begin and end in one paragraph with text behind", "<b>Old<t>4<e> and more")]
    [InlineData("begin behind text", "before <b>Old<t>4<e>")]
    public void Ends_and_begins_within_text(string name, string line)
    {
        string Xml(string s) => string.Concat(System.Text.RegularExpressions.Regex.Split(s, "(<[bet]>)").Where(static x => x.Length > 0).Select(static x => x switch { "<b>" => Begin(Toc), "<e>" => End, "<t>" => "<w:r><w:tab/></w:r>", _ => R(x) }));
        var tail = P(R("text")) + P(R("Second"), "Heading1");
        // the field in the paragraph itself, and one that began a paragraph earlier
        Run(P(Xml(line), "Heading1") + tail, name);
        Run(P(Begin(Toc) + Entry("Old", "4"), "TOC1") + P(Xml(line.Replace("<b>", "", StringComparison.Ordinal)), "Heading1") + tail, name + ", begun before");
        // in a cell, and around a table
        var e = Run("<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr>" + P(Xml(line)) + P(R("in the cell"))
            + "</w:tc></w:tr></w:tbl>" + tail, name + ", in a cell");
        Assert.Contains("in the cell", Texts(e), StringComparison.Ordinal);
    }

    [Fact]
    public void In_a_content_control_and_with_marks_across_its_borders()
    {
        const string control = "<w:sdt><w:sdtPr><w:id w:val=\"5\"/></w:sdtPr><w:sdtContent>", close = "</w:sdtContent></w:sdt>";
        var e = Run(control + P(R("Contents")) + P(Begin(Toc) + Entry("Old", "4"), "TOC1") + P(End) + close + P(R("First"), "Heading1"));
        Assert.Equal("Contents|First\t6||First|last!", Texts(e));
        // the control ends in front of the heading that holds the end of the field: nothing to be sure of
        Run(control + P(R("Contents")) + P(Begin(Toc) + Entry("Old", "4"), "TOC1") + close + P(End + R("First"), "Heading1"));
        // bookmarks and comments from outside into the table, and from the table to the outside
        e = Run(P("<w:bookmarkStart w:id=\"41\" w:name=\"into\"/>" + Begin(Toc) + Entry("Old", "4") + "<w:bookmarkEnd w:id=\"41\"/><w:bookmarkStart w:id=\"42\" w:name=\"out\"/>", "TOC1") + P(End + R("First") + "<w:bookmarkEnd w:id=\"42\"/>", "Heading1"));
        Assert.Equal("First\t2|First|last!", Texts(e));
        Assert.Superset(new HashSet<string> { "into", "out" }, e.Bookmarks().Select(static b => b.Name).ToHashSet());
        // a section that ends within the table
        Run(P(Begin(Toc) + Entry("Old", "4")) + $"<w:p><w:pPr><w:sectPr><w:pgSz w:w=\"16838\" w:h=\"11906\"/></w:sectPr></w:pPr>{Entry("Older", "5")}{End}</w:p>" + P(R("First"), "Heading1"));
    }

    [Fact]
    public void Several_fields_in_a_line_nested_ones_and_one_without_an_end()
    {
        var target = P(R("See ") + "<w:bookmarkStart w:id=\"43\" w:name=\"_Ref1\"/>" + R("new") + "<w:bookmarkEnd w:id=\"43\"/>" + R("."));
        var e = Run(target + P(R("a ") + Begin("REF _Ref1 \\h") + R("old") + End + R(" b ") + Begin("PAGEREF _Ref1 \\h") + R("77") + End + R(" c")) + P(R("d ") + Begin("REF _Ref1") + R("o") + Begin("NUMPAGES") + R("9") + End + R("d") + End + R(" e")));
        Assert.Equal("See new.|a new b 1 c|d new e|last!", Texts(e));
        e = Run(target + P(R("a ") + Begin("REF _Ref1 \\h") + R("old and all that follows")) + P(R("more")) + P(Begin(Toc) + Entry("Old", "4")) + P(R("First"), "Heading1"));
        Assert.Contains("old and all that follows|more|Old\t4|First", Texts(e), StringComparison.Ordinal);
        // a table of figures, and captions with text on both sides of the number
        e = Run(P(Begin("TOC \\h \\z \\c &quot;Figure&quot;") + Entry("Figure 9 Old", "4")) + P(End + R("Figure ") + Begin("SEQ Figure \\* ARABIC") + R("9") + End + R(": A cat"), "Caption"));
        Assert.Equal("Figure 1: A cat\t2|Figure 1: A cat|last!", Texts(e));
    }

    /// <summary>The guard itself: whatever goes wrong, a document that lost a word is not taken.</summary>
    [Fact]
    public void A_document_that_differs_outside_of_fields_is_noticed()
    {
        using var p = Samples.Rich();
        var d = WordReader.Read(p);
        var blocks = d.Body.Blocks;
        var at = Enumerable.Range(0, blocks.Length).First(i => blocks[i] is Paragraph { Text: "Second chapter" });
        var heading = (Paragraph)blocks[at];
        Assert.False(OutsideFields.Same(d, d.Splice(StoryId.Body, BlockPath.Root, at, 1, [])));
        Assert.False(OutsideFields.Same(d, d.WithBlock(StoryId.Body, BlockPath.Root.Block(at), heading.With(props: heading.Props with { NumId = 0 }))));
        Assert.False(OutsideFields.Same(d, d.WithBlock(StoryId.Body, BlockPath.Root.Block(at), heading.With(marks: []))));
        Assert.True(OutsideFields.Same(d, d.WithBlock(StoryId.Body, BlockPath.Root.Block(at), heading.With(props: heading.Props with { }))));
    }
}
