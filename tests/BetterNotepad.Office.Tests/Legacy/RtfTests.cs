using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Legacy.Rtf;
using BetterNotepad.Office.Package;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;

namespace BetterNotepad.Office.Tests.Legacy;

/// <summary>RTF files: what is read from them, what is written, and that nothing in them can do harm.</summary>
public sealed class RtfTests
{
    private const string Names = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"";

    private static byte[] Bytes(string rtf) => Encoding.Latin1.GetBytes(rtf);

    private static ForeignResult Read(string rtf) => new RtfConverter().Read(ForeignFormat.Rtf, Bytes(rtf), new ForeignOptions());

    private static string Part(byte[] docx, string name = "word/document.xml")
    {
        using var p = OfficePackage.Open(docx);
        return p.ReadText(name);
    }

    private static WordDocument Model(byte[] docx)
    {
        using var p = OfficePackage.Open(docx);
        return WordReader.Read(p);
    }

    private static string Text(IEnumerable<Block> blocks) => string.Join('|', blocks.Select(static b => b switch
    {
        Paragraph p => p.Text,
        Table t => "[" + string.Join(';', t.Rows.Select(static r => string.Join(',', r.Cells.Select(static c => Text(c.Blocks))))) + "]",
        _ => "",
    }));

    private static string TextOf(string rtf) => Text(Model(Read(rtf).Bytes).Body.Blocks);

    /// <summary>A docx with this body.</summary>
    private static byte[] Docx(string body, string? styles = null)
    {
        using var ms = new MemoryStream();
        using (var zip = new System.IO.Compression.ZipArchive(ms, System.IO.Compression.ZipArchiveMode.Create, leaveOpen: true))
        {
            void Add(string name, string text)
            {
                using var w = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
                w.Write(text);
            }
            const string type = "application/vnd.openxmlformats-officedocument.wordprocessingml.", rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/", package = "http://schemas.openxmlformats.org/package/2006/";
            Add("[Content_Types].xml", $"<Types xmlns=\"{package}content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                + $"<Override PartName=\"/word/document.xml\" ContentType=\"{type}document.main+xml\"/><Override PartName=\"/word/styles.xml\" ContentType=\"{type}styles+xml\"/></Types>");
            Add("_rels/.rels", $"<Relationships xmlns=\"{package}relationships\"><Relationship Id=\"rId1\" Type=\"{rel}officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            Add("word/_rels/document.xml.rels", $"<Relationships xmlns=\"{package}relationships\"><Relationship Id=\"rId1\" Type=\"{rel}styles\" Target=\"styles.xml\"/></Relationships>");
            Add("word/styles.xml", $"<w:styles {Names}>{styles ?? "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"}</w:styles>");
            Add("word/document.xml", $"<w:document {Names}><w:body>{body}<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/></w:sectPr></w:body></w:document>");
        }
        return ms.ToArray();
    }

    private static (string Rtf, IReadOnlyList<ForeignLoss> Losses) Write(string body, string? styles = null)
    {
        var r = new RtfConverter().Write(ForeignFormat.Rtf, Docx(body, styles), new ForeignOptions());
        return (Encoding.ASCII.GetString(r.Bytes), r.Losses);
    }

    private static string P(string text) => $"<w:p><w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>";

    // ───────────── reading ─────────────

    [Theory]
    [InlineData(@"{\rtf1\ansi\ansicpg1250 Za\'bf\'f3\'b3\'e6 g\'ea\'9cl\'b9 ja\'9f\'f1\par}", "Zażółć gęślą jaźń")]
    [InlineData(@"{\rtf1\ansi\ansicpg1252{\fonttbl{\f0\fcharset238 Arial CE;}{\f1\fcharset204 Arial Cyr;}}\f0\'b3\f1\'e6\par}", "łж")]
    [InlineData(@"{\rtf1\ansi\uc1 \u322?\u211\'d3 {\uc2\u380ab}c\uc0\u261 d\par}", "łÓ żcąd")]
    [InlineData(@"{\rtf1\ansi a\~b\_c\emdash d\bullet\tab e\line f\par}", "a\u00A0b\u2011c—d•\te\nf")]
    [InlineData("{\\rtf1\\ansi raz\\\r\ndwa\\par}", "raz|dwa")]
    [InlineData(@"{\rtf1\ansi raz\par dwa}", "raz|dwa")]
    [InlineData(@"{\rtf1\ansi {\*\unknown {\b nothing}}{\info{\title T}}text\par}", "text")]
    public void Letters_of_every_kind(string rtf, string expected) =>
        Assert.Equal(expected, TextOf(rtf).Replace(Paragraph.NoBreakHyphen, '\u2011').Replace(Paragraph.LineBreak, '\n').TrimEnd('|'));

    [Fact]
    public void Tables_with_joined_cells_and_tables_inside()
    {
        Assert.Equal("[a,b;c,d]|x", TextOf(@"{\rtf1\trowd\cellx1000\cellx3000\pard\intbl a\cell b\cell\row\trowd\cellx1000\cellx3000\pard\intbl c\cell d\cell\row\pard x\par}").TrimEnd('|'));
        var t = Assert.IsType<Table>(Model(Read(@"{\rtf1\trowd\clvmgf\cellx1000\cellx2000\cellx3000\pard\intbl a\cell b\cell c\cell\row\trowd\clvmrg\cellx1000\cellx3000\pard\intbl\cell d\cell\row\pard\par}").Bytes).Body.Blocks[0]);
        Assert.Equal((VerticalMerge.Restart, VerticalMerge.Continue, 2), (t.Rows[0].Cells[0].Props.Merge, t.Rows[1].Cells[0].Props.Merge, t.Rows[1].Cells[1].Props.Span));
        Assert.Contains("[y]", TextOf(@"{\rtf1\trowd\cellx3000\pard\intbl\itap1 x\par\pard\intbl\itap2 y\nestcell{\*\nesttableprops\trowd\cellx1000\nestrow}{\nonesttables\par}\pard\intbl\itap1\cell\row\pard\par}"));
    }

    [Fact]
    public void Objects_show_their_picture_and_are_never_kept()
    {
        var png = Convert.ToHexString(PicturePng);
        var r = Read(@"{\rtf1 a{\object\objemb{\*\objclass Package}{\*\objdata 01050000020000004D5A9000}{\result{\pict\pngblip\picwgoal600\pichgoal300 " + png + @"}}}b\par}");
        Assert.Contains(r.Losses, static l => l.Kind == LossKind.EmbeddedObjects);
        using var p = OfficePackage.Open(r.Bytes);
        Assert.DoesNotContain(p.PartNames, static n => n.Contains("embed", StringComparison.OrdinalIgnoreCase));
        Assert.Single(p.PartNames, static n => n.EndsWith(".png", StringComparison.Ordinal));
        Assert.DoesNotContain(p.PartNames, n => p.ReadBytes(n).AsSpan().IndexOf(new byte[] { 0x4D, 0x5A, 0x90, 0x00 }) >= 0);
    }

    private static readonly byte[] PicturePng = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");

    // ───────────── there and back ─────────────

    /// <summary>Written, and read again by the reader that is checked against files of Word.</summary>
    [Fact]
    public void Text_and_looks_come_back()
    {
        const string body = "<w:p><w:pPr><w:jc w:val=\"center\"/><w:spacing w:before=\"120\" w:after=\"240\" w:line=\"360\" w:lineRule=\"auto\"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val=\"FF0000\"/><w:sz w:val=\"28\"/></w:rPr><w:t>Zażółć {\\} 😀</w:t></w:r>"
            + "<w:r><w:rPr><w:u w:val=\"double\"/></w:rPr><w:t xml:space=\"preserve\"> gęślą</w:t><w:tab/><w:t>jaźń</w:t></w:r></w:p>";
        var (rtf, losses) = Write(body);
        Assert.Empty(losses);
        Assert.All(rtf, static c => Assert.True(c is '\r' or '\n' or >= ' ' and < '\u007F'));
        var p = Assert.IsType<Paragraph>(Model(Read(rtf).Bytes).Body.Blocks[0]);
        Assert.Equal("Zażółć {\\} 😀 gęślą\tjaźń", p.Text);
        Assert.Equal((ParaAlign.Center, 120, 240, 360), (p.Props.Align, p.Props.SpaceBefore, p.Props.SpaceAfter, p.Props.Line));
        Assert.Equal((true, 28, "double"), (p.Runs[0].Props.Bold, p.Runs[0].Props.Size, p.Runs[^1].Props.Underline));
        Assert.Equal("FF0000", p.Runs[0].Props.Color!.Value.Rgb!.Value.Hex);
    }

    [Fact]
    public void Tables_fields_and_changes_come_back()
    {
        const string cell = "<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/>{0}</w:tcPr>{1}</w:tc>";
        var inner = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"900\"/></w:tblGrid><w:tr>" + string.Format(cell, "", P("in")) + "</w:tr></w:tbl><w:p/>";
        var body = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr>" + string.Format(cell, "<w:gridSpan w:val=\"2\"/>", P("wide")) + "</w:tr><w:tr>" + string.Format(cell, "", P("a")) + string.Format(cell, "", inner)
            + "</w:tr></w:tbl><w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>7</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>"
            + "<w:ins w:id=\"1\" w:author=\"Ewa; Żak\" w:date=\"2026-05-04T10:20:00Z\"><w:r><w:t>new</w:t></w:r></w:ins><w:del w:id=\"2\" w:author=\"X\" w:date=\"2026-05-04T10:20:00Z\"><w:r><w:delText>old</w:delText></w:r></w:del></w:p>";
        var back = Read(Write(body).Rtf).Bytes;
        var model = Model(back);
        Assert.StartsWith("[wide;a,[in]", Text(model.Body.Blocks));
        Assert.Equal(2, ((Table)model.Body.Blocks[0]).Rows[0].Cells[0].Props.Span);
        var xml = Part(back);
        Assert.Contains("PAGE", xml);
        Assert.Matches("<w:ins [^>]*w:author=\"Ewa, Żak\" w:date=\"2026-05-04T10:20:00Z?\"", xml);
        Assert.Matches("<w:del [^>]*w:author=\"X\".*?old", xml);
    }

    /// <summary>A field from one cell or paragraph into another never leaves a group open.</summary>
    [Theory]
    [InlineData("<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText>TOC</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>a</w:t></w:r></w:p><w:p><w:r><w:t>b</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p><w:p/>")]
    [InlineData("<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText>TOC</w:instrText></w:r></w:p>")]
    [InlineData("<w:p><w:r><w:fldChar w:fldCharType=\"end\"/></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>a</w:t></w:r></w:p>")]
    [InlineData("<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r></w:p></w:tc><w:tc><w:p><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>")]
    public void Groups_are_always_closed(string body)
    {
        var rtf = Regex.Replace(Write(body).Rtf, @"\\[\\{}]", "");
        var depth = 0;
        for (var i = 0; i < rtf.Length; i++)
        {
            depth += rtf[i] switch { '{' => 1, '}' => -1, _ => 0 };
            Assert.True(depth > 0 || i == rtf.Length - 1, $"closed at {i} of {rtf.Length}");
        }
        Assert.Equal(0, depth);
        _ = Read(rtf);
    }

    [Fact]
    public void Lists_say_their_texts_the_way_Word_counts_them()
    {
        var rtf = Encoding.ASCII.GetString(new RtfConverter().Write(ForeignFormat.Rtf, Read(@"{\rtf1{\*\listtable{\list{\listlevel\levelnfc0\levelstartat1{\leveltext\'05\uc0\u167 \u322 \'00.;}{\levelnumbers\'03;}}\listid5}}{\*\listoverridetable{\listoverride\listid5\ls1}}\pard\ls1\ilvl0 x\par}").Bytes, new ForeignOptions()).Bytes);
        // no replacement letters in it: Word takes them for part of the text
        Assert.Matches(@"\{\\leveltext\\uc0 \\'0[0-9]\\u167 \\u322 \\'00", rtf);
    }

    /// <summary>13886 and 3857 are what Word writes for a shape of 70 × 50 points with the usual handles.</summary>
    [Theory]
    [InlineData("rightArrow", 13886, 5400)]
    [InlineData("chevron", 13886, null)]
    [InlineData("hexagon", 3857, null)]
    public void Handles_are_turned_into_the_old_ones_and_back(string preset, int first, int? second)
    {
        Assert.Equal((first, second), BetterNotepad.Office.Legacy.Drawing.OldHandles.Write(preset, new Dictionary<string, double>(), 70, 50));
        var back = BetterNotepad.Office.Legacy.Drawing.OldHandles.Read(preset, first, second, 70, 50)!;
        Assert.Matches(preset == "hexagon" ? "val (24999|25000|25001)" : "val (49998|49999|50000|50001|50002)", back);
    }

    /// <summary>A document without an author does not get one by being saved in another format: neither the name of the computer's user nor an empty place for it.</summary>
    [Theory]
    [InlineData(ForeignFormat.Rtf)]
    [InlineData(ForeignFormat.Odt)]
    [InlineData(ForeignFormat.Fodt)]
    public void Nobody_is_named_who_was_not_in_the_document(ForeignFormat format)
    {
        IForeignConverter converter = format == ForeignFormat.Rtf ? new RtfConverter() : new BetterNotepad.OpenDocument.OpenDocumentConverter();
        var bytes = converter.Write(format, Docx(P("text")), new ForeignOptions()).Bytes;
        var all = Encoding.UTF8.GetString(bytes);
        if (format == ForeignFormat.Odt)
            using (var zip = new System.IO.Compression.ZipArchive(new MemoryStream(bytes)))
                all = string.Concat(zip.Entries.Select(static e =>
                {
                    using var r = new StreamReader(e.Open());
                    return r.ReadToEnd();
                }));
        Assert.DoesNotContain(Environment.UserName, all, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain(Environment.MachineName, all, StringComparison.OrdinalIgnoreCase);
        foreach (var place in new[] { "\\author", "\\operator", "initial-creator", "dc:creator" }) Assert.DoesNotContain(place, all);
    }

    // ───────────── harm ─────────────

    [Fact]
    public void Damaged_files_end_in_a_document_or_one_kind_of_refusal()
    {
        var good = Bytes(Write(P("Zażółć") + "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"900\"/></w:tblGrid><w:tr><w:tc>" + P("a") + "</w:tc></w:tr></w:tbl>" + P("b")).Rtf);
        string[] pieces = ["{", "}", "\\par", "\\cell", "\\row", "\\nestrow", "\\trowd", "\\cellx100", "\\cellx-2147483648", "\\intbl", "\\itap9", "\\u-1?", "\\'zz", "\\pict", "\\*", "\\field", "\\fldinst", "\\fldrslt", "\\ls1", "\\ilvl99", "\\bin2147483647", "\\sect", "\\footnote",
            "\\shp", "\\shpinst", "\\sp", "\\sn", "\\sv", "\\shptxt", "\\mmath", "\\moMath", "\\mf", "\\listtable", "\\list", "\\leveltext", "\\stylesheet", "\\s1", "\\sbasedon1", "\\fonttbl", "\\colortbl", "\\red999", "\\cf77", "\\header", "\\annotation", "\\object", "\\fs99999999", " text ", ";"];
        var random = new Random(11);
        for (var i = 0; i < 1500; i++)
        {
            byte[] bytes;
            if (i % 3 == 0) bytes = Bytes("{\\rtf1" + string.Concat(Enumerable.Range(0, 60).Select(_ => pieces[random.Next(pieces.Length)])));
            else
            {
                bytes = (byte[])good.Clone();
                for (var n = random.Next(1, 20); n > 0; n--) bytes[random.Next(6, bytes.Length)] = (byte)random.Next(256);
                if (i % 3 == 1) bytes = bytes[..random.Next(6, bytes.Length)];
            }
            var result = FormatConverterHere(bytes);
            if (result is not null) _ = Model(result);
        }
    }

    private static byte[]? FormatConverterHere(byte[] rtf)
    {
        try
        {
            return new RtfConverter().Read(ForeignFormat.Rtf, rtf, new ForeignOptions()).Bytes;
        }
        catch (ForeignException)
        {
            return null;
        }
    }

    [Fact]
    public void Deep_groups_and_long_files()
    {
        Assert.Equal("x", TextOf("{\\rtf1" + new string('{', 900) + "x" + new string('}', 900) + "}").TrimEnd('|'));
        // no real file is nested like this: it is refused before it costs memory
        Assert.Throws<InvalidDataException>(() => Read("{\\rtf1" + new string('{', 200_000) + "x"));
        var time = System.Diagnostics.Stopwatch.StartNew();
        var many = TextOf("{\\rtf1 " + string.Concat(Enumerable.Repeat("Ala ma {\\b kota} i psa.\\par ", 40_000)) + "}");
        Assert.Equal(40_000, many.Split('|', StringSplitOptions.RemoveEmptyEntries).Length);
        Assert.True(time.ElapsedMilliseconds < 15_000, $"{time.ElapsedMilliseconds} ms");
    }

    [Fact]
    public void What_is_no_rtf_is_refused() => Assert.Throws<ForeignException>(() => Read("just text"));

    // ───────────── pictures ─────────────

    /// <summary>GIF and BMP are unknown to RTF.</summary>
    [Fact]
    public void Pictures_become_png()
    {
        byte[] gif = [.. "GIF89a"u8, 2, 0, 1, 0, 0x80, 0, 0, 255, 0, 0, 0, 0, 255, 0x2C, 0, 0, 0, 0, 2, 0, 1, 0, 0, 2, 2, 0x44, 0x0A, 0, 0x3B];
        var png = PngPicture.From(gif);
        Assert.NotNull(png);
        Assert.Equal([0x89, 0x50, 0x4E, 0x47], png[..4]);
        Assert.Null(PngPicture.From(gif[..22]));
        Assert.Null(PngPicture.From([1, 2, 3]));
    }
}
