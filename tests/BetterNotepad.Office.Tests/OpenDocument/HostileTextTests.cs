using System.Diagnostics;
using System.IO.Compression;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Tests.Word;
using BetterNotepad.OpenDocument;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Word.Reading;

namespace BetterNotepad.Office.Tests.OpenDocument;

/// <summary>Files that are damaged or made to do harm: opened or refused, quickly and without anything outside of them being touched.</summary>
public class HostileTextTests
{
    private const string Start = "<office:document";

    /// <summary>Reads a file the way the converter process does. What comes back has to open as a document. Null when it was refused.</summary>
    private static byte[]? Read(byte[] file, ForeignFormat format, int seconds = 10)
    {
        byte[]? result = null;
        Exception? error = null;
        var time = Stopwatch.StartNew();
        var thread = new Thread(() =>
        {
            try
            {
                result = new OpenDocumentConverter().Read(format, file, new ForeignOptions()).Bytes;
                WordReader.Read(OfficePackage.Open(result));
            }
            catch (Exception e)
            {
                error = e;
            }
        }, 16 << 20) { IsBackground = true };
        thread.Start();
        Assert.True(thread.Join(seconds * 1000), "It takes too long.");
        Assert.True(error is null or ForeignException or InvalidDataException, error?.ToString());
        return error is null ? result : null;
    }

    private static byte[] Flat(string body, string automatic = "", string styles = "") => Encoding.UTF8.GetBytes(
        $"<?xml version=\"1.0\"?>{Start}{OdfXml.AllNamespaces} office:version=\"1.3\" office:mimetype=\"application/vnd.oasis.opendocument.text\"><office:styles>{styles}</office:styles>"
        + $"<office:automatic-styles>{automatic}</office:automatic-styles><office:body><office:text>{body}</office:text></office:body></office:document>");

    private static byte[] Zip(params (string Name, byte[] Data)[] parts)
    {
        var to = new MemoryStream();
        using (var zip = new ZipArchive(to, ZipArchiveMode.Create, true))
            foreach (var (name, data) in parts)
                using (var s = zip.CreateEntry(name, name == "mimetype" ? CompressionLevel.NoCompression : CompressionLevel.Fastest).Open()) s.Write(data);
        return to.ToArray();
    }

    private static readonly (string, byte[]) Mime = ("mimetype", "application/vnd.oasis.opendocument.text"u8.ToArray());

    private static void Damage(byte[] bytes, Random random, int from = 0)
    {
        for (var i = random.Next(1, 12); i > 0; i--)
        {
            var at = random.Next(from, bytes.Length);
            bytes[at] = random.Next(5) switch { 0 => 0xFF, 1 => 0, 2 => (byte)(bytes[at] ^ 1 << random.Next(8)), 3 => (byte)'9', _ => (byte)random.Next(256) };
        }
    }

    [Theory]
    [MemberData(nameof(TextWritingTests.LibreFiles), MemberType = typeof(TextWritingTests))]
    public void Values_and_elements_that_make_no_sense(string name)
    {
        var good = Encoding.UTF8.GetString(TextReadingTests.File(name));
        // the damage keeps the file XML, so that it reaches the readers of the content
        string[] values = ["", "-1", "0", "999999999999", "-99999999cm", "1e308in", "NaN", "none", "%", "\u0000".Replace('\0', ' '), "Standard", "../../x", "#", "rect(,,,)", "true", "9999%", "0*"];
        var places = System.Text.RegularExpressions.Regex.Matches(good, "=\"([^\"]*)\"").Where(m => !m.Value.Contains("urn:", StringComparison.Ordinal) && !m.Value.Contains("http", StringComparison.Ordinal) && !m.Value.Contains("application/", StringComparison.Ordinal)).ToArray();
        var elements = System.Text.RegularExpressions.Regex.Matches(good, "</?(text|table|draw|style):[a-z-]+").ToArray();
        var random = new Random(name.Length * 7919);
        for (var run = 0; run < 60; run++)
        {
            var sb = new StringBuilder(good);
            foreach (var m in Enumerable.Range(0, random.Next(1, 14)).Select(_ => places[random.Next(places.Length)]).DistinctBy(m => m.Index).OrderByDescending(m => m.Index))
                sb.Remove(m.Index + 2, m.Length - 3).Insert(m.Index + 2, values[random.Next(values.Length)]);
            // one kind of element becomes another
            if (run % 3 == 0)
            {
                var from = elements[random.Next(elements.Length)].Value.TrimStart('<', '/');
                var to = elements[random.Next(elements.Length)].Value.TrimStart('<', '/');
                sb.Replace("<" + from + " ", "<" + to + " ").Replace("<" + from + ">", "<" + to + ">").Replace("</" + from + ">", "</" + to + ">").Replace("<" + from + "/", "<" + to + "/");
            }
            if (Read(Encoding.UTF8.GetBytes(sb.ToString()), ForeignFormat.Fodt) is { } docx) new OpenDocumentConverter().Write(ForeignFormat.Odt, docx, new ForeignOptions());
        }
    }

    [Fact]
    public void Bytes_that_were_damaged()
    {
        var converter = new OpenDocumentConverter();
        foreach (var name in TextReadingTests.Files())
        {
            var flat = TextReadingTests.File(name);
            var packed = converter.Write(ForeignFormat.Odt, converter.Read(ForeignFormat.Fodt, flat, new ForeignOptions()).Bytes, new ForeignOptions()).Bytes;
            for (var run = 0; run < 25; run++)
            {
                var random = new Random(run * 31 + name.Length);
                foreach (var (good, format) in new[] { (flat, ForeignFormat.Fodt), (packed, ForeignFormat.Odt) })
                {
                    var bytes = run % 5 == 0 ? good[..random.Next(1, good.Length)] : (byte[])good.Clone();
                    Damage(bytes, random);
                    Read(bytes, format);
                }
            }
        }
    }

    [Fact]
    public void Numbers_that_ask_for_too_much()
    {
        const string cell = "<table:table-cell><text:p>x</text:p></table:table-cell>";
        Read(Flat("<text:p>a<text:s text:c=\"2000000000\"/>b</text:p>"), ForeignFormat.Fodt);
        Read(Flat($"<table:table><table:table-column table:number-columns-repeated=\"2000000000\"/><table:table-row>{cell}</table:table-row></table:table>"), ForeignFormat.Fodt);
        Read(Flat($"<table:table><table:table-column/><table:table-row table:number-rows-repeated=\"2000000000\">{cell}</table:table-row></table:table>"), ForeignFormat.Fodt);
        Read(Flat("<table:table><table:table-column/><table:table-row><table:table-cell table:number-columns-repeated=\"2000000000\"><text:p>x</text:p></table:table-cell></table:table-row></table:table>"), ForeignFormat.Fodt);
        Read(Flat($"<table:table><table:table-column/><table:table-row><table:table-cell table:number-columns-spanned=\"2000000000\" table:number-rows-spanned=\"2000000000\"><text:p>x</text:p></table:table-cell></table:table-row></table:table>"), ForeignFormat.Fodt);
        Read(Flat("<text:section text:style-name=\"S\"><text:p>x</text:p></text:section>", "<style:style style:name=\"S\" style:family=\"section\"><style:section-properties><style:columns fo:column-count=\"2000000000\"/></style:section-properties></style:style>"), ForeignFormat.Fodt);
        Read(Flat("<text:list text:style-name=\"L\"><text:list-item text:start-value=\"2000000000\"><text:p>x</text:p></text:list-item></text:list>",
            "<text:list-style style:name=\"L\"><text:list-level-style-number text:level=\"2000000000\" text:display-levels=\"2000000000\" style:num-format=\"1\"/><text:list-level-style-number text:level=\"-5\" style:num-format=\"i\"/></text:list-style>"), ForeignFormat.Fodt);
    }

    [Theory]
    [InlineData("<text:section>", "</text:section>")]
    [InlineData("<text:list><text:list-item>", "</text:list-item></text:list>")]
    [InlineData("<table:table><table:table-row><table:table-cell>", "</table:table-cell></table:table-row></table:table>")]
    [InlineData("<text:p><draw:frame><draw:text-box>", "</draw:text-box></draw:frame></text:p>")]
    [InlineData("<text:p><draw:g>", "</draw:g></text:p>")]
    [InlineData("<text:p><text:note text:note-class=\"footnote\"><text:note-body>", "</text:note-body></text:note></text:p>")]
    [InlineData("<text:p><office:annotation>", "</office:annotation></text:p>")]
    [InlineData("<text:table-of-content><text:index-body>", "</text:index-body></text:table-of-content>")]
    public void Elements_inside_of_each_other_without_end(string open, string close)
    {
        foreach (var depth in new[] { 40, 400, 20_000 })
            Read(Flat(string.Concat(Enumerable.Repeat(open, depth)) + "<text:p>x</text:p>" + string.Concat(Enumerable.Repeat(close, depth))), ForeignFormat.Fodt);
        Read(Flat("<text:p>" + string.Concat(Enumerable.Repeat("<text:span>", 20_000)) + "x" + string.Concat(Enumerable.Repeat("</text:span>", 20_000)) + "</text:p>"), ForeignFormat.Fodt);
    }

    [Fact]
    public void Styles_that_rest_on_themselves()
    {
        const string styles = "<style:style style:name=\"A\" style:family=\"paragraph\" style:parent-style-name=\"B\" style:next-style-name=\"A\"/><style:style style:name=\"B\" style:family=\"paragraph\" style:parent-style-name=\"A\"/>"
            + "<style:style style:name=\"C\" style:family=\"text\" style:parent-style-name=\"C\"/><style:style style:name=\"G\" style:family=\"graphic\" style:parent-style-name=\"G\"/>";
        var docx = Read(Flat("<text:p text:style-name=\"A\">a<text:span text:style-name=\"C\">b</text:span></text:p>", styles: styles), ForeignFormat.Fodt);
        Assert.NotNull(docx);
        new OpenDocumentConverter().Write(ForeignFormat.Odt, docx, new ForeignOptions());
    }

    [Fact]
    public void An_archive_that_grows_without_end_is_refused()
    {
        // 600 MB of blanks in each of four parts, half a megabyte packed
        var blanks = new byte[8 << 20];
        blanks.AsSpan().Fill((byte)' ');
        var to = new MemoryStream();
        using (var zip = new ZipArchive(to, ZipArchiveMode.Create, true))
        {
            using (var s = zip.CreateEntry("mimetype", CompressionLevel.NoCompression).Open()) s.Write(Mime.Item2);
            foreach (var name in new[] { "content.xml", "styles.xml", "meta.xml", "settings.xml" })
                using (var s = zip.CreateEntry(name, CompressionLevel.Fastest).Open())
                    for (var i = 0; i < 75; i++) s.Write(blanks);
        }
        Assert.Null(Read(to.ToArray(), ForeignFormat.Odt, 30));
    }

    [Fact]
    public void Entities_are_not_expanded_and_files_not_read()
    {
        const string bomb = "<!DOCTYPE x [<!ENTITY a \"aaaaaaaaaa\"><!ENTITY b \"&a;&a;&a;&a;&a;&a;&a;&a;\"><!ENTITY c \"&b;&b;&b;&b;&b;&b;&b;\">]>";
        const string file = "<!DOCTYPE x [<!ENTITY a SYSTEM \"file:///C:/Windows/win.ini\">]>";
        foreach (var type in new[] { bomb, file })
        {
            var text = Encoding.UTF8.GetString(Flat("<text:p>&a;</text:p>")).Replace(Start, type + Start, StringComparison.Ordinal);
            Assert.Null(Read(Encoding.UTF8.GetBytes(text), ForeignFormat.Fodt));
        }
    }

    [Theory]
    [InlineData("../../../../Windows/win.ini")]
    [InlineData("file:///C:/Windows/win.ini")]
    [InlineData("\\\\server\\share\\picture.png")]
    [InlineData("http://192.0.2.1/picture.png")]
    [InlineData("Pictures/../../secret.png")]
    public void Pictures_from_outside_are_not_fetched(string href)
    {
        var content = Encoding.UTF8.GetString(Flat($"<text:p>a<draw:frame svg:width=\"2cm\" svg:height=\"2cm\"><draw:image xlink:href=\"{href}\"/></draw:frame></text:p>")).Replace(Start, "<office:document-content", StringComparison.Ordinal)
            .Replace("</office:document>", "</office:document-content>", StringComparison.Ordinal);
        var docx = Read(Zip(Mime, ("content.xml", Encoding.UTF8.GetBytes(content))), ForeignFormat.Odt);
        Assert.NotNull(docx);
        var package = OfficePackage.Open(docx);
        Assert.DoesNotContain(package.PartNames, p => p.StartsWith("word/media/", StringComparison.Ordinal));
        // and nothing that would make another program fetch it
        foreach (var part in new[] { "" }.Concat(package.PartNames)) Assert.DoesNotContain(package.RelsOf(part), r => r.External);
    }

    [Fact]
    public void Kept_macros_and_settings_cannot_leave_their_folder()
    {
        var content = Encoding.UTF8.GetString(Flat("<text:p>a</text:p>")).Replace(Start, "<office:document-content", StringComparison.Ordinal).Replace("</office:document>", "</office:document-content>", StringComparison.Ordinal);
        var odt = Zip(Mime, ("content.xml", Encoding.UTF8.GetBytes(content)), ("Basic/../../../evil.xml", "<x/>"u8.ToArray()), ("Basic/script-lc.xml", "<x/>"u8.ToArray()));
        var docx = Read(odt, ForeignFormat.Odt);
        Assert.NotNull(docx);
        var back = new OpenDocumentConverter().Write(ForeignFormat.Odt, docx, new ForeignOptions()).Bytes;
        Assert.DoesNotContain(new ZipInput(new ZipSource(back)).Items, i => i.Name.Contains("..", StringComparison.Ordinal));
    }
}
