using System.Diagnostics;
using System.Reflection;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Timing;
using Xunit;

namespace BetterNotepad.Office.Tests.OpenDocument;

/// <summary>Whole presentations in the form LibreOffice writes them (LibreSlides\*.fodp, contents invented), good, damaged and hostile.</summary>
public class DeckFileTests
{
    private const string Folder = "libre-slides/";

    private static byte[] File(string name)
    {
        using var s = Assembly.GetExecutingAssembly().GetManifestResourceStream($"{Folder}{name}.fodp")!;
        var to = new MemoryStream();
        s.CopyTo(to);
        return to.ToArray();
    }

    private static IEnumerable<string> Files() => Assembly.GetExecutingAssembly().GetManifestResourceNames().Where(n => n.StartsWith(Folder, StringComparison.Ordinal)).Select(static n => n[Folder.Length..^5]).Order(StringComparer.Ordinal);

    public static TheoryData<string> AllFiles() => [.. Files()];

    private static (Presentation Deck, OfficePackage Package, ForeignResult Result) Read(byte[] file, ForeignFormat format = ForeignFormat.Fodp)
    {
        var r = new OpenDocumentConverter().Read(format, file, new ForeignOptions { Polish = true });
        var package = OfficePackage.Open(r.Bytes);
        var deck = PresentationReader.Read(package);
        PresentationReader.ReadAll(deck);
        return (deck, package, r);
    }

    private static (Presentation Deck, OfficePackage Package, ForeignResult Result) Read(string name) => Read(File(name));

    private static string TextOf(Shape s) => (s as AutoShape)?.Text?.PlainText ?? "";

    [Fact]
    public void There_are_files() => Assert.Equal(14, Files().Count());

    [Theory]
    [MemberData(nameof(AllFiles))]
    public void Every_part_is_sound_and_nothing_is_lost(string name)
    {
        var (deck, package, result) = Read(name);
        Assert.Empty(result.Losses);
        Assert.All(deck.Slides, static s => Assert.Null(s.Problem));
        foreach (var part in package.PartNames.Where(static p => p.EndsWith(".xml", StringComparison.Ordinal)))
        {
            var xml = System.Xml.Linq.XDocument.Parse(package.ReadText(part));
            foreach (var id in System.Xml.Linq.Extensions.Attributes(xml.Descendants()).Where(static a => a.Name.NamespaceName == Namespaces.R && a.Value.Length > 0)) Assert.NotNull(package.RelById(part, id.Value));
        }
    }

    [Theory]
    [MemberData(nameof(AllFiles))]
    public void There_and_back_shows_the_same(string name)
    {
        var (was, _, first) = Read(name);
        foreach (var format in new[] { ForeignFormat.Odp, ForeignFormat.Fodp })
        {
            var written = new OpenDocumentConverter().Write(format, first.Bytes, new ForeignOptions());
            Assert.Empty(written.Losses);
            var (now, _, _) = Read(written.Bytes, format);
            Assert.Equal(was.Masters.Length, now.Masters.Length);
            Assert.Equal(was.Slides.Select(static s => (s.Hidden, s.Notes?.Text ?? "", s.Comments.Length, s.Timing.Effects.Length, s.Transition?.Kind)), now.Slides.Select(static s => (s.Hidden, s.Notes?.Text ?? "", s.Comments.Length, s.Timing.Effects.Length, s.Transition?.Kind)));
            foreach (var (a, b) in was.Slides.Zip(now.Slides))
            {
                Assert.Equal(a.AllShapes().Select(static s => (s.GetType(), s.Placeholder?.Type, TextOf(s))), b.AllShapes().Select(static s => (s.GetType(), s.Placeholder?.Type, TextOf(s))));
                foreach (var (x, y) in a.AllShapes().Zip(b.AllShapes()))
                    if (x.OwnBox is { } box && y.OwnBox is { } other) Assert.True(Math.Abs(box.X - other.X) + Math.Abs(box.Y - other.Y) + Math.Abs(box.Width - other.Width) + Math.Abs(box.Height - other.Height) < 400, $"{x.Name}: {box} {other}");
            }
        }
    }

    [Fact]
    public void Letters_of_the_automatic_color_are_seen()
    {
        // "0 %" stands beside the automatic color in every file of LibreOffice
        foreach (var name in Files())
        {
            var (_, package, _) = Read(name);
            foreach (var part in package.PartNames.Where(static p => p.StartsWith("ppt/slide", StringComparison.Ordinal) && p.EndsWith(".xml", StringComparison.Ordinal)))
                foreach (var letters in package.ReadXml(part)!.Descendants().Where(static e => e.Name is "a:rPr" or "a:defRPr"))
                    Assert.DoesNotContain(letters.Child("a:solidFill")?.Descendants() ?? [], static e => e.Name == "a:alpha" && e["val"] == "0");
        }
    }

    [Fact]
    public void Cells_have_the_looks_of_their_row()
    {
        var table = Read("05-table").Deck.Slides[0].AllShapes().OfType<TableShape>().Single().Table;
        Assert.Contains("2A6099", table[0, 0].Xml);
        Assert.Contains("DEE6EF", table[1, 1].Xml);
        Assert.Contains("FFFFFF", table[0, 2].Text.Xml);
        Assert.Equal((2, 2), (table[0, 0].ColumnSpan, table[1, 0].RowSpan));
    }

    [Fact]
    public void Shapes_become_those_of_Office()
    {
        var shapes = Read("03-shapes").Deck.Slides[0];
        var presets = shapes.AllShapes().Select(static s => s.Properties?.Child("a:prstGeom")?["prst"]).OfType<string>().ToList();
        foreach (var p in new[] { "rect", "roundRect", "ellipse", "rightArrow" }) Assert.Contains(p, presets);
        // its smile has other eyes than that of Office: the outline itself comes along
        Assert.Single(shapes.AllShapes(), static s => s.Properties?.Child("a:custGeom") is not null);
        var connector = shapes.AllShapes().OfType<ConnectorShape>().First(static c => c.Start is not null);
        Assert.Equal(("Prostokąt", "Elipsa"), (TextOf(shapes.Find(connector.Start!.Value.Shape)!), TextOf(shapes.Find(connector.End!.Value.Shape)!)));
        Assert.Equal(-45, Assert.Single(shapes.AllShapes(), static s => TextOf(s) == "Obrócony").OwnBox!.Value.Rotation is var r && r > 180 ? r - 360 : r, 1);
    }

    [Theory]
    [InlineData("LibreOffice/24.8", 90, 0)]
    [InlineData("LibreOffice/24.8", 30, 60)]
    [InlineData("LibreOffice/24.8", null, 0)]
    [InlineData("MicrosoftOffice/16.0 MicrosoftPowerPoint", 0, 0)]
    [InlineData("MicrosoftOffice/16.0 MicrosoftPowerPoint", 90, 270)]
    public void Pies_begin_where_the_program_that_wrote_them_has_it(string generator, int? offset, int first)
    {
        var text = Encoding.UTF8.GetString(File("06-chart")).Replace("LibreOffice/24.8.4.2", generator).Replace("chart:class=\"chart:bar\"", "chart:class=\"chart:circle\"")
            .Replace("<style:chart-properties chart:include-hidden-cells", $"<style:chart-properties{(offset is { } o ? $" chart:angle-offset=\"{o}\"" : "")} chart:include-hidden-cells");
        var (_, package, _) = Read(Encoding.UTF8.GetBytes(text));
        var chart = package.ReadXml(package.PartNames.Single(static p => p.StartsWith("ppt/charts/chart", StringComparison.Ordinal) && p.EndsWith(".xml", StringComparison.Ordinal)))!;
        Assert.Equal(first.ToString(System.Globalization.CultureInfo.InvariantCulture), chart.Descendant("c:firstSliceAng")!["val"]);
    }

    [Fact]
    public void Effects_start_as_they_did()
    {
        var effects = Read("08-animations").Deck.Slides[0].Timing.Effects;
        Assert.Equal([(10, EffectStart.OnClick), (2, EffectStart.OnClick), (22, EffectStart.WithPrevious)], effects.Select(static e => (e.Preset, e.Start)));
    }

    // ───────────── damage ─────────────

    private static readonly string[] Bits = ["", "0", "-1", "1e308", "NaN", "99999999999999999999", "100%", "-50000cm", "#zzzzzz", "none", "url(", "\u0000", "Default-title", "$0 *(", "id1"];

    /// <summary>A damaged file may be refused; what comes out otherwise has to open. Nothing may hang.</summary>
    private static void Try(byte[] file, ForeignFormat format, string what)
    {
        var clock = Stopwatch.StartNew();
        ForeignResult result;
        try
        {
            result = new OpenDocumentConverter().Read(format, file, new ForeignOptions());
        }
        catch (Exception e) when (e is ForeignException or InvalidDataException or System.Xml.XmlException or FormatException or OverflowException or ArgumentException or InvalidOperationException or IOException)
        {
            Assert.True(clock.Elapsed.TotalSeconds < 20, what);
            return;
        }
        Assert.True(clock.Elapsed.TotalSeconds < 20, what);
        try
        {
            using var package = OfficePackage.Open(result.Bytes);
            var deck = PresentationReader.Read(package);
            PresentationReader.ReadAll(deck);
            Assert.All(deck.Slides, static s => Assert.Null(s.Problem));
            // and it can be written again
            _ = new OpenDocumentConverter().Write(ForeignFormat.Odp, result.Bytes, new ForeignOptions());
        }
        catch (Exception e)
        {
            throw new InvalidOperationException($"{what}: {e.Message}", e);
        }
    }

    [Theory]
    [MemberData(nameof(AllFiles))]
    public void Values_out_of_order_do_no_harm(string name)
    {
        var text = Encoding.UTF8.GetString(File(name));
        var start = text.IndexOf("<office:styles>", StringComparison.Ordinal);
        for (var seed = 0; seed < 25; seed++)
        {
            var random = new Random(seed * 7919 + name.Length);
            var broken = new StringBuilder(text);
            for (var n = random.Next(1, 12); n > 0; n--)
            {
                // the value of an attribute somewhere in the file
                var open = broken.ToString().IndexOf("=\"", random.Next(start, broken.Length - 1000), StringComparison.Ordinal);
                if (open < 0) continue;
                var close = broken.ToString().IndexOf('"', open + 2);
                if (close < 0) continue;
                broken.Remove(open + 2, close - open - 2).Insert(open + 2, Bits[random.Next(Bits.Length)].Replace("\0", ""));
            }
            Try(Encoding.UTF8.GetBytes(broken.ToString()), ForeignFormat.Fodp, $"{name}, seed {seed}");
        }
    }

    [Theory]
    [MemberData(nameof(AllFiles))]
    public void Missing_and_doubled_pieces_do_no_harm(string name)
    {
        for (var seed = 0; seed < 25; seed++)
        {
            var random = new Random(seed * 104729 + name.Length);
            var doc = System.Xml.Linq.XDocument.Parse(Encoding.UTF8.GetString(File(name)));
            for (var n = random.Next(1, 10); n > 0; n--)
            {
                var all = doc.Root!.Descendants().ToList();
                var e = all[random.Next(all.Count)];
                switch (random.Next(3))
                {
                    case 0: e.Remove(); break;
                    case 1: e.AddAfterSelf(new System.Xml.Linq.XElement(e)); break;
                    default: e.ReplaceWith(e.Nodes().ToList()); break;
                }
            }
            Try(Encoding.UTF8.GetBytes(doc.ToString()), ForeignFormat.Fodp, $"{name}, seed {seed}");
        }
    }

    [Fact]
    public void Broken_bytes_do_no_harm()
    {
        foreach (var name in Files())
        {
            var whole = new OpenDocumentConverter().Write(ForeignFormat.Odp, Read(name).Result.Bytes, new ForeignOptions()).Bytes;
            for (var seed = 0; seed < 12; seed++)
            {
                var random = new Random(seed);
                var file = seed % 4 == 0 ? whole[..random.Next(whole.Length)] : (byte[])whole.Clone();
                for (var n = random.Next(1, 30); n > 0 && file.Length > 0; n--) file[random.Next(file.Length)] = (byte)random.Next(256);
                Try(file, ForeignFormat.Odp, $"{name}, seed {seed}");
            }
        }
    }

    // ───────────── files made to do harm ─────────────

    private static void Hostile(string body, string styles = "", string automatic = "", string? masters = null) =>
        Try(DeckReadingTests.File(body, DeckReadingTests.Styles() + styles, DeckReadingTests.Automatic + automatic, masters ?? DeckReadingTests.Master()), ForeignFormat.Fodp, body[..Math.Min(80, body.Length)]);

    private static string Page(string inside) => $"<draw:page draw:name=\"a\" draw:master-page-name=\"Default\">{inside}</draw:page>";

    private static string Nested(string open, string close, int depth, string inside = "") => string.Concat(Enumerable.Repeat(open, depth)) + inside + string.Concat(Enumerable.Repeat(close, depth));

    [Fact]
    public void Deep_nests_end()
    {
        foreach (var depth in new[] { 90, 3000 })
        {
            Hostile(Page(Nested("<draw:g>", "</draw:g>", depth, "<draw:rect svg:width=\"1cm\" svg:height=\"1cm\"/>")));
            Hostile(Page("<draw:frame svg:width=\"5cm\" svg:height=\"5cm\"><draw:text-box>" + Nested("<text:list><text:list-item>", "</text:list-item></text:list>", depth, "<text:p>x</text:p>") + "</draw:text-box></draw:frame>"));
            Hostile(Page("<draw:frame svg:width=\"5cm\" svg:height=\"5cm\"><draw:text-box><text:p>" + Nested("<text:span>", "</text:span>", depth, "x") + "</text:p></draw:text-box></draw:frame>"));
            Hostile(Page("<anim:par presentation:node-type=\"timing-root\"><anim:seq presentation:node-type=\"main-sequence\">" + Nested("<anim:par>", "</anim:par>", depth, "<anim:set smil:targetElement=\"x\"/>") + "</anim:seq></anim:par>"));
            Hostile(Page("<draw:frame svg:width=\"5cm\" svg:height=\"5cm\">" + Nested("<table:table><table:table-row><table:table-cell><draw:frame>", "</draw:frame></table:table-cell></table:table-row></table:table>", depth) + "</draw:frame>"));
        }
    }

    [Fact]
    public void Huge_numbers_of_things_are_cut_off()
    {
        const string many = "2000000000";
        Hostile(Page($"<draw:frame svg:width=\"5cm\" svg:height=\"5cm\"><table:table><table:table-column table:number-columns-repeated=\"{many}\"/><table:table-row table:number-rows-repeated=\"{many}\"><table:table-cell table:number-columns-repeated=\"{many}\" table:number-columns-spanned=\"{many}\" table:number-rows-spanned=\"{many}\"><text:p><text:s text:c=\"{many}\"/>x</text:p></table:table-cell></table:table-row></table:table></draw:frame>"));
        Hostile(Page("<draw:frame svg:width=\"1e300cm\" svg:height=\"-1e300cm\" svg:x=\"NaN\"><draw:text-box><text:p>x</text:p></draw:text-box></draw:frame>"));
        Hostile(string.Concat(Enumerable.Repeat(Page(""), 5000)));
    }

    [Fact]
    public void Things_that_name_each_other_end()
    {
        Hostile(Page("<draw:rect draw:style-name=\"a1\" svg:width=\"1cm\" svg:height=\"1cm\"/>"),
            "<style:style style:name=\"a1\" style:family=\"graphic\" style:parent-style-name=\"a2\"/><style:style style:name=\"a2\" style:family=\"graphic\" style:parent-style-name=\"a1\"/>");
        // formulas of a shape that ask for each other, a tree of them that doubles at every step
        var doubling = string.Concat(Enumerable.Range(0, 200).Select(static i => $"<draw:equation draw:name=\"f{i}\" draw:formula=\"?f{i + 1} +?f{i + 1} \"/>")) + "<draw:equation draw:name=\"f200\" draw:formula=\"?f200 \"/>";
        Hostile(Page($"<draw:custom-shape svg:width=\"3cm\" svg:height=\"3cm\"><draw:enhanced-geometry svg:viewBox=\"0 0 100 100\" draw:enhanced-path=\"M ?f0 0 L 100 100 Z N\">{doubling}</draw:enhanced-geometry></draw:custom-shape>"));
        Hostile(Page($"<draw:custom-shape svg:width=\"3cm\" svg:height=\"3cm\"><draw:enhanced-geometry svg:viewBox=\"0 0 100 100\" draw:enhanced-path=\"M 0 0 L 100 100\"><draw:equation draw:name=\"f0\" draw:formula=\"{new string('(', 20000)}1\"/></draw:enhanced-geometry></draw:custom-shape>"));
    }

    [Fact]
    public void Nothing_outside_of_the_file_is_fetched()
    {
        // addresses of pictures stay addresses or are left out; no file of the computer comes along
        var secret = Path.Combine(AppContext.BaseDirectory, $"bn-{Guid.NewGuid():N}.txt");
        System.IO.File.WriteAllText(secret, "tajemnica");
        try
        {
            foreach (var address in new[] { new Uri(secret).AbsoluteUri, "../../../../" + Path.GetFileName(secret), secret })
            {
                var file = DeckReadingTests.File(Page($"<draw:frame svg:width=\"5cm\" svg:height=\"5cm\"><draw:image xlink:href=\"{address}\"/></draw:frame><draw:frame svg:width=\"5cm\" svg:height=\"5cm\"><draw:object xlink:href=\"{address}\"/></draw:frame>"), DeckReadingTests.Styles(), DeckReadingTests.Automatic, DeckReadingTests.Master());
                using var package = OfficePackage.Open(new OpenDocumentConverter().Read(ForeignFormat.Fodp, file, new ForeignOptions()).Bytes);
                Assert.All(package.PartNames, p => Assert.DoesNotContain("tajemnica", Encoding.UTF8.GetString(package.ReadBytes(p))));
            }
            var entity = Encoding.UTF8.GetBytes($"<?xml version=\"1.0\"?><!DOCTYPE x [<!ENTITY e SYSTEM \"{new Uri(secret).AbsoluteUri}\">]><office:document{OdfXml.AllNamespaces} office:mimetype=\"application/vnd.oasis.opendocument.presentation\"><office:body><office:presentation>{Page("<draw:frame><draw:text-box><text:p>&e;</text:p></draw:text-box></draw:frame>")}</office:presentation></office:body></office:document>");
            try
            {
                using var package = OfficePackage.Open(new OpenDocumentConverter().Read(ForeignFormat.Fodp, entity, new ForeignOptions()).Bytes);
                Assert.All(package.PartNames, p => Assert.DoesNotContain("tajemnica", Encoding.UTF8.GetString(package.ReadBytes(p))));
            }
            catch (Exception e) when (e is InvalidDataException or ForeignException or System.Xml.XmlException)
            {
                // refused, which is as good
            }
        }
        finally
        {
            System.IO.File.Delete(secret);
        }
    }
}
