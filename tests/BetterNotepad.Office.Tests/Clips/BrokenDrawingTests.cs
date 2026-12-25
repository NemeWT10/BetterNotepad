using System.IO.Compression;
using System.Text;
using System.Windows;
using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Office.Tests.SlidesViews;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Office.Tests.Clips;

/// <summary>
/// "Art::GVML ClipFormat" has no public description, so anything may stand in it. Whatever that is: the user sees the chart or the picture
/// that lies beside it on the clipboard, never a message and never nothing.
/// </summary>
public sealed class BrokenDrawingTests
{
    private const string Format = "Art::GVML ClipFormat";

    private static Dictionary<string, byte[]> Parts(byte[] package)
    {
        using var zip = new ZipArchive(new MemoryStream(package));
        return zip.Entries.ToDictionary(static e => e.FullName, static e =>
        {
            using var s = e.Open();
            using var m = new MemoryStream();
            s.CopyTo(m);
            return m.ToArray();
        });
    }

    private static byte[] Pack(Dictionary<string, byte[]> parts)
    {
        using var m = new MemoryStream();
        using (var zip = new ZipArchive(m, ZipArchiveMode.Create, true))
            foreach (var (name, bytes) in parts)
            {
                using var s = zip.CreateEntry(name, CompressionLevel.Fastest).Open();
                s.Write(bytes);
            }
        return m.ToArray();
    }

    /// <summary>Everything one can do to such a package that keeps it a file.</summary>
    private static IEnumerable<(string What, byte[] Bytes)> Broken()
    {
        var whole = OfficeClipTests.FromExcel(true);
        var parts = Parts(whole);
        yield return ("nothing", []);
        yield return ("four bytes", [0x50, 0x4B, 3, 4]);
        yield return ("an old binary file", [0xD0, 0xCF, 0x11, 0xE0, .. new byte[600]]);
        for (var i = 1; i < 12; i++) yield return ($"cut at {i}/12", whole[..(whole.Length * i / 12)]);
        foreach (var name in parts.Keys)
        {
            yield return ($"without {name}", Pack(parts.Where(p => p.Key != name).ToDictionary()));
            foreach (var (what, with) in new[] { ("empty", ""), ("no XML", "\0\u0001 <<< not xml"), ("another root", "<x:other xmlns:x=\"urn:x\"/>"), ("open", "<a><b><c") })
                yield return ($"{name} {what}", Pack(new Dictionary<string, byte[]>(parts) { [name] = Encoding.UTF8.GetBytes(with) }));
            var text = Encoding.UTF8.GetString(parts[name]);
            if (!name.EndsWith(".xml", StringComparison.Ordinal) && !name.EndsWith(".rels", StringComparison.Ordinal)) continue;
            foreach (var (what, from, to) in new[]
            {
                ("other names of relations", "r:id=\"", "r:id=\"x"), ("targets that are not there", "Target=\"", "Target=\"none/"), ("targets outside", "Target=\"", "TargetMode=\"External\" Target=\"http://a.example/"),
                ("no series", "c:ser", "c:none"), ("no values", "c:val", "c:none"), ("words for numbers", "<c:v>", "<c:v>x"), ("huge numbers", "<c:v>", "<c:v>9e999"), ("an unknown kind", "c:barChart", "c:novelChart"),
                ("sizes of nothing", "cx=\"", "cx=\"-"), ("sizes that are words", "cy=\"", "cy=\"tall"), ("enormous sizes", "cx=\"", "cx=\"99999999999999999999"), ("other shapes", "graphicFrame", "contentPart"),
            })
                if (text.Contains(from, StringComparison.Ordinal)) yield return ($"{name}: {what}", Pack(new Dictionary<string, byte[]>(parts) { [name] = Encoding.UTF8.GetBytes(text.Replace(from, to, StringComparison.Ordinal)) }));
            if (text.Contains("lockedCanvas", StringComparison.Ordinal) && text.IndexOf("<a:graphicFrame", StringComparison.Ordinal) is > 0 and var at)
                yield return ("groups in groups without end", Pack(new Dictionary<string, byte[]>(parts) { [name] = Encoding.UTF8.GetBytes(text.Insert(at, string.Concat(Enumerable.Repeat("<a:grpSp>", 20000)) + string.Concat(Enumerable.Repeat("</a:grpSp>", 20000)))) }));
        }
        // bytes that fell over, the same ones every time
        var die = new Random(7);
        for (var i = 0; i < 260; i++)
        {
            var bytes = whole.ToArray();
            for (var n = die.Next(1, 6); n > 0; n--) bytes[die.Next(bytes.Length)] = (byte)die.Next(256);
            yield return ($"spoiled {i}", bytes);
        }
    }

    [Fact]
    public void Reading_never_throws()
    {
        var thrown = Broken().Select(static b => (b.What, Error: Record.Exception(() => SlideFragment.FromOffice(b.Bytes)))).Where(static x => x.Error is not null).Select(static x => $"{x.What}: {x.Error!.GetType().Name} {x.Error.Message}").ToList();
        Assert.True(thrown.Count == 0, string.Join('\n', thrown.Take(30)));
    }

    [Fact]
    public void There_is_always_the_chart_or_its_picture() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([""]);
        int charts = 0, pictures = 0;
        var wrong = new List<string>();
        foreach (var (what, bytes) in Broken())
        {
            var data = new DataObject(Format, new MemoryStream(bytes));
            data.SetData("PNG", new MemoryStream(InsertTests.Png(80, 50)));
            h.Clipboard = data;
            h.View.SelectShapes([]);
            h.View.RunCommand("slides.paste");
            SlidesHarness.Pump();
            var got = h.Editor.Page!.Shapes;
            if (got is [ChartShape c] && h.Editor.ChartPart(c.Id) is not null && h.Editor.ChartCells(c.Id).Cast<object?>().Any(static x => x is double)) charts++;
            else if (got is [PictureShape] && h.View.PasteNote is null) pictures++;
            else wrong.Add($"{what}: {string.Join(", ", got.Select(static s => s.GetType().Name))}");
            if (h.Notices.Count > 0 || h.Broken is not null) wrong.Add($"{what}: said {string.Join(" / ", h.Notices)} {h.Broken?.Message}");
            h.Notices.Clear();
            while (h.Editor.CanUndo) h.Editor.Undo();
        }
        Assert.True(wrong.Count == 0, $"{charts} charts, {pictures} pictures, {wrong.Count} wrong:\n" + string.Join('\n', wrong.Take(40)));
        Assert.True(charts > 20 && pictures > 40, $"{charts} charts, {pictures} pictures: the packages are not varied enough");
    });

    /// <summary>A program that offers a format and then does not give it.</summary>
    private sealed class Refusing : IDataObject
    {
        private readonly byte[] _png = InsertTests.Png(80, 50);
        public object? GetData(string format) => format == "PNG" ? new MemoryStream(_png) : format == Format ? throw new System.Runtime.InteropServices.COMException("not now", unchecked((int)0x800401D3)) : null;
        public object? GetData(string format, bool autoConvert) => GetData(format);
        public object? GetData(Type format) => null;
        public bool GetDataPresent(string format) => format is Format or "PNG";
        public bool GetDataPresent(string format, bool autoConvert) => GetDataPresent(format);
        public bool GetDataPresent(Type format) => false;
        public string[] GetFormats() => [Format, "PNG"];
        public string[] GetFormats(bool autoConvert) => GetFormats();
        public void SetData(object data) { }
        public void SetData(string format, object data) { }
        public void SetData(string format, object data, bool autoConvert) { }
        public void SetData(Type format, object data) { }
    }

    [Fact]
    public void A_format_that_is_not_given_ends_in_the_picture() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([""]);
        h.Clipboard = new Refusing();
        h.View.RunCommand("slides.paste");
        Assert.IsType<PictureShape>(Assert.Single(h.Editor.Page!.Shapes));
        Assert.Empty(h.Notices);
    });

    [Fact]
    public void A_chart_that_is_not_understood_beside_text_is_its_picture() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([""]);
        var parts = Parts(OfficeClipTests.FromExcel(true));
        var chart = parts.Keys.First(static k => k.Contains("chart", StringComparison.OrdinalIgnoreCase) && k.EndsWith(".xml", StringComparison.Ordinal));
        var data = new DataObject(Format, new MemoryStream(Pack(new Dictionary<string, byte[]>(parts) { [chart] = Encoding.UTF8.GetBytes("<x/>") })));
        data.SetData("PNG", new MemoryStream(InsertTests.Png(80, 50)));
        data.SetText("Chart 1");
        h.Clipboard = data;
        h.View.RunCommand("slides.paste");
        Assert.IsType<PictureShape>(Assert.Single(h.Editor.Page!.Shapes));
        Assert.Empty(h.Notices);
    });
}
