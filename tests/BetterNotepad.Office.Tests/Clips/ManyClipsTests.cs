using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Input;
using BetterNotepad.Office.Tests.Grid;
using BetterNotepad.Office.Tests.SlidesViews;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Model;
using Xunit.Abstractions;
using GridView = BetterNotepad.Office.Tests.Grid.ViewHarness;
using PagesView = BetterNotepad.Office.Tests.WordViews.ViewHarness;

namespace BetterNotepad.Office.Tests.Clips;

/// <summary>
/// The same for a whole folder of documents: BN_CLIPS_MANY = what tools/OfficeCorpus/data-object.ps1 -InDir has written. Every word the program
/// itself gives as plain text has to be in what we read from its HTML and RTF, in what it saves as a web page, and in what arrives in each view.
/// </summary>
public sealed partial class ManyClipsTests(ITestOutputHelper output)
{
    private static string? Root => Environment.GetEnvironmentVariable("BN_CLIPS_MANY") is { Length: > 0 } d && Directory.Exists(d) ? d : null;

    [GeneratedRegex(@"[\p{L}\p{N}]+")]
    private static partial Regex Word();

    private static Dictionary<string, int> Words(string s) => Word().Matches(s).Select(static m => m.Value).GroupBy(static w => w, StringComparer.Ordinal).ToDictionary(static g => g.Key, static g => g.Count(), StringComparer.Ordinal);

    /// <summary>How many of the words are missing, and which.</summary>
    private static (int All, int Gone, string Which) Missing(Dictionary<string, int> all, string there)
    {
        var have = Words(there);
        var gone = all.Select(w => (w.Key, Count: Math.Max(0, w.Value - have.GetValueOrDefault(w.Key)))).Where(static w => w.Count > 0).ToList();
        return (all.Values.Sum(), gone.Sum(static w => w.Count), string.Join(' ', gone.OrderByDescending(static w => w.Count).Take(14).Select(static w => w.Count > 1 ? $"{w.Key}×{w.Count}" : w.Key)));
    }

    private static string Flat(IEnumerable<ClipBlock> blocks)
    {
        var sb = new StringBuilder();
        foreach (var b in blocks)
            if (b is ClipParagraph p) sb.Append(string.Concat(p.Runs.Select(static r => r.Text))).Append('\n');
            else if (b is ClipTable t)
                foreach (var c in t.Rows.SelectMany(static r => r.Cells)) sb.Append(Flat(c.Blocks)).Append('\t');
        return sb.ToString();
    }

    private static string? Read(string folder, string name, Encoding? encoding = null) => Path.Combine(folder, name) is var f && File.Exists(f) ? (encoding ?? Encoding.UTF8).GetString(File.ReadAllBytes(f)).TrimEnd('\0') : null;

    private static System.Windows.DataObject Data(string folder)
    {
        var d = new System.Windows.DataObject();
        if ((Read(folder, "HTML Format.bin") ?? Read(folder, "HTML Format (not listed).bin")) is { } html) d.SetData(System.Windows.DataFormats.Html, html);
        if (Read(folder, "Rich Text Format.bin", Encoding.Latin1) is { } rtf) d.SetData(System.Windows.DataFormats.Rtf, rtf);
        if (Read(folder, "UnicodeText (not listed).bin", Encoding.Unicode) is { } text) d.SetData(System.Windows.DataFormats.UnicodeText, text);
        return d;
    }

    [Fact]
    public void No_word_is_lost()
    {
        if (Root is not { } root) return;
        var lines = new List<string>();
        foreach (var folder in Directory.GetDirectories(root).Order(StringComparer.Ordinal))
        {
            var name = Path.GetFileName(folder);
            var data = Data(folder);
            if (data.GetData(System.Windows.DataFormats.UnicodeText) is not string text) continue;
            var words = Words(text);
            void Check(string what, Func<string?> read)
            {
                string? got = null;
                var error = Record.Exception(() => got = read());
                if (error is not null) lines.Add($"{name,-28} {what,-14} ERROR {error.GetType().Name}: {error.Message}");
                else if (got is not null && Missing(words, got) is { Gone: > 0 } m) lines.Add($"{name,-28} {what,-14} {m.Gone} of {m.All} words: {m.Which}");
            }
            Check("html", () => data.GetData(System.Windows.DataFormats.Html) is string h ? Flat(HtmlClip.Read(h).Blocks) : null);
            Check("rtf", () => data.GetData(System.Windows.DataFormats.Rtf) is string r ? Flat(RtfClip.Read(r).Blocks) : null);
            // a book of several sheets has a page for each
            var pages = Directory.GetDirectories(folder).SelectMany(static d => Directory.GetFiles(d, "sheet001.htm")).Append(Path.Combine(folder, "page.htm")).First();
            Check("web page", () => Decoded(pages) is { } h ? Flat(HtmlClip.Read(h).Blocks) : null);
            Check("in slides", () => OnSlide(data));
            Check("in a text", () => OnPage(data));
            Check("in a sheet", () => InSheet(data));
        }
        foreach (var l in lines) output.WriteLine("MANY " + l);
        output.WriteLine($"MANY {Directory.GetDirectories(root).Length} documents, {lines.Count} lines");
        Assert.DoesNotContain(lines, static l => l.Contains("ERROR", StringComparison.Ordinal));
    }

    /// <summary>A saved page in the encoding it names itself.</summary>
    private static string? Decoded(string path)
    {
        if (!File.Exists(path)) return null;
        var bytes = File.ReadAllBytes(path);
        var charset = Regex.Match(Encoding.Latin1.GetString(bytes, 0, Math.Min(bytes.Length, 4000)), "charset=\"?([\\w-]+)").Groups[1].Value;
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        return (charset.Length > 0 ? Encoding.GetEncoding(charset) : Encoding.UTF8).GetString(bytes);
    }

    private static string OnSlide(System.Windows.IDataObject data)
    {
        var got = "";
        SlidesHarness.Run(() =>
        {
            using var h = SlidesHarness.Of([""]);
            h.Clipboard = data;
            h.View.RunCommand("slides.paste");
            SlidesHarness.Pump();
            got = string.Join('\n', PresentationEditorTexts(h));
            if (h.Notices.Count > 0) throw new InvalidOperationException("said: " + string.Join(" / ", h.Notices));
            if (h.Broken is { } ex) throw new InvalidOperationException("not drawn: " + ex.Message, ex);
        });
        return got;
    }

    private static IEnumerable<string> PresentationEditorTexts(SlidesHarness h) => BetterNotepad.Slides.Editing.PresentationEditor.TextsOf(h.Editor.Page!).Select(static t => t.Item2.PlainText);

    private static string OnPage(System.Windows.IDataObject data)
    {
        var got = "";
        PagesView.Run(() =>
        {
            using var h = PagesView.Of([""]);
            h.Clipboard = data;
            h.Key(Key.V, ModifierKeys.Control);
            h.Settle();
            if (h.Broken is { } ex) throw new InvalidOperationException("not laid out: " + ex.Message, ex);
            // (that pictures are missing is said here: the program that kept them in files is not running any more)
            h.Key(Key.A, ModifierKeys.Control);
            h.Key(Key.C, ModifierKeys.Control);
            got = h.Clipboard?.GetData(System.Windows.DataFormats.UnicodeText) as string ?? "";
        });
        return got;
    }

    private static string InSheet(System.Windows.IDataObject data)
    {
        var got = new StringBuilder();
        GridHarness.OnUi(() =>
        {
            using var h = new GridView();
            h.Clipboard = data;
            h.Select("A1").Key(Key.V, ctrl: true);
            var r = GridView.R(h.Selected);
            for (var row = r.Top; row <= r.Bottom; row++)
                for (var c = r.Left; c <= r.Right; c++) got.Append(h.Sheet.Text(row, c).Text).Append('\t');
        });
        return got.ToString();
    }
}
