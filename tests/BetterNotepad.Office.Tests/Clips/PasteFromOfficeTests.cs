using System.Windows.Input;
using BetterNotepad.Office.Tests.Grid;
using BetterNotepad.Office.Tests.SlidesViews;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Sheet;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View;
using GridView = BetterNotepad.Office.Tests.Grid.ViewHarness;
using PagesView = BetterNotepad.Office.Tests.WordViews.ViewHarness;

namespace BetterNotepad.Office.Tests.Clips;

/// <summary>What the real Word and Excel give, pasted into sheets, slides and pages.</summary>
public sealed class PasteFromOfficeTests
{
    [Fact]
    public void Cells_of_Excel_keep_their_looks_in_a_sheet() => GridHarness.OnUi(() =>
    {
        using var h = new GridView();
        h.Clipboard = OfficeClips.Of("excel");
        h.Select("A1").Key(Key.V, ctrl: true);
        Assert.Equal(GridView.R("A1:E1"), h.Sheet.MergeAt(0, 0));
        Assert.True(h.Sheet.Style(0, 0).Font.Bold);
        Assert.Equal(SheetColor.Rgb(0x2D6A8F), h.Sheet.Style(0, 0).Fill.Foreground);
        Assert.Equal(["2026-03-02", "Tulipany", "1 250", "3,50 zł", "32,0%"], new[] { "A3", "B3", "C3", "D3", "E3" }.Select(c => h.Text(c).Replace('\u00A0', ' ')));
        Assert.Equal((CellValue.Of(1250.0), CellValue.Of(3.5), CellValue.Of(0.32)), (h.Sheet.Value(2, 2), h.Sheet.Value(2, 3), h.Sheet.Value(2, 4)));
        Assert.True(h.Sheet.Style(4, 1).Font.Italic);
        Assert.Equal(SheetColor.Rgb(0xC00000), h.Sheet.Style(4, 1).Font.Color);
        Assert.True(h.Sheet.Style(6, 2).Font.Bold);
    });

    [Fact]
    public void Text_of_Word_around_a_table_is_not_lost_in_a_sheet() => GridHarness.OnUi(() =>
    {
        using var h = new GridView();
        h.Clipboard = OfficeClips.Of("word");
        h.Select("A1").Key(Key.V, ctrl: true);
        Assert.Equal("Plan na wiosnę", h.Text("A1"));
        Assert.Contains("wywiesić cennik", h.Text("A5") + h.Text("B5"));
        Assert.Equal(["Niedziela", "10:00", "13:00"], new[] { "A8", "B8", "C8" }.Select(h.Text));
    });

    [Fact]
    public void Cells_of_Excel_become_a_table_with_numbers_on_the_right() => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([""]);
        h.Clipboard = OfficeClips.Of("excel");
        h.View.RunCommand("slides.paste");
        var t = Assert.IsType<TableShape>(Assert.Single(h.Editor.Page!.Shapes)).Table;
        Assert.Equal("1 250", t[2, 2].Text.PlainText.Replace('\u00A0', ' '));
        Assert.Contains("algn=\"r\"", t[2, 2].Text.Paragraphs[0].Props.Xml);
        Assert.DoesNotContain("algn=\"r\"", t[2, 1].Text.Paragraphs[0].Props.Xml);
        Assert.Contains("algn=\"ctr\"", t[0, 0].Text.Paragraphs[0].Props.Xml);
        Assert.True(t[0, 0].Text.Paragraphs[0].PropsAt(0).Values.Bold);
    });

    [Theory, InlineData("HTML Format"), InlineData("Rich Text Format")]
    public void Text_of_Word_on_a_slide(string format) => SlidesHarness.Run(() =>
    {
        using var h = SlidesHarness.Of([""]);
        h.Clipboard = OfficeClips.Of("word", format, "Rich Text Format", "UnicodeText");
        h.View.RunCommand("slides.paste");
        AutoShape Text() => Assert.Single(h.Editor.Page!.Shapes.OfType<AutoShape>());
        PictureShape Picture() => Assert.Single(h.Editor.Page!.Shapes.OfType<PictureShape>());
        var p = Text().Text!.Paragraphs;
        Assert.Equal("Plan na wiosnę", p[0].Text);
        Assert.True(p[0].PropsAt(0).Values.Bold);
        Assert.Equal((null, true), (p[1].PropsAt(0).Values.Bold, p[1].PropsAt(p[1].Text.IndexOf("sobotę", StringComparison.Ordinal)).Values.Bold));
        Assert.Contains("C00000", p[1].PropsAt(p[1].Text.IndexOf("dostawa", StringComparison.Ordinal)).Xml);
        Assert.All(p.Skip(2).Take(3), static x => Assert.Contains("buChar", x.Props.Xml));
        // the picture does not hide the text
        h.Settle();
        ShapeBox a = h.Editor.BoxOnPage(Text().Id), b = h.Editor.BoxOnPage(Picture().Id);
        Assert.True(a.Y + a.Height <= b.Y || a.X + a.Width <= b.X, $"text {a}, picture {b}");
        Assert.InRange(b.Y + b.Height, 0, h.Document.SlideSize.Height);
        // another way to paste takes all of the first away
        h.View.RunCommand("slides.paste.keep");
        Assert.Equal((2, 1), (h.Editor.Page!.Shapes.OfType<AutoShape>().Count(), h.Editor.Page.Shapes.OfType<PictureShape>().Count() - 1));
        h.Editor.Undo();
        Text();
        Picture();
        h.Editor.Undo();
        Assert.Empty(h.Editor.Page!.Shapes);
        Assert.Empty(h.Notices);
    });

    [Theory, InlineData("HTML Format"), InlineData("Rich Text Format")]
    public void Text_and_cells_on_a_page(string format) => PagesView.Run(() =>
    {
        using var h = PagesView.Of([""]);
        h.Clipboard = OfficeClips.Of("word", format, "Rich Text Format", "UnicodeText");
        h.Key(Key.V, ModifierKeys.Control);
        h.Settle();
        Assert.Equal(["Plan na wiosnę", "zamówić tulipany"], new[] { h.Text(0), h.Text(2) });
        Assert.Single(h.Document.Body.Blocks.OfType<BetterNotepad.Word.Model.Table>());
        Assert.Empty(h.Notices);

        using var cells = PagesView.Of([""]);
        cells.Clipboard = OfficeClips.Of("excel", format, "Rich Text Format", "UnicodeText");
        cells.Key(Key.V, ModifierKeys.Control);
        cells.Settle();
        Assert.Single(cells.Document.Body.Blocks.OfType<BetterNotepad.Word.Model.Table>());
    });

    /// <summary>All formats of cells say the same, whichever a program reads.</summary>
    [Fact]
    public void Numbers_of_Excel_stand_on_the_right_in_every_format()
    {
        foreach (var c in new[] { HtmlClip.Read((string)OfficeClips.Of("excel").GetData(System.Windows.DataFormats.Html)!), RtfClip.Read((string)OfficeClips.Of("excel").GetData(System.Windows.DataFormats.Rtf)!) })
        {
            var t = Assert.Single(c.Blocks.OfType<ClipTable>());
            Assert.Equal([null, null, ClipAlign.Right], new[] { 0, 1, 2 }.Select(i => i == 0 ? null : ((ClipParagraph)t.Rows[2].Cells[i].Blocks[0]).Align is ClipAlign.Left ? null : ((ClipParagraph)t.Rows[2].Cells[i].Blocks[0]).Align));
        }
    }

    /// <summary>
    /// Round trips: what came from Word and Excel is copied here again. BN_CLIPS_OUT = a folder: our HTML and RTF are written there as files,
    /// for the real programs to open (tools/OfficeCorpus/read-back.ps1).
    /// </summary>
    [Fact]
    public void What_was_pasted_can_be_copied_on()
    {
        GridHarness.OnUi(() =>
        {
            using var h = new GridView();
            h.Clipboard = OfficeClips.Of("excel");
            h.Select("A1").Key(Key.V, ctrl: true).Select("A1:E7").Key(Key.C, ctrl: true);
            var html = Keep("sheet", h.Clipboard!);
            var back = HtmlClip.Read(html);
            Assert.Equal("Sprzedaż w kwiaciarni", string.Concat(((ClipParagraph)Assert.Single(back.Blocks.OfType<ClipTable>()).Rows[0].Cells[0].Blocks[0]).Runs.Select(static r => r.Text)));
        });
        PagesView.Run(() =>
        {
            using var h = PagesView.Of([""]);
            h.Clipboard = OfficeClips.Of("word");
            h.Key(Key.V, ModifierKeys.Control);
            h.Settle();
            h.Key(Key.A, ModifierKeys.Control);
            h.Key(Key.C, ModifierKeys.Control);
            Assert.Contains("nowa dostawa", Keep("text", h.Clipboard!));
        });
        SlidesHarness.Run(() =>
        {
            using var h = SlidesHarness.Of([""]);
            h.Clipboard = OfficeClips.Of("word");
            h.View.RunCommand("slides.paste");
            h.View.WriteIn(h.Editor.Page!.Shapes.OfType<AutoShape>().Single().Id);
            h.View.RunCommand("slides.select.all");
            h.View.RunCommand("slides.copy");
            Assert.Contains("nowa dostawa", Keep("slide-text", h.Clipboard!));
            h.View.SelectShapes([]);
            h.Clipboard = OfficeClips.Of("excel");
            h.View.RunCommand("slides.paste");
            h.View.SelectShapes([h.Editor.Page!.Shapes.OfType<TableShape>().Single().Id]);
            h.View.RunCommand("slides.copy");
            Assert.Contains("Tulipany", Keep("slide-table", h.Clipboard!));
        });

        static string Keep(string name, System.Windows.IDataObject data)
        {
            var html = data.GetData(System.Windows.DataFormats.Html) switch { string t => t, MemoryStream m => System.Text.Encoding.UTF8.GetString(m.ToArray()), _ => "" };
            if (Environment.GetEnvironmentVariable("BN_CLIPS_OUT") is not { Length: > 0 } folder) return html;
            Directory.CreateDirectory(folder);
            // the header is only for the clipboard
            File.WriteAllText(Path.Combine(folder, name + ".htm"), html[html.IndexOf('<', StringComparison.Ordinal)..], new System.Text.UTF8Encoding(false));
            // what text boxes of sheets give beside it
            File.WriteAllText(Path.Combine(folder, name + ".rtf"), ClipWriter.Rtf(HtmlClip.Read(html)), System.Text.Encoding.ASCII);
            File.WriteAllText(Path.Combine(folder, name + ".formats"), string.Join("\n", data.GetFormats(false)));
            return html;
        }
    }

    /// <summary>As Word writes them: fields of a form, text shown in capitals, a letter of a Western font in a Polish document.</summary>
    [Theory]
    [InlineData("<p>Numer: <w:Sdt Text=\"t\" ID=\"-20\">ZL-2026</w:Sdt>, forma: <w:Sdt DropDown=\"t\"><w:ListItem ListValue=\"1\" DataValue=\"gotówka\"></w:ListItem>przelew</w:Sdt></p>", "Numer: ZL-2026, forma: przelew")]
    [InlineData("<w:Sdt SdtDocPart=\"t\"><p>raz</p><p>dwa</p></w:Sdt><p>trzy</p>", "raz|dwa|trzy")]
    [InlineData("<p>a <span style='text-transform:uppercase'>zażółć <b>gęślą</b></span> b</p>", "a ZAŻÓŁĆ GĘŚLĄ b")]
    [InlineData("<p>a<w:data>08D0C9EA</w:data></p>", "a")]
    [InlineData(@"{\rtf1\ansi\ansicpg1250{\fonttbl{\f0\fcharset238 Calibri;}{\f1\fcharset0 Arial;}}\f0 pow. 5 {\f1 m\'b2} \'b3\'b9ka {\caps za\'bf\'f3\'b3\'e6} koniec\par}", "pow. 5 m² łąka ZAŻÓŁĆ koniec")]
    public void Small_things_that_were_lost(string source, string expected)
    {
        var c = source.StartsWith('{') ? RtfClip.Read(source) : HtmlClip.Read(source);
        Assert.Equal(expected, string.Join('|', c.Blocks.OfType<ClipParagraph>().Select(static p => string.Concat(p.Runs.Select(static r => r.Text)))));
    }
}
