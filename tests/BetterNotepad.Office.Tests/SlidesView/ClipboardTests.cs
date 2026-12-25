using System.Text;
using System.Windows;
using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View.Clipboard;

namespace BetterNotepad.Office.Tests.SlidesViews;

/// <summary>What comes from other programs becomes text and tables of a slide, and what goes out.</summary>
public sealed class ClipboardTests
{
    [Fact]
    public void Text_from_a_document_loses_fonts_but_keeps_what_means_something()
    {
        var c = HtmlClip.Read("<p style='font-family:Calibri;font-size:11pt;color:#000000'>Zwykły <b>gruby</b> <span style='color:#C00000'>czerwony</span></p><ul><li>raz</li><li>dwa</li></ul><p>Zob. <a href='https://example.com/a'>stronę</a></p>");
        var (p, links) = ClipSlides.TextOf(c, keep: false);
        Assert.Equal(["Zwykły gruby czerwony", "raz", "dwa", "Zob. stronę"], p.Select(static x => x.Text));
        Assert.Null(p[0].PropsAt(0).Values.Size);
        Assert.Null(p[0].PropsAt(0).Values.Fill);
        Assert.True(p[0].PropsAt(8).Values.Bold);
        Assert.NotNull(p[0].PropsAt(16).Values.Fill);
        Assert.IsType<CharBullet>(p[1].Props.Values.Bullet);
        Assert.Equal([new ClipLink(3, 5, 11, "https://example.com/a")], links);
        // with the look of the source
        var kept = ClipSlides.TextOf(c, keep: true).Paragraphs[0].PropsAt(0).Values;
        Assert.Equal((11.0, "Calibri"), (kept.Size, kept.Latin));
    }

    [Fact]
    public void Code_keeps_its_spaces_font_and_colors()
    {
        var c = HtmlClip.Read("<div style='font-family:Consolas, monospace;font-size:14px;white-space:pre'><div><span style='color:#0000ff'>if</span><span style='color:#000000'> (x == \"a\")</span></div><div><span style='color:#000000'>    return;</span></div></div>");
        var p = ClipSlides.TextOf(c, keep: false).Paragraphs;
        Assert.Equal(["if (x == \"a\")", "    return;"], p.Select(static x => x.Text));
        Assert.Equal("Consolas", p[0].PropsAt(0).Values.Latin);
        Assert.NotNull(p[0].PropsAt(0).Values.Fill);
        Assert.NotNull(p[1].PropsAt(5).Values.Fill);
    }

    [Fact]
    public void Cells_become_a_table_with_the_numbers_as_shown()
    {
        var c = HtmlClip.Read("<table><tr><td><b>Miasto</b></td><td><b>Kwota</b></td></tr><tr><td>Łódź</td><td align=right>1 234,50 zł</td></tr><tr><td colspan=2 style='background:#FFFF00'>007</td></tr></table>");
        var t = ClipSlides.TableOf(ClipSlides.OnlyTable(c)!);
        Assert.True(t.HeaderRow);
        Assert.Equal("1 234,50 zł", t.Rows[1][1]!.Text.Replace('\u00A0', ' '));
        Assert.Equal(TextAlign.Right, t.Rows[1][1]!.Align);
        Assert.Equal((2, "007"), (t.Rows[2][0]!.ColumnSpan, t.Rows[2][0]!.Text));
        Assert.Null(t.Rows[2][1]);
        Assert.NotNull(t.Rows[2][0]!.Fill);
        // the same as plain text
        Assert.Equal(2, ClipSlides.TableOf("a\tb\r\nc\td\r\n")!.Rows.Count);
        Assert.Null(ClipSlides.TableOf("tylko tekst"));
        // text beside the table: not only a table
        Assert.Null(ClipSlides.OnlyTable(HtmlClip.Read("<p>Tekst</p><table><tr><td>1</td></tr></table>")));
    }

    [Fact]
    public void Text_goes_out_as_HTML_that_comes_back_the_same()
    {
        var (package, p) = Deck.Of(Deck.Shape(2, 0, 0, 300, 100, text: "Zażółć &lt;gęślą&gt; &amp; \"jaźń\""));
        using var _ = package;
        var e = new PresentationEditor(p, package);
        var text = new TextRef(p.Slides[0].Part, 2);
        var sb = new StringBuilder();
        SlideHtml.Write(sb, e.TextOf(text)!.Paragraphs, e.StylesOf(text));
        var bytes = SlideHtml.ForClipboard(sb.ToString());
        var whole = Encoding.UTF8.GetString(bytes);
        // the header says where the parts lie, counted in bytes
        int from = int.Parse(whole[(whole.IndexOf("StartFragment:", StringComparison.Ordinal) + 14)..][..10]), to = int.Parse(whole[(whole.IndexOf("EndFragment:", StringComparison.Ordinal) + 12)..][..10]);
        Assert.Equal(sb.ToString(), Encoding.UTF8.GetString(bytes[from..to]));
        Assert.Equal(e.TextOf(text)!.PlainText, ClipSlides.TextOf(HtmlClip.Read(whole), false).Paragraphs[0].Text);
    }
}
