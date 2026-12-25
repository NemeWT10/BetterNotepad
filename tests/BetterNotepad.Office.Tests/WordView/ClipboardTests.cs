using System.Windows;
using System.Windows.Input;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.View;
using BetterNotepad.Word.Wpf.View.Clipboard;

namespace BetterNotepad.Office.Tests.WordViews;

/// <summary>Reading what other programs put on the clipboard, and what this one gives them.</summary>
public class ClipboardTests
{
    private static string Shape(ClipContent c) => string.Join(" | ", c.Blocks.Select(Shape));

    private static string Shape(ClipBlock b) => b switch
    {
        ClipParagraph p => (p.Heading > 0 ? "h" + p.Heading + " " : "") + (p.List == ClipList.None ? "" : p.List.ToString()[0] + p.Level.ToString() + (p.NumberFormat is { } f ? ":" + f : "") + " ")
            + string.Concat(p.Runs.Select(r => r.Picture is not null ? "[picture]" : (r.Look.Bold ? "*" : "") + (r.Look.Italic ? "/" : "") + (r.Look.Link is { } l ? "<" + l + ">" : "") + r.Text.Replace("\n", "⏎"))),
        ClipTable t => "table(" + string.Join(" ; ", t.Rows.Select(r => string.Join(" , ", r.Cells.Select(c => (c.Merged ? "^" : "") + (c.Span > 1 ? c.Span + "x" : "") + string.Join('+', c.Blocks.Select(Shape)))))) + ")",
        _ => "?",
    };

    [Theory]
    [InlineData("<p>Raz  dwa\n trzy</p><p>Cztery</p>", "Raz dwa trzy | Cztery")]
    [InlineData("<h2>Tytuł</h2><p>Ala <b>ma <i>kota</i></b> i <strong style='font-weight:normal'>psa</strong></p>", "h2 Tytuł | Ala *ma */kota i psa")]
    [InlineData("tekst <a href=\"https://example.com/a?b=1&amp;c=2\">link</a>, <a href=\"javascript:alert(1)\">zły</a>", "tekst <https://example.com/a?b=1&c=2>link, zły")]
    [InlineData("<ul><li>a<ul><li>b</li></ul></li><li>c<p>ciąg dalszy</p></li></ul><ol type=\"a\"><li>x<li>y</ol>", "B0 a | B1 b | B0 c | ciąg dalszy | N0:lowerLetter x | N0:lowerLetter y")]
    [InlineData("<p>jeden<br>dwa<br></p><p>&nbsp;</p><p>trzy</p>", "jeden⏎dwa |  | trzy")]
    [InlineData("<pre>a\n  b</pre>", "a⏎  b")]
    [InlineData("<div>raz</div><div>dwa <span style=\"display:none\">x</span></div><script>var a='<p>';</script><style>p{color:red}</style>", "raz | dwa")]
    [InlineData("<table><tr><th>A</th><th>B</th></tr><tr><td rowspan=2>1</td><td>2</td></tr><tr><td>3</td></tr></table>", "table(*A , *B ; 1 , 2 ; ^ , 3)")]
    [InlineData("<table><tr><td colspan=2>ab<td>c<tr><td>d<td>e<td><table><tr><td>w</table></table>po", "table(2xab , c ; d , e , table(w)) | po")]
    [InlineData("a < b i c > d", "a < b i c > d")]
    [InlineData("<p>niezamknięty <b>gruby<p>drugi", "niezamknięty *gruby | drugi")]
    [InlineData("<html><head><title>T</title></head><body><!--StartFragment--><span>środek</span><!--EndFragment--> poza</body></html>", "środek")]
    public void Html(string html, string expected) => Assert.Equal(expected, Shape(HtmlClip.Read(html)));

    [Fact]
    public void Html_of_Word_with_its_lists()
    {
        const string word = """
            Version:1.0
            StartHTML:0000000100
            <html xmlns:o="urn:schemas-microsoft-com:office:office"><head><style><!--
            p.MsoNormal, li.MsoNormal {margin:0cm; margin-bottom:8.0pt; line-height:107%; font-size:11.0pt; font-family:"Calibri",sans-serif;}
            --></style></head><body lang=PL><!--StartFragment-->
            <p class=MsoNormal><b>Lista</b><o:p></o:p></p>
            <p class=MsoListParagraphCxSpFirst style='text-indent:-18.0pt;mso-list:l0 level1 lfo1'><![if !supportLists]><span style='mso-list:Ignore'>1.<span style='font:7.0pt "Times New Roman"'>&nbsp;&nbsp; </span></span><![endif]>pierwszy<o:p></o:p></p>
            <p class=MsoListParagraphCxSpLast style='margin-left:72.0pt;text-indent:-18.0pt;mso-list:l0 level2 lfo1'><![if !supportLists]><span style='font-family:Symbol;mso-list:Ignore'>·<span>&nbsp;</span></span><![endif]>pod <i>nim</i></p>
            <!--EndFragment--></body></html>
            """;
        var c = HtmlClip.Read(word);
        Assert.Equal("*Lista | N0:decimal pierwszy | B1:disc pod /nim", Shape(c));
        Assert.Equal(11, ((ClipParagraph)c.Blocks[0]).Runs[0].Look.Size);
        Assert.Equal(8, ((ClipParagraph)c.Blocks[0]).After);
        Assert.False(c.Inline);
    }

    [Fact]
    public void Html_of_Excel_and_Google_Docs()
    {
        const string excel = "<html><head><style>.xl65 {font-weight:700; background:yellow; text-align:center;} td {color:black; font-size:11.0pt;}</style></head><body><table border=0><!--StartFragment--><col width=64><col width=90><tr height=20><td class=xl65 width=64>Nazwa</td><td align=right>12,5</td></tr><!--EndFragment--></table></body></html>";
        var c = HtmlClip.Read(excel);
        Assert.Equal("table(*Nazwa , 12,5)", Shape(c));
        var t = (ClipTable)c.Blocks[0];
        Assert.Equal([48, 67.5], t.Widths);
        Assert.Equal(0xFFFFFF00u, t.Rows[0].Cells[0].Fill!.Value.Value);
        Assert.Equal(ClipAlign.Center, ((ClipParagraph)t.Rows[0].Cells[0].Blocks[0]).Align);

        const string google = "<meta charset='utf-8'><b style=\"font-weight:normal;\" id=\"docs-internal-guid-1\"><p dir=\"ltr\" style=\"line-height:1.38;margin-top:0pt;margin-bottom:0pt;\"><span style=\"font-size:14pt;font-family:Arial,sans-serif;color:#ff0000;font-weight:700;text-decoration:underline;\">Czerwony</span></p><ul style=\"margin-top:0\"><li dir=\"ltr\" style=\"list-style-type:disc\" aria-level=\"1\"><p dir=\"ltr\"><span style=\"font-weight:400\">punkt</span></p></li></ul></b>";
        c = HtmlClip.Read(google);
        Assert.Equal("*Czerwony | B0:disc punkt", Shape(c));
        var look = ((ClipParagraph)c.Blocks[0]).Runs[0].Look;
        Assert.Equal((14.0, "Arial", true), (look.Size, look.Font, look.Underline));
        // a copied piece of a line stays a piece of a line
        Assert.True(HtmlClip.Read("<meta charset='utf-8'><b style=\"font-weight:normal;\"><span>kawałek</span></b>").Inline);
    }

    [Fact]
    public void Pictures_come_only_from_the_clipboard_itself()
    {
        var png = Convert.ToBase64String(ObjectTests.Picture(20, 10));
        var c = HtmlClip.Read($"<p>a<img src=\"data:image/png;base64,{png}\" width=40 alt=\"opis\"></p><img src=\"https://example.com/x.png\"><img src=\"file:///C:/Windows/Web/x.jpg\"><img width=1 height=1 src=\"https://example.com/p.gif\">", out var missing);
        Assert.Equal("a[picture]", Shape(c));
        Assert.Equal(2, missing);
        Assert.Equal(30, ((ClipParagraph)c.Blocks[0]).Runs[1].Picture!.Width);
    }

    [Theory]
    [InlineData(@"{\rtf1\ansi\ansicpg1250{\fonttbl{\f0\fcharset238 Arial;}}{\colortbl;\red255\green0\blue0;}\f0\fs24 Za\'bf\'f3\'b3\'e6 {\b gruby} \i kursywa\i0\par drugi\par}", "Zażółć *gruby /kursywa | drugi")]
    [InlineData(@"{\rtf1\ansi\uc1 \u380?\u243? \u8211- ok}", "żó – ok")]
    [InlineData(@"{\rtf1{\field{\*\fldinst{HYPERLINK ""https://example.com""}}{\fldrslt{\ul link}}} dalej\par}", "<https://example.com>link dalej")]
    [InlineData(@"{\rtf1{\stylesheet{\s1 heading 1;}}\pard\s1 Tytu\'b3\par\pard{\listtext\'b7\tab}\ls1\ilvl0 punkt\par{\listtext a)\tab}\ls1\ilvl1 dalej\par}", "h1 Tytuł | B0 punkt | N1:lowerLetter dalej")]
    [InlineData(@"{\rtf1\trowd\cellx1000\cellx3000\pard\intbl a\cell b\cell\row\trowd\cellx1000\cellx3000\pard\intbl c\cell d\cell\row\pard po\par}", "table(a , b ; c , d) | po")]
    [InlineData(@"{\rtf1{\*\generator X;}{\info{\title T}}{\header h}tekst\~x\{y\}\par}", "tekst\u00A0x{y}")]
    public void Rtf(string rtf, string expected) => Assert.Equal(expected.Replace("Tytuł", rtf.Contains("1250") ? "Tytuł" : "Tytu³"), Shape(RtfClip.Read(rtf)));

    [Fact]
    public void Rtf_pictures_and_measures()
    {
        var hex = Convert.ToHexString(ObjectTests.Picture(20, 10));
        var c = RtfClip.Read(@"{\rtf1\pard\qc\li720\sb120\sl360\slmult1 x{\*\shppict{\pict\pngblip\picwgoal600\pichgoal300 " + hex + @"}}{\nonshppict{\pict\wmetafile8 0102}}\par}");
        Assert.Equal("x[picture]", Shape(c));
        var p = (ClipParagraph)c.Blocks[0];
        Assert.Equal((ClipAlign.Center, 36.0, 6.0, 1.5), (p.Align, p.Left, p.Before, p.Line));
        Assert.Equal((30.0, 15.0), (p.Runs[1].Picture!.Width, p.Runs[1].Picture!.Height));
    }

    /// <summary>What is copied goes out as RTF and HTML and comes back the same: lists, links, tables with joined cells and tables inside of cells.</summary>
    [Theory]
    [InlineData("<p>raz <b>dwa</b> <i>trzy</i> zażółć {\\}</p><p><a href='https://example.com/a?b=1'>link</a> dalej</p>")]
    [InlineData("<table border=1><tr><td>a</td><td><b>b</b></td></tr><tr><td>c</td><td>d<p>e</p></td></tr></table><p>po</p>")]
    [InlineData("<table border=1><tr><td colspan=2>szeroka</td><td>x</td></tr><tr><td rowspan=2>wysoka</td><td>b</td><td>c</td></tr><tr><td>d</td><td>e</td></tr></table>")]
    public void What_is_written_reads_the_same(string html)
    {
        var c = HtmlClip.Read(html);
        var expected = Shape(c);
        Assert.Equal(expected, Shape(RtfClip.Read(ClipWriter.Rtf(c))));
        Assert.Equal(expected, Shape(HtmlClip.Read(ClipWriter.Html(c))));
    }

    [Fact]
    public void Rtf_costs_little()
    {
        // as much text as is offered at all
        var html = string.Concat(Enumerable.Repeat("<p><span style='font-size:11pt'>Źródłem rozbieżności <b>okazała się</b> różnica między jednostkami.</span></p>", 2700));
        _ = ClipWriter.Rtf(HtmlClip.Read(html));
        var time = System.Diagnostics.Stopwatch.StartNew();
        _ = ClipWriter.Rtf(HtmlClip.Read(html));
        Assert.True(time.ElapsedMilliseconds < 400, $"{html.Length} characters: {time.ElapsedMilliseconds} ms");
    }

    [Fact]
    public void Rtf_of_a_table_has_its_columns_colors_and_joined_cells()
    {
        var c = HtmlClip.Read("<table border=1><tr><td width=64 rowspan=2 bgcolor=#ff0000>a</td><td width=128>b</td></tr><tr><td>c</td></tr></table>");
        var rtf = ClipWriter.Rtf(c);
        Assert.Contains(@"\red255\green0\blue0;", rtf);
        Assert.Contains(@"\clvmgf", rtf);
        Assert.Contains(@"\clvmrg", rtf);
        Assert.Contains(@"\cellx960", rtf);
        Assert.Contains(@"\cellx2880", rtf);
        Assert.Equal(4, rtf.Split(@"\cell" + "\r\n").Length - 1);
        Assert.Equal(2, rtf.Split(@"\row" + "\r\n").Length - 1);
        var t = (ClipTable)RtfClip.Read(rtf).Blocks[0];
        Assert.Equal([48, 96], t.Widths);
        Assert.Equal(0xFFFF0000u, t.Rows[0].Cells[0].Fill!.Value.Value);
        Assert.True(t.Rows[1].Cells[0].Merged);
        // a table in a cell stays one for programs that know them, its text stays for the others
        var inner = ClipWriter.Rtf(HtmlClip.Read("<table><tr><td>x<table><tr><td>y</td></tr></table></td></tr></table>"));
        Assert.Contains(@"\itap2", inner);
        Assert.Contains("y", Shape(RtfClip.Read(inner)));
    }

    [Theory]
    [InlineData("<p>a")]
    [InlineData("<table><td><p></table></table></td>")]
    [InlineData("</p></div><ul></li></ul><li><li>")]
    [InlineData("<a href='")]
    [InlineData("<!-- x")]
    [InlineData("<td>sam</td><tr>")]
    public void Broken_html_is_read_as_far_as_it_goes(string html) => _ = HtmlClip.Read(html);

    [Fact]
    public void Broken_input_never_throws()
    {
        var random = new Random(7);
        string[] html = ["<p>", "</p>", "<table>", "</table>", "<tr>", "<td rowspan=3>", "</td>", "<li>", "<ul>", "</ul>", "tekst", "<b>", "</b>", "&amp;", "<img src=x>", "<h1>", "</h1>", "<!--", "-->", "<", ">", "\"", "<br>", "<style>p{", "}</style>", "<span style='mso-list:Ignore'>1.</span>", "<p style='mso-list:l0 level1 lfo1'>"];
        string[] rtf = ["{", "}", "\\par", "\\b", "\\cell", "\\row", "\\trowd", "\\cellx100", "\\intbl", " x", "\\u100?", "\\'b3", "\\pict", "\\*", "\\field", "\\fldinst", "\\ls1", "\\listtext", "\\", "\\bin9999", "12ab"];
        for (var i = 0; i < 3000; i++)
        {
            _ = HtmlClip.Read(string.Concat(Enumerable.Range(0, 24).Select(_ => html[random.Next(html.Length)])));
            _ = RtfClip.Read("{\\rtf1" + string.Concat(Enumerable.Range(0, 24).Select(_ => rtf[random.Next(rtf.Length)])));
        }
    }

    private static DataObject Data(string format, object value)
    {
        var d = new DataObject();
        d.SetData(format, value);
        return d;
    }

    [Fact]
    public void Pasting_html_gives_real_lists_links_and_tables() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["przed", "", "po"]);
        h.Editor.Select(ViewHarness.At(1, 0));
        h.Clipboard = Data(DataFormats.Html, "<h1>Nagłówek</h1><ol><li>a</li><li>b</li></ol><p>x <a href='https://example.com'>y</a></p><table border=1><tr><td>1<td>2</table>");
        h.Key(Key.V, ModifierKeys.Control);
        var blocks = h.Document.Body.Blocks;
        Assert.Contains(blocks, b => b is Paragraph { Text: "Nagłówek" } p && h.Document.Styles.Get(p.Props.Style)?.Name == "heading 1");
        var item = blocks.OfType<Paragraph>().Single(p => p.Text == "b");
        Assert.Equal("decimal", h.Document.Styles.Resolve(item.Props).List?.Format);
        Assert.Single(blocks.OfType<Table>());
        Assert.Equal("przed", h.Text(0));
        // one step back, and the choice of another look right after pasting
        h.View.PasteOther(PasteLook.TextOnly);
        Assert.Empty(h.Document.Body.Blocks.OfType<Table>());
        h.Editor.Undo();
        Assert.False(h.Editor.IsModified);
    });

    [Fact]
    public void A_piece_of_a_line_goes_into_the_line() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["Ala  kota"]);
        h.Editor.Select(ViewHarness.At(0, 4));
        h.Clipboard = Data(DataFormats.Html, "<html><body><!--StartFragment--><span><b>ma</b></span><!--EndFragment--></body></html>");
        h.Key(Key.V, ModifierKeys.Control);
        Assert.Equal("Ala ma kota", h.Text(0));
        Assert.Single(h.Document.Body.Blocks);
        h.Clipboard = Data(DataFormats.Rtf, @"{\rtf1 {\i dwa} }");
        h.Key(Key.V, ModifierKeys.Control);
        Assert.StartsWith("Ala madwa", h.Text(0));
    });

    [Fact]
    public void Copy_gives_every_format_and_comes_back() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["<w:p><w:r><w:t xml:space=\"preserve\">Ala </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>ma</w:t></w:r></w:p>", "drugi", "koniec"]);
        h.Editor.Select(new DocRange(ViewHarness.At(0, 0), ViewHarness.At(1, 5)));
        h.Key(Key.C, ModifierKeys.Control);
        var d = h.Clipboard!;
        Assert.Equal("Ala ma\r\ndrugi".Select(c => (int)c), ((string)d.GetData(DataFormats.UnicodeText)).Select(c => (int)c));
        var html = (string)d.GetData(DataFormats.Html);
        int N(string key) => int.Parse(html.AsSpan(html.IndexOf(key, StringComparison.Ordinal) + key.Length + 1, 10));
        var bytes = System.Text.Encoding.UTF8.GetBytes(html);
        Assert.Contains("<b>ma</b>", System.Text.Encoding.UTF8.GetString(bytes[N("StartFragment")..N("EndFragment")]).Replace("strong", "b"));
        Assert.StartsWith("<html>", System.Text.Encoding.UTF8.GetString(bytes[N("StartHTML")..]));
        h.Editor.Select(ViewHarness.At(2, 6));
        h.Key(Key.V, ModifierKeys.Control);
        Assert.Equal("koniecAla ma", h.Text(2));
        Assert.Equal("drugi", h.Text(3));
        h.Editor.Select(ViewHarness.At(0, 0));
        h.Key(Key.V, ModifierKeys.Control | ModifierKeys.Shift);
        Assert.Equal("Ala ma", h.Text(0));
        Assert.Equal("drugiAla ma", h.Text(1));
    });

    [Fact]
    public void A_copied_equation_comes_back_as_one() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["wzór ", "drugi "]);
        h.Editor.Select(ViewHarness.At(0, 5));
        h.View.RunCommand("word.equation.insert", 1);
        h.Editor.Select(new DocRange(ViewHarness.At(0, 5), ViewHarness.At(0, 6)));
        h.Key(Key.C, ModifierKeys.Control);
        Assert.Contains("msEquation", (string)h.Clipboard!.GetData(DataFormats.Html));
        h.Editor.Select(ViewHarness.At(1, 6));
        h.Key(Key.V, ModifierKeys.Control);
        Assert.Equal("drugi \uFFFC", h.Text(1));
        // copied inside of the equation editor, pasted into text
        var d = new DataObject();
        h.View.EditEquation(ViewHarness.At(0, 5));
        h.View.MathBox!.Editor.SelectAll();
        h.View.MathBox.Clipboard.Write(h.View.MathBox.Omml, "x");
        h.Key(Key.Escape);
        Assert.False(h.Clipboard!.GetDataPresent("BetterNotepad.Word.Fragment"));
        h.Editor.Select(ViewHarness.At(1, 0));
        h.Key(Key.V, ModifierKeys.Control);
        Assert.Equal("\uFFFCdrugi \uFFFC", h.Text(1));
    });

    [Fact]
    public void Dragged_text_moves_or_is_copied() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["raz dwa trzy", "cel"]);
        var d = Data(DataFormats.UnicodeText, "wrzucone ");
        h.View.DropAt(d, h.PointOf(ViewHarness.At(1, 0)), false);
        Assert.Equal("wrzucone cel", h.Text(1));
        h.Settle();
        h.Editor.Select(new DocRange(ViewHarness.At(0, 4), ViewHarness.At(0, 8)));
        h.DragMouse(h.PointOf(ViewHarness.At(0, 6)), h.PointOf(ViewHarness.At(1, 9)));
        Assert.Equal(["raz trzy", "wrzucone dwa cel"], [h.Text(0), h.Text(1)]);
        Assert.Equal((9, 13), (h.Editor.Selection.Start.Offset, h.Editor.Selection.End.Offset));
    });

    [Fact]
    public void Every_command_of_the_ribbon_is_connected() => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of(["x"]);
        Assert.Empty(h.View.Connected.Missing(Wpf.Ribbon.WordRibbon.Definition));
        // asking for a state never fails, whatever is selected
        void Ask()
        {
            foreach (var c in Wpf.Ribbon.WordRibbon.Definition.Commands())
            {
                _ = h.View.Commands.State(c.Id);
                _ = h.View.Commands.Choices(c.Id);
            }
        }
        Ask();
        h.View.RunCommand("word.table.insert", new Wpf.Ribbon.TableSize(2, 2));
        Ask();
        h.View.InsertPictures([(ObjectTests.Picture(40, 30), "")]);
        Ask();
        h.View.RunCommand("word.header.edit");
        Ask();
    });

    /// <summary>One case for each place, so that none of them takes long.</summary>
    [Theory]
    [InlineData("text")]
    [InlineData("selection")]
    [InlineData("table")]
    [InlineData("picture")]
    [InlineData("header")]
    [InlineData("locked")]
    public void Commands_run_on_text_tables_and_pictures_without_failing(string place) => ViewHarness.Run(() =>
    {
        using var h = ViewHarness.Of([ObjectTests.Lorem, "drugi akapit", "trzeci", "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p/></w:tc><w:tc><w:tcPr/><w:p/></w:tc></w:tr><w:tr><w:tc><w:tcPr/><w:p/></w:tc><w:tc><w:tcPr/><w:p/></w:tc></w:tr></w:tbl>", "koniec"]);
        h.Clipboard = Data(DataFormats.UnicodeText, "schowek");
        var start = h.Document;
        foreach (var c in Wpf.Ribbon.WordRibbon.Definition.Commands())
        {
            while (h.Editor.Undo()) { }
            h.View.Options = new WordViewOptions { ReadOnly = place == "locked" };
            h.View.LeaveHeader();
            h.Editor.Select(ViewHarness.At(1, 3));
            switch (place)
            {
                case "selection": h.Editor.Select(new DocRange(ViewHarness.At(0, 3), ViewHarness.At(2, 2))); break;
                case "table": h.Editor.Select(h.Document.FirstIn(StoryId.Body, BlockPath.Of(3).CellOf(1, 1))); break;
                case "picture": h.View.InsertPictures([(ObjectTests.Picture(80, 60), "")]); break;
                case "header": h.View.OpenHeader(0, false); break;
            }
            object? value = c.Value switch
            {
                "double" => 12.0, "bool" => true, "TableSize" => new Wpf.Ribbon.TableSize(2, 3), "RibbonColor" => new Wpf.Ribbon.RibbonColor(new global::BetterNotepad.Office.Drawing.Rgba(0xFF336699), "accent1", 0.4), "choice" => h.View.Commands.Choices(c.Id).FirstOrDefault()?.Value, "string" => Values(c.Id), _ => null,
            };
            try
            {
                h.View.RunCommand(c.Id, value);
                if (h.View.LastForm is { } form)
                {
                    var values = form.Fields.Where(f => f.Key.Length > 0).ToDictionary(f => f.Key, f => (object)(f switch { Wpf.Controls.FormText t => t.Value.Length > 0 ? t.Value : "Abc", Wpf.Controls.FormNumber n => n.Value, Wpf.Controls.FormCheck k => k.Value, Wpf.Controls.FormChoice o => o.Value, _ => "" }));
                    if (form.Check?.Invoke(values) is null) form.Done(values);
                }
                ViewHarness.Pump();
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"{c.Id} with {value} at {place}: {ex.Message}", ex);
            }
            if (place == "locked") Assert.False(h.Editor.IsModified, c.Id);
        }
    });

    /// <summary>The first value the ribbon gives a command.</summary>
    private static object? Values(string id)
    {
        foreach (var e in Entries())
            if ((e.Command ?? e.Id) == id && e.Value is not null) return e.Value;
        return id switch { "word.font" => "Arial", "word.symbol.insert" => "→", _ => "left" };

        static IEnumerable<Wpf.Ribbon.RibbonEntry> Entries() => Wpf.Ribbon.WordRibbon.Definition.Tabs.SelectMany(t => Wpf.Ribbon.WordRibbon.Definition.Items(t)).Where(i => i.Popup is not null).SelectMany(i => In(i.Popup!));

        static IEnumerable<Wpf.Ribbon.RibbonEntry> In(Wpf.Ribbon.RibbonPopup p) => p.Parts.SelectMany(x => x switch { Wpf.Ribbon.EntriesPart e => e.Entries, Wpf.Ribbon.CellsPart c => c.Entries, _ => [] }).SelectMany(e => e.Popup is { } sub ? In(sub) : [e]);
    }
}
