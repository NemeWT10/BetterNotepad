using System.Reflection;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;

namespace BetterNotepad.Office.Tests.OpenDocument;

/// <summary>Texts in the form LibreOffice writes them (Libre\*.fodt, contents invented) as the documents we show.</summary>
public class TextReadingTests
{
    internal static byte[] File(string name)
    {
        using var s = Assembly.GetExecutingAssembly().GetManifestResourceStream($"libre/{name}.fodt")!;
        var to = new MemoryStream();
        s.CopyTo(to);
        return to.ToArray();
    }

    internal static IEnumerable<string> Files() => Assembly.GetExecutingAssembly().GetManifestResourceNames().Where(n => n.StartsWith("libre/", StringComparison.Ordinal)).Select(n => n[6..^5]).Order();

    public static TheoryData<string> AllFiles() => [.. Files()];

    private static (OfficePackage Package, WordDocument Document, IReadOnlyList<ForeignLoss> Losses) Read(string name)
    {
        var result = new OpenDocumentConverter().Read(ForeignFormat.Fodt, File(name), new ForeignOptions());
        var package = OfficePackage.Open(result.Bytes);
        return (package, WordReader.Read(package), result.Losses);
    }

    private static List<Paragraph> Paragraphs(WordDocument d) => [.. d.Body.Blocks.OfType<Paragraph>()];

    private static Paragraph With(WordDocument d, string text) => Paragraphs(d).First(p => p.Text.Contains(text, StringComparison.Ordinal));

    /// <summary>The numbers the paragraphs of the body show, counted from the start.</summary>
    internal static Dictionary<Paragraph, string> Numbers(WordDocument d)
    {
        var counter = new ListCounter(d.Numbering);
        var all = new Dictionary<Paragraph, string>();
        foreach (var p in Paragraphs(d))
            if (d.Styles.Resolve(p.Props) is { NumId: > 0 } f) all[p] = counter.Next(f.NumId, f.NumLevel) ?? "";
        return all;
    }

    [Theory]
    [MemberData(nameof(AllFiles))]
    public void Every_part_can_be_read_and_every_link_leads_somewhere(string name)
    {
        var (package, document, _) = Read(name);
        Assert.NotEmpty(document.Body.Blocks);
        foreach (var part in package.PartNames.Where(p => p.EndsWith(".xml", StringComparison.Ordinal)))
        {
            var xml = System.Xml.Linq.XDocument.Parse(package.ReadText(part));
            foreach (var id in System.Xml.Linq.Extensions.Attributes(xml.Descendants()).Where(a => a.Name.NamespaceName == Namespaces.R)) Assert.NotNull(package.RelById(part, id.Value));
        }
        foreach (var p in new[] { "" }.Concat(package.PartNames)) Assert.All(package.RelsOf(p).Where(r => !r.External), r => Assert.True(package.Exists(r.Target), r.Target));
        // every style and list a paragraph names is there
        var styles = package.ReadXml("word/styles.xml")!.ChildrenNamed("w:style").Select(s => s["w:styleId"]).ToHashSet();
        var nums = package.Exists("word/numbering.xml") ? package.ReadXml("word/numbering.xml")!.ChildrenNamed("w:num").Select(n => n["w:numId"]).ToHashSet() : [];
        foreach (var e in package.ReadXml("word/document.xml")!.Descendants())
        {
            if (e.Name is "w:pStyle" or "w:rStyle") Assert.Contains(e["w:val"], styles);
            if (e.Name == "w:numId" && e["w:val"] != "0") Assert.Contains(e["w:val"], nums);
        }
    }

    [Fact]
    public void Letters_spans_blanks_and_tabs()
    {
        var (_, d, losses) = Read("01-letter");
        Assert.Empty(losses);
        Assert.Contains("Trzy odstępy:   koniec. Myślnik\u00ADmiękki i twardy\u2011łącznik.", Paragraphs(d).Select(p => p.Text));
        var p = With(d, "Proszę o odpowiedź");
        Assert.Equal(ParaAlign.Justify, p.Props.Align);
        Assert.Equal(709, p.Props.IndentFirst);
        Assert.True(p.PropsAt(p.Text.IndexOf("Proszę", StringComparison.Ordinal)).Bold);
        var inner = p.PropsAt(p.Text.IndexOf("marca", StringComparison.Ordinal));
        Assert.True(inner.Italic);
        Assert.Equal("single", inner.Underline);
        // a tab stop 4 cm from an indent of 2 cm
        Assert.Equal(1134 + 2268, With(d, "Nazwa:").Props.Tabs!.Items[0].Position);
        Assert.Equal("Heading", d.Styles.Get(d.Styles.ByName("Title")!.BasedOn)!.Name);
        // 130 % of the 14 points below
        Assert.Equal(36, d.Styles.ByName("heading 1")!.Run.Size);
    }

    [Fact]
    public void Headings_are_numbered_by_their_styles_and_the_contents_is_a_field()
    {
        var (_, d, _) = Read("02-headings-contents");
        var heading = d.Styles.ByName("heading 2")!;
        Assert.Equal(1, heading.Para.OutlineLevel);
        Assert.Equal(1, heading.Para.NumLevel);
        Assert.Equal("%1.%2", d.Numbering.Level(heading.Para.NumId!.Value, 1)!.Text);
        Assert.Equal("%1.", d.Numbering.Level(heading.Para.NumId!.Value, 0)!.Text);
        Assert.Equal(0, With(d, "Dodatek bez numeru").Props.NumId);
        var toc = With(d, "1. Wprowadzenie");
        Assert.Equal("toc 1", d.Styles.Get(toc.Props.Style)!.Name);
        Assert.Contains(toc.Marks, m => m.Mark is { Kind: MarkKind.FieldStart, FieldType: "TOC" });
        Assert.Contains("\\o \"1-9\"", toc.Marks.First(m => m.Mark.Kind == MarkKind.FieldStart).Mark.Value);
        // "#1.2.Harmonogram|outline" leads to the heading
        var link = With(d, "Zobacz harmonogram").Marks.First(m => m.Mark.Kind == MarkKind.LinkStart).Mark.Value!;
        Assert.Contains(Paragraphs(d).First(p => p.Text == "Harmonogram").Marks, m => m.Mark.Kind == MarkKind.BookmarkStart && "#" + m.Mark.Value == link);
    }

    [Fact]
    public void Lists_go_on_start_anew_and_nest()
    {
        var (_, d, _) = Read("03-lists");
        var numbers = Numbers(d);
        string Number(string text) => numbers[With(d, text)];
        Assert.Equal("1.", Number("Zebrać oferty"));
        Assert.Equal("a)", Number("od dostawców krajowych"));
        Assert.Equal("b)", Number("od dostawców zagranicznych"));
        Assert.Equal("ii.", Number("bez rękojmi"));
        Assert.Equal("3.", Number("Wybrać najlepszą"));
        Assert.Equal("4.", Number("Ciąg dalszy numeracji"));
        Assert.Equal("1.", Number("Znowu jeden"));
        Assert.Equal("7.", Number("Od siódemki"));
        Assert.Equal("8.", Number("Osiem"));
        Assert.Equal("6.", Number("Szósty punkt pierwszej listy"));
        Assert.Equal("1.2.", Number("Zamawiający zapłaci"));
        Assert.Equal("2.1.", Number("Rozpoczęcie"));
        Assert.Equal("2)", Number("drugi "));
        // the second paragraph of an item: no number, the indent stays
        var second = With(d, "Drugi akapit tego samego punktu");
        Assert.Null(second.Props.NumId);
        Assert.Equal(720, second.Props.IndentStart);
        // bullets of a font only LibreOffice has
        var bullet = d.Numbering.Level(With(d, "jabłka").Props.NumId!.Value, 0)!;
        Assert.Equal(("•", "Arial"), (bullet.Text, bullet.Run.Fonts!.Ascii));
        // the older way: 0.635 cm before and 0.635 cm for the number
        var old = d.Numbering.Level(Paragraphs(d).First(p => p.Text == "pierwszy").Props.NumId!.Value, 0)!;
        Assert.Equal((720, -360), (old.Para.IndentStart, old.Para.IndentFirst));
    }

    [Fact]
    public void Tables_keep_widths_joined_cells_and_repeated_rows()
    {
        var (_, d, _) = Read("04-tables");
        var tables = d.Body.Blocks.OfType<Table>().ToList();
        Assert.Equal(2, tables.Count);
        Assert.Equal([1701, 3969, 1984, 1984], tables[0].Grid);
        Assert.Equal(46, tables[0].Rows.Length);
        Assert.True(tables[0].Rows[0].Props.Header);
        Assert.True(tables[0].Rows[0].Props.CantSplit);
        Assert.Equal([1, 1, 2], tables[0].Rows[0].Cells.Select(c => c.Props.Span));
        Assert.Equal("DEE6EF", tables[0].Rows[0].Cells[0].Props.Shading!.Fill.Rgb!.Value.Hex);
        Assert.Equal(CellAlign.Center, tables[0].Rows[0].Cells[0].Props.VAlign);
        Assert.Equal(1134, tables[1].Props.Indent);
        Assert.Equal(VerticalMerge.Restart, tables[1].Rows[0].Cells[0].Props.Merge);
        Assert.Equal(VerticalMerge.Continue, tables[1].Rows[1].Cells[0].Props.Merge);
        Assert.Equal(3, tables[1].Rows[1].Cells.Length);
        var nested = Assert.Single(tables[1].Rows[1].Cells[2].Blocks.OfType<Table>());
        Assert.Equal(2, nested.Rows[0].Cells.Length);
        Assert.Equal("double", tables[1].Rows[1].Cells[2].Props.Borders!.Top!.Style);
    }

    [Fact]
    public void Page_styles_become_sections()
    {
        var (_, d, _) = Read("05-page-styles");
        var sections = Paragraphs(d).Where(p => p.Section is not null).Select(p => p.Section!).Append(d.LastSection).ToList();
        // the title page has no header and more room: a section of its own
        Assert.Equal(4, sections.Count);
        Assert.Empty(sections[0].Headers);
        Assert.Equal(1134, sections[0].MarginTop);
        Assert.True(sections[1].MarginTop > 1600);
        sections.RemoveAt(0);
        Assert.True(d.Settings.EvenAndOddHeaders);
        Assert.Equal(16838, sections[1].PageWidth);
        Assert.True(sections[1].Landscape);
        Assert.False(sections[1].TitlePage);
        Assert.Equal(10, sections[2].PageNumberStart);
        string Header(SectionProps s, string type, bool footer = false) => s.Headers.Where(h => h.Type == type && h.Footer == footer).Select(h => string.Concat(d.Get(new StoryId(footer ? StoryKind.Footer : StoryKind.Header, h.RelId))!.Blocks.OfType<Paragraph>().Select(p => p.Text))).FirstOrDefault() ?? "-";
        Assert.Equal("Projekt\t\tstrona prawa", Header(sections[0], "default"));
        Assert.Equal("strona lewa\t\tProjekt", Header(sections[0], "even"));
        Assert.Equal("Arkusz poziomy", Header(sections[1], "default"));
        // the landscape page has no footer, and must not show the one before
        Assert.Equal("", Header(sections[1], "default", footer: true));
        Assert.Equal("Strona 2 z 6", Header(sections[2], "default", footer: true));
        Assert.True(With(d, "W dolnym biegu").Props.PageBreakBefore is null or false);
    }

    [Fact]
    public void Columns_become_sections_on_the_same_page()
    {
        var (_, d, _) = Read("06-sections");
        var sections = Paragraphs(d).Where(p => p.Section is not null).Select(p => p.Section!).Append(d.LastSection).ToList();
        Assert.Equal([1, 2, 1, 2, 1], sections.Select(s => s.Columns));
        Assert.All(sections.Skip(1), s => Assert.Equal(SectionStart.Continuous, s.Start));
        Assert.True(sections[1].ColumnLine);
        Assert.Null(sections[1].ColumnSizes);
        Assert.Equal(2, sections[3].ColumnSizes!.Count);
        Assert.True(sections[3].ColumnSizes![0].Width < sections[3].ColumnSizes![1].Width);
    }

    [Fact]
    public void Notes_with_their_marks()
    {
        var (_, d, _) = Read("07-notes");
        var refs = Paragraphs(d).SelectMany(p => p.Objects).Select(o => o.Object).OfType<NoteReference>().ToList();
        Assert.Equal(4, refs.Count(r => !r.Endnote));
        Assert.Single(refs, r => r.Endnote);
        Assert.Single(refs, r => r.CustomMark);
        var first = d.Get(StoryId.Footnote(refs[0].Id))!.Blocks.OfType<Paragraph>().First();
        // the number, a tab to the hanging indent, the text
        Assert.StartsWith("\uFFFC\tPrzypis pierwszy.", first.Text);
        Assert.Contains("lowerRoman", d.Settings.EndnotePr);
        Assert.Contains(With(d, "Zobacz przypis").Marks, m => m.Mark.FieldType == "NOTEREF");
        Assert.Equal("superscript", d.Styles.ByName("footnote reference", StyleKind.Character)!.Run.VertAlign);
    }

    [Fact]
    public void Pictures_stand_in_the_line_or_beside_the_text()
    {
        var (package, d, _) = Read("08-pictures");
        // the same picture five times is stored once
        Assert.Single(package.PartNames, p => p.StartsWith("word/media/", StringComparison.Ordinal));
        var xml = package.ReadXml("word/document.xml")!;
        var anchors = xml.Descendants().Where(e => e.Name == "wp:anchor").ToList();
        Assert.Equal("right", anchors[0].Child("wp:wrapSquare")!["wrapText"]);
        Assert.Equal("left", anchors[0].Path("wp:positionH", "wp:align")!.Text);
        Assert.Equal("72000", anchors[0].Path("wp:positionV", "wp:posOffset")!.Text);
        Assert.Equal("left", anchors[1].Child("wp:wrapSquare")!["wrapText"]);
        Assert.NotNull(anchors[2].Child("wp:wrapTopAndBottom"));
        var box = xml.Descendants().First(e => e.Name == "w:txbxContent");
        Assert.Contains("SEQ Figure", string.Concat(box.Descendants().Where(e => e.Name == "w:instrText").Select(e => e.Text)));
        var cropped = xml.Descendants().Last(e => e.Name == "pic:blipFill");
        Assert.NotNull(cropped.Path("a:blip", "a:grayscl"));
        // 0.2 of 3.175 cm on the left
        Assert.Equal("6299", cropped.Child("a:srcRect")!["l"]);
    }

    [Fact]
    public void Tracked_changes_are_revisions_of_Word()
    {
        var (package, d, losses) = Read("09-changes");
        Assert.Equal([new ForeignLoss(LossKind.TrackedChanges)], losses);
        var ps = package.ReadXml("word/document.xml")!.Child("w:body")!.ChildrenNamed("w:p").ToList();
        string Kept(XElem p) => string.Concat(p.Descendants().Where(e => e.Name == "w:t").Select(e => e.Text));
        string Deleted(XElem p) => string.Concat(p.Descendants().Where(e => e.Name == "w:delText").Select(e => e.Text));
        Assert.Equal(["Zdanie z nowym słowem i z usuniętym.", "Początek połączonego akapitu", "", "koniec połączonego akapitu.", "Cały nowy akapit.", "Zwykły akapit, sformatowany kawałek."], ps.Select(Kept));
        Assert.Equal([" wyrazem", ", skreślona reszta.", "Skreślony akapit.", "Skreślony ", "", ""], ps.Select(Deleted));
        Assert.Equal([false, true, true, false, false, false], ps.Select(p => p.Path("w:pPr", "w:rPr", "w:del") is not null));
        Assert.NotNull(ps[4].Path("w:pPr", "w:rPr", "w:ins"));
        Assert.Equal("Autor Testowy", ps[0].Child("w:ins")!["w:author"]);
        Assert.Equal("2026-03-11T12:00:00Z", ps[0].Child("w:ins")!["w:date"]);
        Assert.NotNull(d);
    }

    [Fact]
    public void Comments_with_answers()
    {
        var (_, d, losses) = Read("10-comments");
        Assert.Empty(losses);
        var c = d.Comments.Values.OrderBy(x => x.Id).ToList();
        Assert.Equal(["Autor Testowy", "Test Author", "Autor Testowy", "Test Author"], c.Select(x => x.Author));
        Assert.Equal("AT", c[0].Initials);
        Assert.Equal(c[0].Id, c[1].ReplyTo);
        Assert.Equal([false, false, true, false], c.Select(x => x.Resolved));
        Assert.Equal("Czy to na pewno prawda?", string.Concat(d.Get(StoryId.Comment(c[0].Id))!.Blocks.OfType<Paragraph>().Select(p => p.Text)));
        Assert.Contains(With(d, "z komentarzem").Marks, m => m.Mark.Kind == MarkKind.CommentEnd);
    }

    [Fact]
    public void Fields_and_references()
    {
        var (_, d, losses) = Read("11-fields");
        Assert.Equal([new ForeignLoss(LossKind.Fields, 2)], losses);
        string[] Codes(string text) => [.. With(d, text).Marks.Where(m => m.Mark.Kind == MarkKind.FieldStart).Select(m => m.Mark.Value!.Trim())];
        Assert.Equal(["DATE \\@ \"dd.MM.yyyy\"", "TIME \\@ \"HH:mm\""], Codes("Data:"));
        Assert.Equal(["TITLE", "AUTHOR", "FILENAME", "NUMWORDS"], Codes("Tytuł:"));
        Assert.Equal(["SEQ Table \\* ARABIC"], Codes("Pierwsza"));
        var refs = Codes("Patrz");
        Assert.StartsWith("REF ", refs[0]);
        Assert.StartsWith("PAGEREF ", refs[3]);
        // "Tabela 2" and the caption behind it are marked in the second caption
        var second = With(d, "Tabela 2: Druga");
        string Marked(string code)
        {
            var name = code.Split(' ')[1];
            var start = second.Marks.First(m => m.Mark.Kind == MarkKind.BookmarkStart && m.Mark.Value == name);
            return second.Text[start.Offset..second.Marks.First(m => m.Mark.Kind == MarkKind.BookmarkEnd && m.Mark.Id == start.Mark.Id).Offset];
        }
        Assert.Equal("Tabela 2", Marked(refs[0]));
        Assert.Equal("Druga", Marked(refs[2]));
        Assert.Equal(["REF Zakładka_1 \\h", "PAGEREF odnośnik \\h"], Codes("Zaznaczony tekst"));
        Assert.Equal("DOCPROPERTY \"Numer sprawy\"", Codes("Własne:")[0]);
    }

    [Fact]
    public void Formatting_of_letters_and_paragraphs()
    {
        var (_, d, _) = Read("12-formatting");
        var p = With(d, "kapitaliki");
        RunProps At(string word) => p.PropsAt(p.Text.IndexOf(word, StringComparison.Ordinal));
        Assert.True(At("kapitaliki").SmallCaps);
        Assert.True(At("wersaliki").Caps);
        Assert.True(At("przekreślenie").Strike);
        Assert.True(At("podwójne").DoubleStrike);
        Assert.Equal(("wave", "C9211E"), (At("fala").Underline, At("fala").UnderlineColor!.Value.Rgb!.Value.Hex));
        Assert.Equal("double", At("podwójna").Underline);
        Assert.Equal("dottedHeavy", At("grube").Underline);
        Assert.Equal("yellow", At("tło").Highlight);
        Assert.Equal("DEE6EF", At("jasne").Shading!.Fill.Rgb!.Value.Hex);
        Assert.Equal("superscript", At("indeks").VertAlign);
        Assert.Equal((6, 19), (At("uniesiony").Position, At("uniesiony").Size));
        Assert.Equal(60, At("rozstrzelony").Spacing);
        Assert.Equal(80, At("zwężony").Scale);
        Assert.True(At("ukryty").Hidden);
        Assert.Equal("Arial", At("Arial").Fonts!.Ascii);
        Assert.Equal("en-US", At("English").Lang);
        Assert.Equal(("single", 4), (At("ramka").Border!.Style, At("ramka").Border!.Size));

        Assert.Equal((340, LineRule.Exact), (With(d, "Stały odstęp").Props.Line, With(d, "Stały odstęp").Props.LineRule));
        Assert.Equal(LineRule.AtLeast, With(d, "Odstęp co najmniej").Props.LineRule);
        Assert.Equal((1134, 850, -567), (With(d, "Wcięcie wiszące").Props.IndentStart, With(d, "Wcięcie wiszące").Props.IndentEnd, With(d, "Wcięcie wiszące").Props.IndentFirst));
        Assert.True(With(d, "שלום").Props.RightToLeft);
        Assert.Equal(["center", "decimal", "right"], With(d, "Lewy").Props.Tabs!.Items.Select(t => t.Kind));
        // the first letter in a frame of three lines, the rest behind it
        var cap = Paragraphs(d).First(x => x.Props.Frame is not null);
        Assert.Equal(("W", 3, "drop"), (cap.Text, cap.Props.Frame!.Lines, cap.Props.Frame.DropCap));
        Assert.True(d.Settings.AutoHyphenation);
        Assert.True(d.Styles.Resolve(With(d, "Na środku").Props).Props.SuppressHyphens);
        Assert.False(Paragraphs(d)[^1].Props.SuppressHyphens);
    }

    [Fact]
    public void Controls_equations_and_indexes()
    {
        var (package, d, losses) = Read("13-controls");
        Assert.Equal([new ForeignLoss(LossKind.FormControls)], losses);
        var controls = package.ReadXml("word/document.xml")!.Descendants().Where(e => e.Name == "w:sdtPr").ToList();
        Assert.Equal(5, controls.Count);
        Assert.Equal("1", controls[0].Path("w14:checkbox", "w14:checked")!["w14:val"]);
        Assert.Equal(["krk", "ldz"], controls[1].Child("w:dropDownList")!.Children.Select(i => i["w:value"]));
        Assert.Contains("☒ Zapisz mnie", Paragraphs(d)[^1].Text);

        (package, d, _) = Read("14-equations");
        var math = Paragraphs(d).SelectMany(p => p.Objects).Select(o => o.Object).OfType<MathObject>().ToList();
        Assert.Equal([true, false], math.Select(m => m.Display));
        Assert.NotNull(math[0].Xml.Descendant("m:nary"));
        Assert.NotNull(math[0].Xml.Descendant("m:f"));

        (_, d, losses) = Read("15-indexes");
        Assert.Equal([new ForeignLoss(LossKind.Bibliography, 2)], losses);
        var codes = Paragraphs(d).SelectMany(p => p.Marks).Where(m => m.Mark.Kind == MarkKind.FieldStart).Select(m => m.Mark.FieldType).ToList();
        Assert.Contains("INDEX", codes);
        Assert.Equal(2, codes.Count(c => c == "XE"));
    }

    [Fact]
    public void Settings_of_the_file_count()
    {
        var (_, d, _) = Read("16-mixed");
        // tab stops of this file count from the margin
        Assert.Equal(4535, With(d, "Tabulator od marginesu").Props.Tabs!.Items[0].Position);
        Assert.True(With(d, "Nagłówek we własnym stylu").Props.PageBreakBefore);
        Assert.Equal(0, With(d, "ale poza listą").Props.NumId);
        Assert.Equal("Krok 2:", Numbers(d)[With(d, "krok drugi")]);
        Assert.NotNull(d.LastSection.PageBorders);
        Assert.Equal("FFFFF0", d.Background!.Value.Rgb!.Value.Hex);
    }

    [Fact]
    public void Properties_and_kept_parts()
    {
        var (package, _, _) = Read("01-letter");
        var core = package.ReadXml("docProps/core.xml")!;
        Assert.Equal("Dokument próbny", core.Child("dc:title")!.Text);
        Assert.Equal("Autor Testowy", core.Child("dc:creator")!.Text);
        Assert.Equal("próba, dokument", core.Child("cp:keywords")!.Text);
        Assert.Contains("Numer sprawy", package.ReadText("docProps/custom.xml"));
        Assert.True(package.Exists("foreign/opendocument.zip"));
    }

    [Fact]
    public void A_spreadsheet_named_as_a_text_is_refused()
    {
        var w = new OdfPackageWriter(OdfKind.Spreadsheet, false);
        w.AddXml("content", "<office:body><office:spreadsheet/></office:body>");
        Assert.Equal(ForeignProblem.Unsupported, Assert.Throws<ForeignException>(() => new OpenDocumentConverter().Read(ForeignFormat.Odt, w.ToBytes(), new ForeignOptions())).Problem);
    }
}
