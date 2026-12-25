using BetterNotepad.Office.Package;
using BetterNotepad.Office.Tests.Printing;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.Printing;
using OfficeCompare;
using static BetterNotepad.Office.Tests.Layout.Pages;

namespace BetterNotepad.Office.Tests.Layout;

/// <summary>Words divided at the ends of lines. The expected lines are those Word breaks the same text into.</summary>
public sealed class HyphenationLayoutTests
{
    private const string Auto = "<w:autoHyphenation/>", Pl = "<w:lang w:val=\"pl-PL\"/>", En = "<w:lang w:val=\"en-US\"/>";

    /// <summary>A right indent that leaves this many points for the text.</summary>
    private static string Wide(double width, string more = "", string align = "left") => $"{more}<w:ind w:right=\"{Math.Round((TextWidth - width) * 20)}\"/><w:jc w:val=\"{align}\"/>";

    /// <summary>All lines, with the hyphens they end with.</summary>
    private static string[] Lines(DocumentLayout layout) => [.. layout.Pages.SelectMany(p => p.Lines).Select(l => l.ToString().TrimEnd() + (l.Line.Hyphen ? "-" : ""))];

    private static string[] Lines(string body, string settings = Auto, int compatibility = 15, string styles = "", string? section = null)
    {
        using var p = Pack(body, section, compatibility, settings, styles);
        var layout = Of(p);
        Assert.Empty(LayoutCheck.Problems(layout));
        return Lines(layout);
    }

    private const string First = "Numery w osobnej kolumnie — nie kopiują się razem z kodem. Trafia do nowych komentarzy i nowych dokumentów, więc widzą go ich odbiorcy. Puste = bez podpisu. Istniejące się nie zmieniają. "
        + "Ten plik nie zawiera ustawień BetterNotepad — nic nie zmieniono. Jedna wartość, gdy warunek jest prawdziwy, druga, gdy nie. Język (kolorowanie składni) — kliknij, aby zmienić. Dla nowych plików; w otwieranych wykrywane jest istniejące. "
        + "Rozdział i numer muszą być liczbami od 1 wzwyż.";

    [Theory]
    [InlineData("left", "Numery w osobnej kolumnie — nie kopiują się razem z|kodem. Trafia do nowych komentarzy i nowych doku-|mentów, więc widzą go ich odbiorcy. Puste = bez pod-|pisu. Istniejące się nie zmieniają. Ten plik nie zawiera|"
        + "ustawień BetterNotepad — nic nie zmieniono. Jedna|wartość, gdy warunek jest prawdziwy, druga, gdy nie.|Język (kolorowanie składni) — kliknij, aby zmienić. Dla|nowych plików; w otwieranych wykrywane jest istnie-|jące. Rozdział i numer muszą być liczbami od 1 wzwyż.")]
    [InlineData("both", "Numery w osobnej kolumnie — nie kopiują się razem z|kodem. Trafia do nowych komentarzy i nowych doku-|mentów, więc widzą go ich odbiorcy. Puste = bez pod-|pisu. Istniejące się nie zmieniają. Ten plik nie zawiera|"
        + "ustawień BetterNotepad — nic nie zmieniono. Jedna|wartość, gdy warunek jest prawdziwy, druga, gdy nie. Ję-|zyk (kolorowanie składni) — kliknij, aby zmienić. Dla no-|wych plików; w otwieranych wykrywane jest istniejące.|Rozdział i numer muszą być liczbami od 1 wzwyż.")]
    public void Lines_break_where_Word_breaks_them(string align, string expected) => Assert.Equal(expected.Split('|'), Lines(P(First, Wide(250, align: align), Pl)));

    /// <summary>Rules of Word 2010: two letters may go to the next line, nothing is squeezed, and only words before a gap wider than the zone are divided.</summary>
    [Theory]
    [InlineData("left")]
    [InlineData("both")]
    public void Older_documents_keep_their_rules(string align) => Assert.Equal(("Numery w osobnej kolumnie — nie|kopiują się razem z kodem. Trafia do|nowych komentarzy i nowych do-|kumentów, więc widzą go ich od-|biorcy. Puste = bez podpisu. Istnieją-|ce się nie zmieniają. Ten plik nie|"
        + "zawiera ustawień BetterNotepad —|nic nie zmieniono. Jedna wartość,|gdy warunek jest prawdziwy, druga,|gdy nie. Język (kolorowanie składni)|— kliknij, aby zmienić. Dla nowych|plików; w otwieranych wykrywane|jest istniejące. Rozdział i numer mu-|szą być liczbami od 1 wzwyż.").Split('|'),
        Lines(P(First, Wide(180, align: align), Font("Times New Roman", 12) + Pl), Auto + "<w:hyphenationZone w:val=\"425\"/>", 14));

    [Fact]
    public void Nothing_is_divided_unless_the_document_the_paragraph_and_the_run_allow_it()
    {
        const string suppressed = "<w:suppressAutoHyphens/>";
        Assert.Contains(Lines(P(First, Wide(250), Pl)), l => l.EndsWith('-'));
        var whole = Lines(P(First, Wide(250), Pl), "");
        Assert.DoesNotContain(whole, l => l.EndsWith('-'));
        Assert.Equal(whole, Lines(P(First, Wide(250, suppressed), Pl)));
        Assert.Equal(whole, Lines(P(First, "<w:pStyle w:val=\"Whole\"/>" + Wide(250), Pl), styles: $"<w:style w:type=\"paragraph\" w:styleId=\"Whole\"><w:name w:val=\"Whole\"/><w:basedOn w:val=\"Normal\"/><w:pPr>{suppressed}</w:pPr></w:style>"));
        Assert.Equal(whole, Lines(P(First, Wide(250), "<w:noProof/>" + Pl)));
        Assert.Equal(whole, Lines(P(First, Wide(250), "<w:lang w:val=\"zxx\"/>")));
        Assert.Equal(whole, Lines(P(First, Wide(250), "<w:lang w:val=\"de-DE\"/>")));
    }

    [Fact]
    public void Only_so_many_hyphens_in_a_row()
    {
        var text = string.Join(' ', Enumerable.Repeat("konstytucyjny nieprawdopodobny rozporządzenie", 24));
        Assert.True(Most(0) > 2);
        Assert.Equal(1, Most(1));
        Assert.Equal(2, Most(2));

        int Most(int limit)
        {
            int most = 0, run = 0;
            foreach (var l in Lines(P(text, Wide(128), Pl), Auto + (limit > 0 ? $"<w:consecutiveHyphenLimit w:val=\"{limit}\"/>" : ""))) most = Math.Max(most, run = l.EndsWith('-') ? run + 1 : 0);
            return most;
        }
    }

    /// <summary>Everything a first line of this text can end with when the column gets wider and wider.</summary>
    private static string[] Ends(string body, string settings = Auto, int compatibility = 15)
    {
        using var p = Pack(body, null, compatibility, settings);
        var d = WordReader.Read(p);
        var ends = new List<string>();
        for (var width = 16.0; width < 130; width += 1.5)
        {
            var q = ((Paragraph)d.Body.Blocks[0]).With(props: new ParaProps { IndentEnd = (int)((TextWidth - width) * 20) });
            var lines = Lines(new LayoutEngine(p).Layout(d with { Body = new Story { Id = d.Body.Id, Part = d.Body.Part, Blocks = [q] } }));
            if (lines.Length > 1 && lines[0].EndsWith('-') && !ends.Contains(lines[0])) ends.Add(lines[0]);
        }
        return [.. ends];
    }

    [Fact]
    public void Capitals_are_left_whole_when_asked()
    {
        const string no = Auto + "<w:doNotHyphenateCaps/>";
        Assert.Equal(["KON-", "KONSTY-", "KONSTYTU-"], Ends(P("KONSTYTUCJA", "", Pl)));
        Assert.Empty(Ends(P("KONSTYTUCJA", "", Pl), no));
        Assert.Empty(Ends(P("Konstytucja", "", "<w:caps/>" + Pl), no));
        Assert.Empty(Ends(P("Konstytucja", "", "<w:smallCaps/>" + Pl), no));
        Assert.Equal(["Kon-", "Konsty-", "Konstytu-"], Ends(P("Konstytucja", "", Pl), no));
    }

    [Theory]
    [InlineData("(konstytucja)", "(kon-|(konsty-|(konstytu-")]
    [InlineData("„konstytucja”.", "„kon-|„konsty-|„konstytu-")]
    [InlineData("biało-czerwony", "biało-|biało-czer-")] // two letters are too few for the next line
    [InlineData("konstytucja2", "kon-|konsty-|konstytu-")]
    [InlineData("w\u00a0konstytucji", "w\u00a0kon-|w\u00a0konsty-|w\u00a0konstytu-")]
    [InlineData("konstytucja@prawo.pl", "kon-|konsty-|konstytu-")]
    public void Signs_digits_and_hyphens_part_words(string text, string expected) => Assert.Equal(expected.Split('|'), Ends(P(text, "", Pl)));

    /// <summary>Word 2010 only divides what stands before the first sign, and words with optional hyphens nowhere else.</summary>
    [Theory]
    [InlineData("biało-czerwony", "bia-|biało-")]
    [InlineData("czerwono-biały", "czer-|czerwo-|czerwono-")]
    [InlineData("matematyka", "ma-|mate-|matema-|matematy-")]
    [InlineData("2konstytucja", "")]
    public void Older_documents_divide_only_the_first_part(string text, string expected) => Assert.Equal(expected.Split('|', StringSplitOptions.RemoveEmptyEntries), Ends(P(text, "", Pl), Auto, 14));

    [Fact]
    public void Formats_optional_hyphens_and_accents_inside_a_word_do_not_matter()
    {
        string[] expected = ["kon-", "konsty-", "konstytu-"];
        Assert.Equal(expected, Ends(Raw(R("kon", Pl) + R("stytu", "<w:b/>" + Pl) + R("cja", Pl))));
        // the whole word goes by the language of its beginning
        Assert.Equal(expected, Ends(Raw(R("konsty", Pl) + R("tucja", En))));
        const string soft = "<w:r><w:softHyphen/></w:r>";
        Assert.Equal(["kon-", "kons-", "konsty-", "konstytu-"], Ends(Raw(R("kons", Pl) + soft + R("tytucja", Pl))).Select(l => l.Replace("\u00ad", "")));
        Assert.Equal(["kons-"], Ends(Raw(R("kons", Pl) + soft + R("tytucja", Pl)), Auto, 14).Select(l => l.Replace("\u00ad", "")));
        // o with an accent of its own
        Assert.Equal(["po-", "podro\u0301ż-"], Ends(P("podro\u0301żnik", "", Pl)));
    }

    [Fact]
    public void A_letter_before_the_hyphen_is_kerned_with_it()
    {
        using var p = Pack(P("Konstytucyjny", Wide(62), "<w:kern w:val=\"2\"/>" + Font("Times New Roman", 14) + Pl), null, 15, Auto);
        var line = Of(p).Pages[0].Lines[0];
        Assert.True(line.Line.Hyphen);
        Assert.True(line.Right <= Left + 62 + 0.01);
    }

    // ───────────── page ends, tables, drawings ─────────────

    private static string PageEnd(string how) => how switch
    {
        "stay" => "<w:compatSetting w:name=\"allowHyphenationAtTrackBottom\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"1\"/>",
        "word" => "<w:compatSetting w:name=\"useWord2013TrackBottomHyphenation\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"0\"/>",
        _ => "",
    };

    private static DocumentLayout AtPageEnd(string how, string ppr = "")
    {
        // with one line more every time, so that a page ends with every kind of line
        using var p = Pack(string.Concat(Enumerable.Range(0, 12).Select(i => P(First + " " + First, Wide(128 + i % 3 * 20, ppr), Pl) + P("konstytucyjny"))), flags: PageEnd(how), settings: Auto);
        return Of(p);
    }

    [Fact]
    public void The_last_line_of_a_page_follows_the_compatibility_settings()
    {
        var stay = AtPageEnd("stay");
        Assert.Contains(stay.Pages.SkipLast(1), p => p.Lines[^1].Line.Hyphen);
        foreach (var how in new[] { "line", "word" })
        {
            var layout = AtPageEnd(how);
            Assert.True(layout.Pages.Count > 2);
            Assert.Empty(LayoutCheck.Problems(layout));
            // one line moves, whatever the one above it ends with
            if (how == "word") Assert.DoesNotContain(layout.Pages, p => p.Lines[^1].Line.Hyphen);
            Assert.Contains(layout.Pages[0].Lines, l => l.Line.Hyphen);
        }
        // up to the first page that ends with a hyphen all are alike
        var n = stay.Pages.ToList().FindIndex(p => p.Lines[^1].Line.Hyphen);
        Assert.Equal(stay.Pages[n].Lines.Count - 1, AtPageEnd("line").Pages[n].Lines.Count);
        Assert.Equal(stay.Pages[n].Lines.Count, AtPageEnd("word").Pages[n].Lines.Count);
    }

    [Fact]
    public void A_fitted_column_gets_as_narrow_as_the_parts_of_its_words()
    {
        const string width = "<w:tblW w:w=\"2000\" w:type=\"dxa\"/>";
        string[] row = [P("przyporządkowanie", "", Pl), P(First, "", Pl)];
        using var on = Pack(Table([row], [1000, 1000], width), settings: Auto);
        using var off = Pack(Table([row], [1000, 1000], width));
        double divided = Of(on).Pages[0].Tables[0].Rows[0].Cells[0].Bounds.Width, whole = Of(off).Pages[0].Tables[0].Rows[0].Cells[0].Bounds.Width;
        Assert.True(divided < whole * 0.7, $"{divided:0.0} and {whole:0.0}");
        Assert.Empty(LayoutCheck.Problems(Of(on)));
    }

    [Fact]
    public void No_word_is_divided_where_text_stands_on_both_sides_of_a_drawing()
    {
        var text = string.Join(' ', Enumerable.Repeat("konstytucyjny nieprawdopodobny rozporządzenie", 30));
        using var middle = Pack(Raw(Anchor(120, 60, 170, 0) + R(text, Pl)), settings: Auto);
        var lines = Of(middle).Pages[0].Lines;
        Assert.Contains(lines, l => l.Line.SameRow);
        Assert.DoesNotContain(lines.Where((l, i) => l.Line.SameRow || i > 0 && lines[i - 1].Line.SameRow), l => l.Line.Hyphen);
        using var side = Pack(Raw(Anchor(300, 200, 0, 0) + R(text, Pl)), settings: Auto);
        Assert.Contains(Of(side).Pages[0].Lines, l => l.Line.Hyphen);
    }

    /// <summary>In a box the same words are divided as in a column of its width, and the setting reaches it.</summary>
    [Fact]
    public void Words_in_text_boxes_are_divided_too()
    {
        var box = Anchor(214.4, 220, 0, 0, "<wp:wrapNone/>").Replace("<wps:bodyPr/>", $"<wps:txbx><w:txbxContent>{P(First, "", Pl)}</w:txbxContent></wps:txbx><wps:bodyPr/>", StringComparison.Ordinal);
        using var p = Pack(Raw(box));
        var editor = new DocumentEditor(WordReader.Read(p), p);
        var engine = new LayoutEngine(p);
        Assert.DoesNotContain(InBox(engine.Layout(editor.Document)), l => l.EndsWith('-'));
        editor.ChangeSettings(s => s with { AutoHyphenation = true });
        var layout = engine.Layout(editor.Document);
        Assert.Empty(LayoutCheck.Problems(layout));
        Assert.Equal(Lines(P(First, Wide(200), Pl)), InBox(layout));

        static string[] InBox(DocumentLayout layout) => [.. layout.Pages[0].AllLines.Where(l => l.Paragraph.Story.Kind == StoryKind.TextBox).Select(l => l.ToString().TrimEnd() + (l.Line.Hyphen ? "-" : ""))];
    }

    // ───────────── editing ─────────────

    /// <summary>The setting reaches everything the engine remembers, tables included, and going back gives the first pages again.</summary>
    [Fact]
    public void Switching_it_on_and_off_makes_all_lines_anew()
    {
        using var p = Pack(P(First, Wide(250), Pl) + Table([[P(First, "", Pl), P(First, "", En)]], [2500, 2500], Borders) + P(First, Wide(180), Pl));
        var editor = new DocumentEditor(WordReader.Read(p), p);
        var engine = new LayoutEngine(p);
        var off = engine.Layout(editor.Document);
        editor.ChangeSettings(s => s with { AutoHyphenation = true });
        var on = engine.Layout(editor.Document, off);
        Assert.Null(LayoutCheck.Difference(on, new LayoutEngine(p).Layout(editor.Document)));
        Assert.Contains(on.Pages.SelectMany(x => x.Lines), l => l.Paragraph.Cell is not null && l.Line.Hyphen);
        editor.ChangeSettings(s => s with { ConsecutiveHyphenLimit = 1 });
        var limited = engine.Layout(editor.Document, on);
        Assert.Null(LayoutCheck.Difference(limited, new LayoutEngine(p).Layout(editor.Document)));
        editor.Undo();
        editor.Undo();
        Assert.Null(LayoutCheck.Difference(engine.Layout(editor.Document, limited), off));
        // the text itself never holds a hyphen
        Assert.Equal(First, ((Paragraph)editor.Document.Body.Blocks[0]).Text);
    }

    [Theory]
    [InlineData("", 15, 1)]
    [InlineData("word", 15, 2)]
    [InlineData("word", 15, 3)]
    [InlineData("", 14, 4)]
    public void A_pass_after_an_edit_equals_a_fresh_one(string how, int compatibility, int seed)
    {
        var random = new Random(seed);
        var body = string.Concat(Enumerable.Range(0, 40).Select(i => i % 9 == 4 ? Table([[P(First, "", Pl), P(First, Wide(400, align: "both"), Pl)]], [2600, 3600], Borders) : P(First, Wide(140 + 37 * (i % 7), align: i % 2 == 0 ? "both" : "left"), i % 5 == 0 ? En : Pl)));
        using var p = Pack(body, null, compatibility, Auto, flags: PageEnd(how));
        var editor = new DocumentEditor(WordReader.Read(p), p);
        var engine = new LayoutEngine(p);
        var layout = engine.Layout(editor.Document);
        for (var i = 0; i < 40; i++)
        {
            var all = editor.Document.Paragraphs(StoryId.Body).ToList();
            var (path, q) = all[random.Next(all.Count)];
            editor.Select(new DocRange(new DocPosition(StoryId.Body, path, random.Next(q.Text.Length + 1))));
            switch (random.Next(5))
            {
                case 0: editor.TypeText("nieprawdopodobnie "); break;
                case 1: editor.Backspace(); break;
                case 2: editor.TypeText("\n"); break;
                case 3: editor.FormatParagraphs(f => f with { SuppressHyphens = random.Next(2) == 0 ? true : null }); break;
                default: editor.TypeText("x"); break;
            }
            layout = engine.Layout(editor.Document, layout);
            if (LayoutCheck.Difference(layout, new LayoutEngine(p).Layout(editor.Document)) is { } d) Assert.Fail($"after {i + 1} edits: {d}");
        }
        Assert.Empty(LayoutCheck.Problems(layout));
    }

    [Fact]
    public void A_PDF_marks_the_hyphen_as_an_optional_one() => PdfCheck.Sta(() =>
    {
        using var p = Pack(P(First, Wide(250), Pl), settings: Auto);
        var pages = WordPrinting.Pages(Of(p), p);
        var text = PdfCheck.Text(PdfCheck.Export("word-hyphens", pages), 0);
        Assert.DoesNotContain("doku-", text);
        Assert.Contains("dokumentów", text.Replace("\r", "").Replace("\n", "").Replace("\u00ad", "").Replace("\u0002", "").Replace("\uFFFE", ""));
    });
}
