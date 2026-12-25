using BetterNotepad.Office.Package;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Hyphenation;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Writing;

namespace BetterNotepad.Office.Tests.Word;

/// <summary>Where words may be divided, how pattern files are read, and the settings of a document that go with it.</summary>
public sealed class HyphenationTests
{
    /// <summary>The word with a hyphen at every place it may be divided at.</summary>
    private static string Divide(Hyphenator h, string word)
    {
        var breaks = h.Breaks(word);
        return string.Concat(word.Select((c, i) => (breaks >> i & 1) != 0 ? "-" + c : c.ToString()));
    }

    [Theory]
    // syllables, groups of consonants
    [InlineData("ma-te-ma-ty-ka")]
    [InlineData("pro-gra-mo-wa-nie")]
    [InlineData("kon-sty-tu-cja")]
    [InlineData("lam-pa")]
    // digraphs and a softening i stay whole
    [InlineData("cze-ko-la-da")]
    [InlineData("wszyst-kich")]
    [InlineData("po-rzecz-ka")]
    [InlineData("jeż-dżę")]
    [InlineData("dzie-ciak")]
    // au and eu are one syllable, a vowel behind another one may go either way
    [InlineData("au-to-ma-tycz-ny")]
    [InlineData("Eu-ro-pa")]
    [InlineData("na-u-czy-ciel")]
    [InlineData("ak-tu-a-li-za-cja")]
    // prefixes
    [InlineData("przed-się-wzię-cie")]
    [InlineData("roz-bu-do-wa-ny")]
    [InlineData("bez-po-śred-ni")]
    [InlineData("nad-u-ży-cie")]
    [InlineData("pod-łą-czyć")]
    [InlineData("od-łą-czyć")]
    [InlineData("naj-now-szy")]
    [InlineData("ob-o-wią-zek")]
    // one syllable
    [InlineData("chrząszcz")]
    [InlineData("wszedł")]
    public void Polish_words_part_by_the_rules_of_spelling(string expected) => Assert.Equal(expected, Divide(Hyphenator.For("pl-PL")!, expected.Replace("-", "")));

    [Theory]
    [InlineData("uni-ver-sity")]
    [InlineData("de-vel-op-ment")]
    [InlineData("in-for-ma-tion")]
    [InlineData("port-a-ble")]
    [InlineData("pro-ject")]
    [InlineData("knowledge")]
    [InlineData("through")]
    public void English_words_part(string expected)
    {
        var h = Hyphenator.For("en-US")!;
        var breaks = Divide(h, expected.Replace("-", ""));
        // two letters are left at the end only where the document asks for old rules
        Assert.StartsWith(expected[..^2], breaks);
    }

    [Fact]
    public void Languages_share_patterns_or_have_none()
    {
        Assert.Same(Hyphenator.For("pl"), Hyphenator.For("PL-pl"));
        Assert.Same(Hyphenator.For("en-US"), Hyphenator.For("en-GB"));
        Assert.Null(Hyphenator.For("de-DE"));
        Assert.Null(Hyphenator.For("zxx"));
        Assert.Null(Hyphenator.For(null));
        Assert.Null(Hyphenator.For("plt"));
    }

    [Fact]
    public void Every_part_holds_a_vowel_and_no_word_is_too_long()
    {
        var h = Hyphenator.For("pl")!;
        foreach (var word in new[] { "bezdźwięczny", "bezkrwawy", "wszczepić", "zmarznąć", "porżnąć", "odgwizdnąć", "źdźbło", "wstrzyknąć", "rozstrzygnąć" })
            Assert.All(Divide(h, word).Split('-'), part => Assert.Contains(part, c => "aeiouyąęó".Contains(c)));
        Assert.Equal(0UL, h.Breaks(new string('a', 64)));
        Assert.Equal(0UL, h.Breaks(""));
        Assert.Equal(0UL, h.Breaks("ala"));
    }

    [Fact]
    public void The_same_word_in_any_case_from_many_threads()
    {
        var h = Hyphenator.For("pl")!;
        var expected = h.Breaks("konstytucja");
        Parallel.For(0, 40000, i => Assert.Equal(expected, h.Breaks((i % 3) switch { 0 => "konstytucja", 1 => "KONSTYTUCJA", _ => "Konstytucja" }) | (h.Breaks("wyraz" + (char)('a' + i % 26) + (char)('a' + i / 26 % 26) + (char)('a' + i / 676 % 26)) & 0)));
    }

    // ───────────── pattern files ─────────────

    [Fact]
    public void Patterns_win_by_their_numbers()
    {
        // the example of Liang's own work: hy-phen-ation
        var h = new Hyphenator(LiangPatterns.Parse("hy3ph\nhe2n\nhena4\nhen5at\n1na\nn2at\n1tio\n2io\no2n"));
        Assert.Equal("hy-phen-ation", Divide(h, "hyphenation"));
        Assert.Equal("Hy-phen-ation", Divide(h, "Hyphenation"));
    }

    [Theory]
    [InlineData(".ab3s 1ba")]
    [InlineData("UTF-8\nLEFTHYPHENMIN 2\nRIGHTHYPHENMIN 2\n% a comment\n.ab3s\n1ba # another\n")]
    [InlineData("\\patterns{ % the patterns\n.ab3s\n1ba\n}\n\\hyphenation{\nta-ble\n}")]
    [InlineData("\r\n.ab3s\r\n\r\n1ba\r\n")]
    public void Files_of_TeX_and_Hunspell_are_read(string text)
    {
        var p = LiangPatterns.Parse(text);
        Assert.Equal(2, p.Count);
        Assert.Equal("ab-soba", Divide(new Hyphenator(p, 2, 3), "absoba"));
        Assert.Equal("ab-so-ba", Divide(new Hyphenator(p), "absoba"));
        if (text.Contains("hyphenation", StringComparison.Ordinal)) Assert.Equal("ta-ble", Divide(new Hyphenator(p), "table"));
    }

    [Fact]
    public void Exceptions_win_and_changes_add_and_take_away()
    {
        const string text = "1ba\n1be\n1bo";
        Assert.Equal("ta-ba-be-bo", Divide(new Hyphenator(LiangPatterns.Parse(text)), "tababebo"));
        Assert.Equal("taba-bebo", Divide(new Hyphenator(LiangPatterns.Parse(text, "taba-bebo")), "tababebo"));
        Assert.Equal("ta-babe-bo", Divide(new Hyphenator(LiangPatterns.Parse(text, null, "-1be # not this one")), "tababebo"));
        Assert.Equal("ta-ba-be-bo", Divide(new Hyphenator(LiangPatterns.Parse(text, "taba-bebo", "-tababebo")), "tababebo"));
        Assert.Equal("taba-be-bo", Divide(new Hyphenator(LiangPatterns.Parse(text, null, "ta2ba")), "tababebo"));
        Assert.Throws<FormatException>(() => LiangPatterns.Parse("NEXTLEVEL\n1ba"));
    }

    [Fact]
    public void The_notices_of_the_patterns_ship_with_them()
    {
        using var stream = typeof(Hyphenator).Assembly.GetManifestResourceStream("hyph-licenses.txt")!;
        var text = new StreamReader(stream).ReadToEnd();
        Assert.Contains("Hanna Kołodziejska, Bogusław Jackowski, Marek Ryćko", text);
        Assert.Contains("Gerard D.C. Kuiken", text);
        Assert.DoesNotContain("(at)", text);
    }

    // ───────────── the document ─────────────

    private static OfficePackage New(string settings = "")
    {
        using var p = NewDocument.Create("pl-PL");
        if (settings.Length > 0) p.SetText("word/settings.xml", p.ReadText("word/settings.xml").Replace("<w:hyphenationZone w:val=\"425\"/>", settings, StringComparison.Ordinal));
        return OfficePackage.Open(p.ToBytes());
    }

    [Fact]
    public void New_documents_do_not_divide_words()
    {
        using var p = New();
        var s = WordReader.Read(p).Settings;
        Assert.False(s.AutoHyphenation);
        Assert.Equal(PageEndHyphens.WordMoves, s.PageEndHyphens);
    }

    [Fact]
    public void Settings_are_read_changed_undone_and_written_at_their_place()
    {
        using var p = New("<w:autoHyphenation/><w:consecutiveHyphenLimit w:val=\"3\"/><w:hyphenationZone w:val=\"300\"/><w:doNotHyphenateCaps/>");
        var e = new DocumentEditor(WordReader.Read(p), p);
        Assert.Equal((true, 3, 300, true), Of(e.Document));
        e.ChangeSettings(s => s with { AutoHyphenation = false, ConsecutiveHyphenLimit = 0, DoNotHyphenateCaps = false, HyphenationZone = 425 });
        Assert.Equal((false, 0, 425, false), Of(e.Document));
        e.Undo();
        Assert.Equal((true, 3, 300, true), Of(e.Document));

        using var plain = New(" ");
        e = new DocumentEditor(WordReader.Read(plain), plain);
        e.ChangeSettings(s => s with { AutoHyphenation = true, ConsecutiveHyphenLimit = 2, DoNotHyphenateCaps = true, HyphenationZone = 567 });
        using var saved = OfficePackage.Open(WordWriter.Save(e.Document, plain));
        Assert.Contains("<w:autoHyphenation/><w:consecutiveHyphenLimit w:val=\"2\"/><w:hyphenationZone w:val=\"567\"/><w:doNotHyphenateCaps/>", saved.ReadText("word/settings.xml"));
        Assert.Equal((true, 2, 567, true), Of(WordReader.Read(saved)));

        static (bool, int, int, bool) Of(WordDocument d) => (d.Settings.AutoHyphenation, d.Settings.ConsecutiveHyphenLimit, d.Settings.HyphenationZone, d.Settings.DoNotHyphenateCaps);
    }

    [Theory]
    [InlineData(15, "", PageEndHyphens.LineMoves)]
    [InlineData(15, "useWord2013TrackBottomHyphenation=1", PageEndHyphens.LineMoves)]
    [InlineData(15, "useWord2013TrackBottomHyphenation=0", PageEndHyphens.WordMoves)]
    [InlineData(15, "allowHyphenationAtTrackBottom=1", PageEndHyphens.Stay)]
    [InlineData(14, "useWord2013TrackBottomHyphenation=0", PageEndHyphens.Stay)]
    public void What_happens_at_a_page_end_follows_the_compatibility_settings(int mode, string more, PageEndHyphens expected)
    {
        using var p = NewDocument.Create();
        const string attributes = "w:uri=\"http://schemas.microsoft.com/office/word\"";
        var xml = System.Text.RegularExpressions.Regex.Replace(p.ReadText("word/settings.xml"), "<w:compat>.*</w:compat>", $"<w:compat><w:compatSetting w:name=\"compatibilityMode\" {attributes} w:val=\"{mode}\"/>"
            + (more.Length > 0 ? $"<w:compatSetting w:name=\"{more.Split('=')[0]}\" {attributes} w:val=\"{more.Split('=')[1]}\"/>" : "") + "</w:compat>");
        p.SetText("word/settings.xml", xml);
        using var q = OfficePackage.Open(p.ToBytes());
        Assert.Equal(expected, WordReader.Read(q).Settings.PageEndHyphens);
    }
}
