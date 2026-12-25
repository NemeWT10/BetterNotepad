using SlidesCorpus.Xml;
using static SlidesCorpus.Xml.Txt;

namespace SlidesCorpus.Decks;

public static partial class Corpus
{
    private const string Sample = "Zażółć gęślą jaźń, a potem spokojnie policz wszystkie wiersze tego akapitu, bo właśnie po to tutaj jest.";

    private static readonly string Frame = Dml.Ln(0.5, "#FF0000");

    private const string NoInsets = "lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\"";

    static Corpus()
    {
        AddTextRules();
        AddOtherRules();
        AddMore();
    }

    /// <summary>Decks from a folder outside the repository (see MoreDecks in the project file), written with "more".</summary>
    public static readonly List<(string Name, Func<string, Deck> Make)> More = [];

    static partial void AddMore();

    /// <summary>A one-rule file on blank slides, all text in one font so that nothing else plays a part.</summary>
    private static void Rule(string name, string about, Action<Deck> fill, string font = "Arial", MasterSpec? master = null) => Micro.Add((name, n =>
    {
        var d = new Deck(n, n, masters: master ?? new MasterSpec { Theme = ThemeSpec.Office2013 with { Major = font, Minor = font } }) { About = about };
        fill(d);
        return d;
    }));

    /// <summary>A text box with a thin red outline showing its size. <paramref name="body"/>: attributes, then "|" and children of a:bodyPr.</summary>
    private static int Tx(ShapeTree s, double x, double y, double w, double h, string text, string body = "wrap=\"square\"", string list = "<a:lstStyle/>", string preset = "rect", double rot = 0, bool flipH = false, bool flipV = false)
    {
        var cut = body.IndexOf('|');
        var look = new Look { BodyAttrs = cut < 0 ? body : body[..cut], BodyInner = cut < 0 ? "" : body[(cut + 1)..], ListStyle = list, Line = Frame, Rot = rot, FlipH = flipH, FlipV = flipV };
        return s.Add(id => s.ShapeXml(id, preset, x, y, w, h, text, look, true));
    }

    private static void AddTextRules()
    {
        foreach (var (key, font) in new[] { ("calibri", "Calibri"), ("arial", "Arial"), ("times", "Times New Roman"), ("cambria", "Cambria"), ("segoeui", "Segoe UI"), ("aptos", "Aptos"), ("verdana", "Verdana"), ("consolas", "Consolas"), ("georgia", "Georgia") })
            Rule($"line-height-{key}", $"height of three lines of {font} at 10 to 60 pt, single and 90% spacing", d =>
            {
                foreach (var spacing in new[] { 100.0, 90 })
                {
                    var s = d.Slide("blank");
                    double x = 20, y = 20;
                    foreach (var size in new[] { 10.0, 12, 14, 18, 20, 24, 28, 32, 44, 60 })
                    {
                        double w = size * 5.2, h = size * 4 + 8;
                        if (x + w > 940) { x = 20; y += 190; }
                        Tx(s, x, y, w, h, string.Concat(Enumerable.Range(1, 3).Select(i => P($"Ąg {i} Ęj", ppr: LnSpcPct(spacing), size: size))), "wrap=\"none\" " + NoInsets);
                        x += w + 20;
                    }
                }
            }, font);

        Rule("autofit-shrink", "normAutofit with stored fontScale / lnSpcReduction of all usual steps; the last two boxes overflow with nothing stored", d =>
        {
            var s = d.Slide("blank");
            (int Font, int Line)[] steps = [(925, 0), (925, 100), (925, 200), (850, 100), (850, 200), (775, 200), (700, 200), (625, 200), (550, 200), (400, 200), (0, 0), (0, 0)];
            for (var i = 0; i < steps.Length; i++)
            {
                var fit = (steps[i].Font > 0 ? $" fontScale=\"{steps[i].Font * 100}\"" : "") + (steps[i].Line > 0 ? $" lnSpcReduction=\"{steps[i].Line * 100}\"" : "");
                Tx(s, 20 + i % 4 * 235, 15 + i / 4 * 175, 215, 160, P(Sample, size: 18, ppr: Before(6)) + P("Drugi akapit po odstępie " + (i + 1), size: 24, ppr: Before(12)) + (i > 9 ? P(Sample + " " + Sample, size: 18) : ""), $"wrap=\"square\"|<a:normAutofit{fit}/>");
            }
        });
        Rule("autofit-placeholder", "bodies with 5, 9, 12, 16 and 30 lines in the content placeholder: a stored scale, then none stored, then no fitting; a long title", d =>
        {
            (int Lines, string Fit)[] all = [(5, "<a:normAutofit/>"), (9, "<a:normAutofit fontScale=\"92500\" lnSpcReduction=\"10000\"/>"), (12, "<a:normAutofit fontScale=\"77500\" lnSpcReduction=\"20000\"/>"), (16, "<a:normAutofit fontScale=\"55000\" lnSpcReduction=\"20000\"/>"), (30, "<a:normAutofit fontScale=\"25000\" lnSpcReduction=\"20000\"/>"), (12, "<a:normAutofit/>"), (30, "<a:normAutofit/>"), (12, "<a:noAutofit/>")];
            foreach (var (lines, fit) in all)
            {
                var s = d.Slide("obj");
                s.Title($"{lines} wierszy, dość długi tytuł, który przy tej wielkości pisma nie mieści się w dwóch wierszach");
                s.Body(1, string.Concat(Enumerable.Range(1, lines).Select(i => P($"Punkt {i} listy na slajdzie", i % 3 == 0 ? 1 : 0))), $"<a:bodyPr>{fit}</a:bodyPr>");
            }
        }, "Calibri");
        string[] anchors = ["t", "ctr", "b"];
        Rule("autofit-grow", "spAutoFit stored with the wrong height, by anchor; wrap none by alignment; growing ellipse and rounded box", d =>
        {
            var s = d.Slide("blank");
            for (var i = 0; i < 3; i++)
            {
                Tx(s, 20 + i * 310, 60, 290, 30, P(Sample, size: 18), $"wrap=\"square\" anchor=\"{anchors[i]}\"|<a:spAutoFit/>");
                Tx(s, 20 + i * 310, 200, 290, 140, P("Za duże pole", size: 18), $"wrap=\"square\" anchor=\"{anchors[i]}\"|<a:spAutoFit/>");
                Tx(s, 20 + i * 310, 400, 100, 30, P("Szersze niż pole " + anchors[i], attrs: $"algn=\"{new[] { "l", "ctr", "r" }[i]}\"", size: 18), "wrap=\"none\"|<a:spAutoFit/>");
            }
            s = d.Slide("blank");
            for (var i = 0; i < 3; i++) Tx(s, 60 + i * 300, 120, 220, 40, P(Sample, size: 16), $"wrap=\"square\" anchor=\"{anchors[i]}\"|<a:spAutoFit/>", preset: i == 1 ? "ellipse" : "roundRect");
        });
        Rule("spacing-percent", "line spacing 70 to 300%, two sizes; what happens above the first line", d =>
        {
            double[] all = [70, 80, 90, 100, 110, 150, 200, 300];
            foreach (var size in new[] { 18.0, 32 })
            {
                var s = d.Slide("blank");
                for (var i = 0; i < all.Length; i++) Tx(s, 20 + i % 4 * 235, 20 + i / 4 * 260, 215, 240, string.Concat(Enumerable.Range(1, size > 20 ? 2 : 4).Select(k => P($"{all[i]}% wiersz {k}", ppr: LnSpcPct(all[i]), size: size))), "wrap=\"none\" tIns=\"0\"");
            }
        });
        Rule("spacing-points", "exact line spacing 10 to 60 pt with text of 18 and 28 pt", d =>
        {
            double[] all = [10, 14, 18, 22, 30, 40, 50, 60];
            foreach (var size in new[] { 18.0, 28 })
            {
                var s = d.Slide("blank");
                for (var i = 0; i < all.Length; i++) Tx(s, 20 + i % 4 * 235, 20 + i / 4 * 260, 215, 240, string.Concat(Enumerable.Range(1, 3).Select(k => P($"{all[i]} pt nr {k}", ppr: LnSpcPts(all[i]), size: size))), "wrap=\"none\" tIns=\"0\"");
            }
        });
        Rule("spacing-before-after", "space before / after in points and percent, before the first and after the last paragraph (spcFirstLastPara), at the bottom", d =>
        {
            var s = d.Slide("blank");
            string Three(string ppr) => string.Concat(Enumerable.Range(1, 3).Select(k => P($"Akapit {k}", ppr: ppr, size: 18)));
            string[] all = [Before(0), Before(12), After(12), Before(12) + After(8), "<a:spcBef><a:spcPct val=\"20000\"/></a:spcBef>", "<a:spcBef><a:spcPct val=\"100000\"/></a:spcBef>", "<a:spcAft><a:spcPct val=\"50000\"/></a:spcAft>", LnSpcPct(80) + Before(12)];
            for (var i = 0; i < all.Length; i++)
            {
                Tx(s, 20 + i * 117, 20, 107, 150, Three(all[i]), "wrap=\"square\" tIns=\"0\" bIns=\"0\"");
                Tx(s, 20 + i * 117, 190, 107, 150, Three(all[i]), "spcFirstLastPara=\"1\" wrap=\"square\" tIns=\"0\" bIns=\"0\"");
                Tx(s, 20 + i * 117, 360, 107, 150, Three(all[i]), "wrap=\"square\" tIns=\"0\" bIns=\"0\" anchor=\"b\"");
            }
        });
        Rule("insets", "inner margins: none, usual, large, unequal, negative, wider than the box", d =>
        {
            var s = d.Slide("blank");
            string[] all = [" " + NoInsets, "", " lIns=\"360000\" tIns=\"360000\" rIns=\"360000\" bIns=\"360000\"", " lIns=\"720000\" tIns=\"90000\" rIns=\"0\" bIns=\"180000\"", " lIns=\"-180000\" tIns=\"0\" rIns=\"0\" bIns=\"0\"", " lIns=\"1800000\" tIns=\"0\" rIns=\"1800000\" bIns=\"0\""];
            for (var i = 0; i < all.Length; i++) Tx(s, 40 + i % 3 * 300, 30 + i / 3 * 250, 260, 220, P(Sample, size: 18), "wrap=\"square\"" + all[i]);
        });
        Rule("anchors", "text at the top, middle and bottom, also centered as a block, in boxes it fits and in boxes it does not", d =>
        {
            foreach (var h in new[] { 200.0, 50 })
                foreach (var text in new[] { P(Sample, size: 18), P("Krótki", size: 18) + P("nieco dłuższy", size: 18) })
                {
                    var s = d.Slide("blank");
                    for (var i = 0; i < 6; i++) Tx(s, 40 + i % 3 * 300, 40 + i / 3 * 250, 260, h, text, $"wrap=\"square\" anchor=\"{anchors[i % 3]}\"{(i > 2 ? " anchorCtr=\"1\"" : "")}");
                }
        });
        Rule("alignment", "left, centered, right, justified, distributed; trailing spaces, forced breaks, last lines", d =>
        {
            var s = d.Slide("blank");
            string[] all = ["l", "ctr", "r", "just", "justLow", "dist"];
            for (var i = 0; i < all.Length; i++) Tx(s, 40 + i % 3 * 300, 20 + i / 3 * 260, 260, 240, P(Sample, attrs: $"algn=\"{all[i]}\"", size: 18) + P("Spacje na końcu   \vi podział wiersza", attrs: $"algn=\"{all[i]}\"", size: 18));
        });
        Rule("bullet-indents", "marL / indent pairs: hanging, first line, bullet wider than its room, no room; bullet sizes, colors and fonts", d =>
        {
            const string dot = "<a:buFont typeface=\"Arial\"/><a:buChar char=\"•\"/>", wing = "<a:buFont typeface=\"Wingdings\" pitchFamily=\"2\" charset=\"2\"/>", hang = "marL=\"342900\" indent=\"-342900\"";
            var s = d.Slide("blank");
            (int L, int I)[] pairs = [(342900, -342900), (228600, -228600), (685800, -228600), (0, 0), (457200, 0), (0, 457200), (114300, -114300), (685800, -685800), (457200, 228600)];
            for (var i = 0; i < pairs.Length; i++)
            {
                var attrs = $"marL=\"{pairs[i].L}\" indent=\"{pairs[i].I}\"";
                Tx(s, 20 + i % 3 * 310, 15 + i / 3 * 172, 295, 160, P($"{pairs[i].L} / {pairs[i].I} " + Sample[..60], attrs: attrs, ppr: dot, size: 18) + P("Bez znaku " + Sample[..40], attrs: attrs, ppr: "<a:buNone/>", size: 18));
            }
            s = d.Slide("blank");
            string[] kinds =
            [
                "<a:buSzPct val=\"60000\"/>" + dot, "<a:buSzPct val=\"150000\"/>" + dot, "<a:buSzPts val=\"3000\"/>" + dot, "<a:buClr><a:srgbClr val=\"C00000\"/></a:buClr>" + wing + "<a:buChar char=\"§\"/>", wing + "<a:buChar char=\"ü\"/>",
                "<a:buFont typeface=\"Courier New\"/><a:buChar char=\"o\"/>", "<a:buFont typeface=\"Symbol\" pitchFamily=\"18\" charset=\"2\"/><a:buChar char=\"·\"/>", "<a:buFont typeface=\"Arial\"/><a:buChar char=\"–\"/>", wing + "<a:buChar char=\"Ø\"/>", "<a:buClrTx/><a:buSzTx/><a:buFontTx/><a:buChar char=\"-\"/>",
            ];
            for (var i = 0; i < kinds.Length; i++) Tx(s, 20 + i % 2 * 470, 15 + i / 2 * 100, 450, 90, P($"{{accent2|Pierwsze}} słowo koloruje znak nr {i + 1}", attrs: hang, ppr: kinds[i], size: 20) + P("Drugi wiersz listy", attrs: hang, ppr: kinds[i], size: 14));
        });
        Rule("numbering", "every kind of automatic number, start values, numbering after other levels and after a plain paragraph", d =>
        {
            string[] kinds = ["arabicPeriod", "arabicParenR", "arabicParenBoth", "arabicPlain", "alphaLcPeriod", "alphaUcPeriod", "alphaLcParenR", "alphaUcParenR", "alphaLcParenBoth", "alphaUcParenBoth", "romanLcPeriod", "romanUcPeriod", "romanLcParenR", "romanUcParenR", "romanLcParenBoth", "romanUcParenBoth", "circleNumDbPlain", "circleNumWdBlackPlain"];
            string N(string text, int level = 0, int start = 1, string kind = "arabicPeriod", double size = 16) => P(text, level, $"marL=\"{457200 * (level + 1)}\" indent=\"-457200\"", $"<a:buFont typeface=\"+mj-lt\"/><a:buAutoNum type=\"{kind}\"{(start > 1 ? $" startAt=\"{start}\"" : "")}/>", size);
            var s = d.Slide("blank");
            for (var i = 0; i < kinds.Length; i++) Tx(s, 15 + i % 6 * 156, 15 + i / 6 * 172, 148, 160, string.Concat(Enumerable.Range(1, 5).Select(k => N(k == 1 ? kinds[i] : $"pozycja {k}", 0, i % 6 == 5 ? 8 : 1, kinds[i], 12))));
            s = d.Slide("blank");
            Tx(s, 20, 20, 290, 480, N("jeden") + N("dwa") + N("podpunkt a", 1, 1, "alphaLcParenR") + N("podpunkt b", 1, 1, "alphaLcParenR") + N("trzy") + N("znów a", 1, 1, "alphaLcParenR") + P("zwykły akapit", size: 16) + N("po zwykłym akapicie") + N("następny"));
            Tx(s, 330, 20, 290, 480, N("od pięciu", 0, 5) + N("sześć", 0, 5) + N("siedem", 0, 5) + N("inny początek", 0, 20) + N("dwadzieścia jeden", 0, 20) + N("bez początku") + P("", size: 16) + N("po pustym akapicie") + N("dalej"));
            Tx(s, 640, 20, 290, 480, N("arabskie") + N("arabskie") + N("rzymskie", 0, 1, "romanUcPeriod") + N("rzymskie", 0, 1, "romanUcPeriod") + N("arabskie po rzymskich") + string.Concat(Enumerable.Range(1, 5).Select(_ => N("sto i więcej", 0, 98))));
        });
        Rule("tab-stops", "own stops of all four kinds, default distance, after the last stop, with a bullet, across a wrapped line", d =>
        {
            var s = d.Slide("blank");
            const string stops = "<a:tabLst><a:tab pos=\"1828800\" algn=\"l\"/><a:tab pos=\"4572000\" algn=\"ctr\"/><a:tab pos=\"7315200\" algn=\"r\"/><a:tab pos=\"9144000\" algn=\"dec\"/></a:tabLst>";
            Tx(s, 20, 20, 920, 150, string.Concat(new[] { "Lewy\tLewy tab\tŚrodek\tPrawy\t12,345", "a\tb\tc\td\t1234,5", "Tekst dłuższy niż stop\tdalej\tdalej\tdalej\t0,5" }.Select(t => P(t, ppr: stops, size: 18))));
            Tx(s, 20, 190, 920, 90, P("Bez\twłasnych\tstopów\tco\tcal", size: 18) + P("Odstęp\tdomyślny\tzmieniony\tna\t1,5 cm", attrs: "defTabSz=\"540000\"", size: 18));
            Tx(s, 20, 300, 440, 110, P("Punkt\tz tabulatorem\ti zawinięciem wiersza po tabulatorze", attrs: "marL=\"342900\" indent=\"-342900\"", ppr: "<a:buFont typeface=\"Arial\"/><a:buChar char=\"•\"/>", size: 18));
            Tx(s, 500, 300, 440, 110, P("\tWyśrodkowany\takapit", attrs: "algn=\"ctr\"", size: 18) + P("\tDo prawej\takapit", attrs: "algn=\"r\"", size: 18));
            Tx(s, 20, 430, 920, 80, P("Wcięcie jako stop:\tdalej", attrs: "marL=\"1800000\" indent=\"-1800000\"", size: 18) + P("Krótko:\ttekst zaczyna się na lewym marginesie akapitu i tam wracają następne wiersze, jeśli tekst jest wystarczająco długi", attrs: "marL=\"1800000\" indent=\"-1800000\"", size: 18));
        });
        Rule("wrapping", "where lines break: long words, hyphens, slashes, non-breaking spaces, forced breaks, empty paragraphs of several sizes", d =>
        {
            var s = d.Slide("blank");
            string[] all = ["Konstantynopolitańczykowianeczka jest dłuższa niż pole", "biało-czerwona flaga północno-zachodniego regionu", "ścieżka/do/pliku/w/bardzo/głębokim/folderze/dokumentu.pptx", "sto\u00A0złotych i\u00A0dziesięć groszy w\u00A0kieszeni pana\u00A0Jana", "pierwszy\vdrugi\v\vczwarty po podziale", "https://example.com/bardzo-dlugi-adres?parametr=wartosc&drugi=2", "wyraz    z    wieloma    odstępami    w    środku", "(nawias) [kwadratowy] „cudzysłów” – myślnik — pauza… koniec!", "日本語の文章は単語の間に空白がありません。だから行はどこでも折り返せます。"];
            for (var i = 0; i < all.Length; i++) Tx(s, 40 + i % 3 * 300, 15 + i / 3 * 172, 200, 160, P(all[i], size: 20));
            s = d.Slide("blank");
            Tx(s, 40, 20, 260, 480, P("Przed", size: 18) + P("", size: 18) + P("po 18", size: 18) + P("", size: 40) + P("po 40", size: 18) + P("", size: 8) + P("po 8", size: 18));
            Tx(s, 340, 20, 260, 480, P("Tylko podziały", size: 18) + P("\v\v", size: 24) + P("koniec", size: 18));
            Tx(s, 640, 20, 260, 480, P("Ostatni pusty", size: 18) + P("", size: 32), "wrap=\"square\" anchor=\"b\"");
        });
        Rule("mixed-sizes", "runs of different sizes and fonts in one line, raised and lowered text, their effect on the height of the line", d =>
        {
            var s = d.Slide("blank");
            Tx(s, 40, 20, 880, 120, P(Run("małe ", 12) + Run("duże ", 40) + Run("średnie ", 20) + Run("małe", 12)) + P("Zwykły wiersz pod spodem", size: 18));
            Tx(s, 40, 160, 880, 150, P(Run("Woda H", 28) + Run("2", 28, attrs: "baseline=\"-25000\"") + Run("O i m", 28) + Run("2", 28, attrs: "baseline=\"30000\"") + Run(" oraz x", 28) + Run("wysoko", 28, attrs: "baseline=\"60000\"") + Run(" i nisko", 28, attrs: "baseline=\"-50000\"")) + P("Drugi wiersz", size: 28) + P("Trzeci wiersz", size: 28));
            Tx(s, 40, 330, 880, 180, P(Run("Arial ", 24, inner: Font("Arial")) + Run("Cambria ", 24, inner: Font("Cambria")) + Run("Segoe UI ", 24, inner: Font("Segoe UI")) + Run("Consolas", 24, inner: Font("Consolas"))) + P(Run("Arial sam", 24, inner: Font("Arial"))) + P(Run("Segoe UI samo", 24, inner: Font("Segoe UI"))) + P(Run("Cambria sama", 24, inner: Font("Cambria"))));
        });
        Rule("letter-spacing", "space between letters, kerning on and off, capitals and small capitals, underline and strike styles", d =>
        {
            var s = d.Slide("blank");
            var y = 15.0;
            foreach (var spc in new[] { -300, -150, 0, 100, 300, 600 }) { Tx(s, 20, y, 440, 40, P(Run($"Odstęp {spc / 100.0} pkt między literami", 20, attrs: $"spc=\"{spc}\""))); y += 48; }
            Tx(s, 20, y, 440, 90, P(Run("AVATAR To Wy kerning od 12", 24, attrs: "kern=\"1200\"")) + P(Run("AVATAR To Wy bez kerningu", 24, attrs: "kern=\"0\"")));
            y = 15;
            foreach (var attrs in new[] { "cap=\"all\"", "cap=\"small\"", "u=\"sng\"", "u=\"dbl\"", "u=\"heavy\"", "u=\"dotted\"", "u=\"wavy\"", "u=\"words\"", "strike=\"sngStrike\"", "strike=\"dblStrike\"" }) { Tx(s, 500, y, 440, 40, P(Run("Próbka tekstu gjy " + attrs.Replace("\"", ""), 20, attrs: attrs))); y += 48; }
        });
        Rule("vertical-text", "text turned down, up, stacked and East Asian, by anchor and alignment", d =>
        {
            string[] all = ["vert", "vert270", "wordArtVert", "eaVert", "mongolianVert", "wordArtVertRtl"];
            foreach (var align in new[] { "l", "ctr", "r" })
            {
                var s = d.Slide("blank");
                for (var i = 0; i < 6; i++) Tx(s, 20 + i * 155, 40, 140, 440, P("Tekst pionowy 12", attrs: $"algn=\"{align}\"", size: 20) + P("日本語 " + all[i], attrs: $"algn=\"{align}\"", size: 16), $"vert=\"{all[i]}\" wrap=\"square\" anchor=\"{anchors[i % 3]}\"");
            }
        });
        Rule("columns", "text in two and three columns: how it is divided by the height of the box, distance, right to left order", d =>
        {
            var s = d.Slide("blank");
            var text = string.Concat(Enumerable.Range(1, 6).Select(i => P($"{i}. {Sample}", size: 14)));
            Tx(s, 20, 20, 450, 180, text, "wrap=\"square\" numCol=\"2\"");
            Tx(s, 490, 20, 450, 180, text, "wrap=\"square\" numCol=\"3\" spcCol=\"180000\"");
            Tx(s, 20, 220, 450, 300, text, "wrap=\"square\" numCol=\"2\" spcCol=\"360000\"");
            Tx(s, 490, 220, 450, 120, text, "wrap=\"square\" numCol=\"2\" spcCol=\"360000\"|<a:normAutofit fontScale=\"62500\" lnSpcReduction=\"20000\"/>");
            Tx(s, 490, 360, 450, 160, text, "wrap=\"square\" numCol=\"2\" spcCol=\"360000\" rtlCol=\"1\" anchor=\"b\"");
        });
        Rule("turned-text", "text in turned and flipped shapes, upright text, text turned on its own", d =>
        {
            var s = d.Slide("blank");
            double[] turns = [0, 30, 90, 180, 270, 315];
            (bool H, bool V, double R)[] flips = [(true, false, 0), (false, true, 0), (true, true, 0), (false, true, 90), (true, false, 45), (false, true, 45)];
            for (var i = 0; i < 6; i++)
            {
                Tx(s, 30 + i * 155, 60, 120, 60, P($"Obrót {turns[i]}° i tekst", size: 14), rot: turns[i]);
                Tx(s, 30 + i * 155, 220, 120, 60, P($"Odbicie {(flips[i].H ? "H" : "")}{(flips[i].V ? "V" : "")} {flips[i].R}", size: 14), preset: "homePlate", rot: flips[i].R, flipH: flips[i].H, flipV: flips[i].V);
                Tx(s, 30 + i * 155, 380, 120, 60, P(i < 3 ? $"Pionowo {turns[i + 1]}°" : $"Tekst {turns[i]}°", size: 14), i < 3 ? "wrap=\"square\" upright=\"1\"" : $"rot=\"{(int)(turns[i] * 60000)}\" wrap=\"square\"", rot: i < 3 ? turns[i + 1] : 0);
            }
        });
        Rule("text-areas", "where text goes inside presets: the text rectangle of 24 shapes", d =>
        {
            var s = d.Slide("blank");
            string[] all = ["ellipse", "triangle", "rtTriangle", "diamond", "parallelogram", "trapezoid", "hexagon", "octagon", "plus", "roundRect", "round2SameRect", "snip2DiagRect", "can", "cube", "homePlate", "chevron", "rightArrow", "upArrow", "leftRightArrow", "wedgeEllipseCallout", "cloud", "star5", "heart", "flowChartDocument"];
            for (var i = 0; i < all.Length; i++) Tx(s, 15 + i % 6 * 157, 10 + i / 6 * 131, 145, 118, P(all[i] + " Lorem ipsum dolor sit amet", attrs: "algn=\"ctr\"", size: 11), $"wrap=\"square\" {NoInsets} anchor=\"ctr\"", preset: all[i]);
        });
    }
}
