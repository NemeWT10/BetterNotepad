using SlidesCorpus.Xml;
using static SlidesCorpus.Xml.Txt;

namespace SlidesCorpus.Decks;

public static partial class Corpus
{
    private static Deck TextStress(string name)
    {
        var d = new Deck(name, "Wszystko o tekście") { About = "PL: text stress: shrink on overflow with stored scale, boxes growing with text, columns, vertical text, tabs, line spacing in % and points, before / after, all bullet kinds (character, picture, automatic numbers with start values), hanging indents, super / subscript, capitals, strike, highlight, letter spacing, links of all kinds" };
        var s = d.Slide("title");
        s.Title("Wszystko o tekście");
        s.Body(1, "Zażółć gęślą jaźń – ĄĆĘŁŃÓŚŹŻ");

        s = d.Slide("obj");
        s.Title("Regulamin wypożyczalni w jednym slajdzie");
        s.Body(1, "Sprzęt wypożyczają osoby, które ukończyły osiemnaście lat i okażą dokument ze zdjęciem\nKaucja wynosi 200 zł i jest zwracana w dniu oddania sprzętu\n- gotówką w kasie\n- przelewem w ciągu trzech dni roboczych\nDoba wypożyczenia trwa dwadzieścia cztery godziny od podpisania protokołu\nZa każdą rozpoczętą dobę opóźnienia doliczamy pełną stawkę dzienną\nUszkodzenia należy zgłosić od razu\n- drobne usterki usuwamy na miejscu bez opłat\n- koszt poważnych napraw pokrywa wypożyczający\nSprzętu nie wolno przekazywać innym osobom\nRezerwację można odwołać bezpłatnie do godziny 18 dnia poprzedniego", "<a:bodyPr><a:normAutofit fontScale=\"77500\" lnSpcReduction=\"20000\"/></a:bodyPr>");

        const string plain = "wrap=\"square\" rtlCol=\"0\"";
        s = d.Slide("titleOnly");
        s.Title("Pola rosnące z tekstem i kolumny", box: TopTitle);
        s.TextBox(60, 90, 260, 84.8, Lines("To pole ma wysokość dobraną do tekstu, a szerokość stałą.\nDrugi akapit.", 16), new Look { BodyAttrs = plain, BodyInner = "<a:spAutoFit/>", Line = Dml.Ln(1, "accent1") });
        s.TextBox(60, 200, 160, 26.6, P("Pole bez zawijania", size: 16), new Look { BodyAttrs = "wrap=\"none\" rtlCol=\"0\"", BodyInner = "<a:spAutoFit/>", Line = Dml.Ln(1, "accent2") });
        const string story = "Kolumny w jednym polu działają jak w gazecie: tekst płynie w dół, a gdy skończy się miejsce, przechodzi do następnej kolumny. Program sam dzieli akapity między kolumny, dlatego przy zmianie wysokości pola wiersze układają się na nowo.";
        s.TextBox(360, 90, 540, 180, P(story, attrs: "algn=\"just\"", size: 14) + P("Drugi akapit zaczyna się tam, gdzie skończył się pierwszy. " + story, attrs: "algn=\"just\"", ppr: Before(6), size: 14), new Look { BodyAttrs = plain + " numCol=\"3\" spcCol=\"180000\"", BodyInner = "<a:noAutofit/>", Line = Dml.Ln(1, "accent6") });
        (string, string, string)[] turned = [("W dół", "vert", "accent1"), ("W górę", "vert270", "accent2"), ("STOS", "wordArtVert", "accent4")];
        for (var i = 0; i < 3; i++) s.TextBox(60 + i * 80, 300, 60, 200, P(turned[i].Item1, attrs: "algn=\"ctr\"", size: 20), new Look { BodyAttrs = $"vert=\"{turned[i].Item2}\" {plain} anchor=\"ctr\"", BodyInner = "<a:noAutofit/>", Fill = Dml.Solid(turned[i].Item3 + " lumMod=20000 lumOff=80000") });
        const string tabs = "<a:tabLst><a:tab pos=\"2286000\" algn=\"l\"/><a:tab pos=\"4343400\" algn=\"r\"/><a:tab pos=\"5486400\" algn=\"dec\"/></a:tabLst>";
        s.TextBox(360, 300, 540, 150, string.Concat(new[] { "**Pozycja**\t**Miejsce**\t**Sztuk**\t**Cena**", "Wiosło\tregał A\t12\t89,90", "Kamizelka asekuracyjna\tregał B\t140\t1149,00", "Linka\tszuflada\t7\t5,5" }.Select(t => P(t, ppr: tabs, size: 16))), Box);

        s = d.Slide("titleOnly");
        s.Title("Odstępy", box: TopTitle);
        (string, string)[] spacing = [("80%", LnSpcPct(80)), ("100%", LnSpcPct(100)), ("150%", LnSpcPct(150)), ("dokładnie 16 pkt", LnSpcPts(16)), ("dokładnie 30 pkt", LnSpcPts(30)), ("przed 12 pkt", Before(12)), ("po 18 pkt", After(18)), ("przed 50%", "<a:spcBef><a:spcPct val=\"50000\"/></a:spcBef>")];
        for (var i = 0; i < spacing.Length; i++)
            s.TextBox(60 + i % 4 * 212, 90 + i / 4 * 215, 200, 200, string.Concat(new[] { "**" + spacing[i].Item1 + "**", "Interlinia i odstępy decydują o tym, czy tekst dobrze się czyta.", "Nowy akapit." }.Select(t => P(t, ppr: spacing[i].Item2, size: 16))), new Look { BodyAttrs = plain, BodyInner = "<a:noAutofit/>", Line = Dml.Ln(0.75, "bg1 lumMod=75000") });

        s = d.Slide("titleOnly");
        s.Title("Znaki i numery", box: TopTitle);
        var leaf = $"<a:buBlip><a:blip r:embed=\"{s.Links.Add("image", d.Parts.Media(Art.SvgStandIn("leaf", "2E7D32"), "png"))}\"/></a:buBlip>";
        const string hang = "marL=\"342900\" indent=\"-342900\"", wing = "<a:buFont typeface=\"Wingdings\" pitchFamily=\"2\" charset=\"2\"/>";
        const string num = "marL=\"457200\" indent=\"-457200\"", sub = "marL=\"914400\" indent=\"-457200\"";
        string B(string text, string bullet, string attrs = hang, int level = 0) => P(text, level, attrs, bullet, 18);
        string Auto(string type, int start = 1) => $"<a:buFont typeface=\"+mj-lt\"/><a:buAutoNum type=\"{type}\"{(start > 1 ? $" startAt=\"{start}\"" : "")}/>";
        s.TextBox(60, 90, 270, 390, B("kropka", "<a:buFont typeface=\"Arial\"/><a:buChar char=\"•\"/>") + B("kwadrat", wing + "<a:buChar char=\"§\"/>") + B("ptaszek zielony", $"<a:buClr>{Dml.Clr("#2E7D32")}</a:buClr>{wing}<a:buChar char=\"ü\"/>") + B("strzałka większa", $"<a:buSzPct val=\"130000\"/>{wing}<a:buChar char=\"Ø\"/>") + B("myślnik", "<a:buFont typeface=\"Calibri\"/><a:buChar char=\"–\"/>") + B("obrazek liścia", leaf) + B("obrazek 150%", "<a:buSzPct val=\"150000\"/>" + leaf) + B("bez znaku, ale z wcięciem wiszącym, gdy tekst się zawija", "<a:buNone/>"), Box);
        s.TextBox(345, 90, 270, 390, B("Przygotuj miejsce", Auto("arabicPeriod"), num) + B("Zmierz deski", Auto("arabicPeriod"), num) + B("długość", Auto("alphaLcParenR"), sub, 1) + B("szerokość", Auto("alphaLcParenR"), sub, 1) + B("Przytnij", Auto("arabicPeriod"), num) + B("Rozdział", Auto("romanUcPeriod", 4), num) + B("Rozdział", Auto("romanUcPeriod", 4), num) + B("od dziesięciu", Auto("arabicParenBoth", 10), num) + B("jedenaście", Auto("arabicParenBoth", 10), num), Box);
        s.TextBox(630, 90, 270, 390, B("Wielka litera", Auto("alphaUcPeriod"), num) + B("Wielka litera", Auto("alphaUcPeriod"), num) + B("rzymskie małe", Auto("romanLcParenR"), num) + B("rzymskie małe", Auto("romanLcParenR"), num) + B("w kółku", Auto("circleNumDbPlain"), num) + B("w kółku", Auto("circleNumDbPlain"), num) + B("Zdanie dłuższe niż jeden wiersz, które wraca pod początek tekstu, a nie pod numer", Auto("arabicParenR"), num), Box);

        s = d.Slide("titleOnly");
        s.Title("Formatowanie znaków", box: TopTitle);
        string R(string text, string attrs = "", string inner = "", string? color = null, bool b = false, bool i = false, string? lang = null) => Run(text, 20, b, i, color, attrs, inner, lang: lang);
        string Mark(string hex) => $"<a:highlight><a:srgbClr val=\"{hex}\"/></a:highlight>";
        s.TextBox(60, 90, 840, 400,
            P(R("Zwykły, ") + R("pogrubiony, ", b: true) + R("pochyły, ", i: true) + R("oba naraz, ", b: true, i: true) + R("podkreślony", "u=\"sng\"") + R(", ") + R("podwójnie", "u=\"dbl\"") + R(", ") + R("falą", "u=\"wavy\"") + R(", ") + R("tylko słowa tu", "u=\"words\""))
            + P(R("Wzór H") + R("2", "baseline=\"-25000\"") + R("SO") + R("4", "baseline=\"-25000\"") + R(", pole 25 m") + R("2", "baseline=\"30000\"") + R(", przypis") + R("*)", "baseline=\"30000\""))
            + P(R("wielkie litery, ", "cap=\"all\"") + R("Kapitaliki i Cyfry 123, ", "cap=\"small\"") + R("przekreślone", "strike=\"sngStrike\"") + R(", ") + R("podwójnie przekreślone", "strike=\"dblStrike\""))
            + P(R("Zaznaczone na żółto", inner: Mark("FFFF00")) + R(", ") + R("na zielono", inner: Mark("00FF00")) + R(", kolor ") + R("czerwony", color: "#C00000") + R(", ") + R("z motywu", color: "accent1") + R(", ") + R("z gradientem", color: Dml.Grad(0, "0 accent2", "100000 accent6")))
            + P(R("r o z s t r z e l o n y", "spc=\"300\"") + R(", ") + R("ściśnięty tekst", "spc=\"-100\"") + R(", ") + R("Georgia", inner: Font("Georgia")) + R(", ") + R("Consolas", inner: Font("Consolas")) + R(", ") + R("Times New Roman", inner: Font("Times New Roman")))
            + P(R("English words in a Polish sentence", lang: "en-GB") + R(", ") + R("deutsche Wörter", lang: "de-DE") + R("."))
            + P(R("Rozmiary: ") + string.Concat(new[] { 8, 10, 12, 16, 20, 28, 36, 48 }.Select(z => Run(z + " ", z)))), Box);

        s = d.Slide("obj");
        s.Title("Odnośniki");
        string site = s.LinkTo("https://example.com/"), mail = s.LinkTo("mailto:autor.testowy@example.com?subject=Pytanie"), jump = s.Links.Add("slide", Deck.SlidePart(1));
        string Jump(string to) => $"<a:hlinkClick r:id=\"\" action=\"ppaction://hlinkshowjump?jump={to}\"/>";
        s.Body(1, P($"Strona: [example.com]({site})") + P($"Poczta: [autor.testowy@example.com]({mail})") + P(Run("Przejdź do slajdu 2", inner: $"<a:hlinkClick r:id=\"{jump}\" action=\"ppaction://hlinksldjump\" tooltip=\"Regulamin\"/>")) + P(Run("Następny slajd", inner: Jump("nextslide"))));
        s.Shape("actionButtonForwardNext", 780, 400, 90, 60, "", new Look { Click = Jump("nextslide") });
        s.Shape("roundRect", 560, 400, 190, 60, P("Koniec pokazu", attrs: "algn=\"ctr\"", size: 18), new Look { Click = Jump("endshow") });

        s = d.Slide("vertTx");
        s.Title("Układ z tekstem pionowym");
        s.Body(1, "Pierwszy punkt pisany z góry na dół\nDrugi punkt\n- podpunkt", "<a:bodyPr vert=\"eaVert\"/>");
        s = d.Slide("vertTitleAndTx");
        s.Title("Pionowy tytuł", "<a:bodyPr vert=\"eaVert\"/>");
        s.Body(1, "Cały slajd jest obrócony\nSpotykany w prezentacjach z Azji");
        return d;
    }

    private static Deck Themes(string name)
    {
        var warm = new ThemeSpec("Piekarnia", ["3B2A20", "FFFDF8", "6B3E26", "F6E7D3", "C4682B", "8A9A5B", "D9A441", "7D4F50", "4F7C82", "A3B18A", "9C4A1A", "7A5C61"], "Georgia", "Segoe UI")
        {
            Backgrounds = [Dml.Grad(90, "0 phClr tint=80000", "100000 phClr shade=95000"), Dml.GradPath("circle", 50000, 30000, 50000, 70000, "0 phClr tint=60000", "100000 phClr shade=85000")],
        };
        var cool = new ThemeSpec("Laboratorium", ["10212B", "FFFFFF", "0B4F6C", "E3F2F7", "0B7A9B", "20BF55", "F2A541", "D1495B", "757BC8", "4D908E", "0B7A9B", "6D6875"], "Trebuchet MS", "Verdana");
        var warmLayouts = MasterXml.Usual(960, 540);
        warmLayouts[0] = warmLayouts[0] with
        {
            HideMasterShapes = true, ColorMap = MasterSpec.Dark,
            Background = t => Bg(Dml.Picture(t.Links.Add("image", t.Deck.Parts.Media(Art.Landscape(1600, 900, 5), "jpg")))),
            Decor = t => { t.Shape("rect", 0, 0, 960, 540, "", new Look { Fill = Dml.Solid("#3B2A20 alpha=55000"), Line = Dml.NoLine, Name = "Przyciemnienie" }); t.Shape("ellipse", 40, 400, 110, 110, "", new Look { Fill = Dml.Solid("accent1"), Line = Dml.Ln(3, "accent3"), Name = "Pieczęć" }); },
        };
        warmLayouts[2] = warmLayouts[2] with { Background = _ => Bg(Dml.Solid("accent1")), ColorMap = MasterSpec.Dark, HideMasterShapes = true };
        string One(string attrs, string run) => $"<a:lstStyle><a:lvl1pPr marL=\"0\" indent=\"0\" {attrs}><a:buNone/>{run}</a:lvl1pPr></a:lstStyle>";
        LayoutSpec quote = new(null, "Cytat", "Quote",
            new Holder("body", 13, "Symbol zastępczy tekstu", "Text Placeholder", (150, 150, 660, 170)) { Size = "quarter", BodyPr = "<a:bodyPr anchor=\"ctr\"><a:normAutofit/></a:bodyPr>", List = One("algn=\"ctr\"", "<a:defRPr sz=\"3200\" i=\"1\"><a:latin typeface=\"+mj-lt\"/></a:defRPr>"), Prompt = "Treść cytatu" },
            new Holder("body", 14, "Symbol zastępczy tekstu", "Text Placeholder", (150, 340, 660, 40)) { Size = "quarter", List = One("algn=\"r\"", "<a:defRPr sz=\"1800\"/>"), Prompt = "Autor" })
        {
            Decor = t => t.TextBox(70, 80, 100, 150, P("„", size: 160, color: "accent3"), new Look { BodyAttrs = "wrap=\"square\" lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\" rtlCol=\"0\"", BodyInner = "<a:noAutofit/>", Name = "Cudzysłów" }),
        };
        var d = new Deck(name, "Dwa wzorce w jednym pliku", masters:
        [
            new MasterSpec
            {
                Theme = warm, TitleSize = 38, TitleColor = "tx2", BodySizes = [24, 20, 18, 16, 16], Bullets = ["Wingdings|§|accent1", "Arial|–|accent2", "Arial|•", "Arial|•", "Arial|•"], Background = "<p:bg><p:bgRef idx=\"1002\"><a:schemeClr val=\"bg2\"/></p:bgRef></p:bg>", Layouts = [.. warmLayouts, quote],
                Decor = t => { t.Shape("rect", 0, 0, 24, 540, "", new Look { Fill = Dml.Grad(90, "0 accent1", "100000 accent4"), Line = Dml.NoLine }); t.Picture(Art.Logo("P", "C4682B"), "png", 872, 20, 60, 60, "Znak piekarni"); },
            },
            new MasterSpec { Theme = cool, TitleSize = 32, TitleRun = "b=\"1\" cap=\"small\"", TitleColor = "bg1", TitleBox = (40, 12, 880, 66), BodyBox = (40, 110, 880, 370), BodySizes = [22, 18, 16, 14, 14], Preserve = true, Decor = t => t.Shape("rect", 0, 0, 960, 90, "", new Look { Fill = Dml.Grad(0, "0 accent1", "100000 tx2"), Line = Dml.NoLine }) },
        ]) { About = "PL: two masters with own themes (colors, fonts, background fills), pictures and solid colors behind layouts, bgRef, color map override on layouts and slides, decorations only on one layout, own layout with prompts, slides without master shapes" };
        var s = d.Slide("title");
        s.Title("Piekarnia na rogu");
        s.Body(1, "Plan na nowy sezon");
        s = d.Slide("obj");
        s.Title("Co zmieniamy w ofercie");
        s.Body(1, "Chleb na zakwasie codziennie od szóstej rano\nDrożdżówki z owocami z okolicy\n- maliny i porzeczki latem\n- śliwki i jabłka jesienią\nMniej opakowań, więcej własnych toreb");
        s = d.Slide("Quote");
        s.Body(13, "Dobry chleb potrzebuje czasu, mąki i spokoju.");
        s.Body(14, "Stanisława Wymyślona, piekarka");
        s = d.Slide("secHead");
        s.Title("Liczby");
        s.Body(1, "Ile pieczemy i ile zostaje");
        s = d.Slide("obj");
        s.Title("Wypieki w tygodniu");
        s.Chart(66, 143.75, 828, 342.6, new ChartSpec("col", null, ["Pon.", "Wt.", "Śr.", "Czw.", "Pt.", "Sob."], new Series("Chleby", [180, 170, 175, 190, 260, 340]), new Series("Bułki", [620, 600, 610, 640, 820, 1100])), s.In(1));
        s = d.Slide("titleOnly");
        s.Title("Slajd z odwróconymi kolorami");
        s.ColorMap = MasterSpec.Dark;
        s.TextBox(66, 150, 700, 60, P("Mapa kolorów tylko tego slajdu zamienia tło z tekstem.", size: 20), Box);
        s.Shape("roundRect", 66, 240, 260, 100, P("Tło: bg1", attrs: "algn=\"ctr\"", size: 18, color: "tx1"), new Look { Fill = Dml.Solid("bg1"), Line = Dml.Ln(2, "tx1") });
        s = d.Slide("titleOnly");
        s.HideMasterShapes = true;
        s.Background = Bg(Dml.Grad(45, "0 accent3 lumMod=40000 lumOff=60000", "100000 accent1"));
        s.Title("Bez elementów wzorca, własny gradient");
        s = d.Slide("obj", 1);
        s.Title("Drugi wzorzec: badania mąki");
        s.Body(1, "Próbki pobieramy z każdej dostawy\nMierzymy wilgotność i zawartość glutenu\n- norma wilgotności: do 15%\n- gluten: od 25%\nWyniki trafiają do wspólnego arkusza");
        s = d.Slide("twoObj", 1);
        s.Title("Porównanie dostaw");
        s.Body(1, "Młyn Górny\n- wilgotność 14,1%\n- gluten 27%");
        s.Body(2, "Młyn Dolny\n- wilgotność 14,8%\n- gluten 24%");
        s = d.Slide("titleOnly", 1);
        s.Title("Kolory motywu");
        for (var i = 0; i < 6; i++)
        {
            s.Shape("rect", 40 + i * 148, 140, 130, 90, P("akcent " + (i + 1), attrs: "algn=\"ctr\"", size: 16), new Look { Style = Dml.StyleRef("accent" + (i + 1), 1, 2, 2, "dk1") });
            s.Shape("rect", 40 + i * 148, 260, 130, 90, P("styl 3", attrs: "algn=\"ctr\"", size: 16), new Look { Style = Dml.StyleRef("accent" + (i + 1), 0, 3, 3) });
        }
        return d;
    }
}
