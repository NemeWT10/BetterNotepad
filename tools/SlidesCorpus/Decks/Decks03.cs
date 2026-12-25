using SlidesCorpus.Xml;
using static SlidesCorpus.Xml.Txt;

namespace SlidesCorpus.Decks;

public static partial class Corpus
{
    private static readonly (double, double, double, double) TopTitle = (66, 14, 828, 56);

    private static Deck Pictures(string name)
    {
        var d = new Deck(name, "Wyprawa nad jeziora") { About = "PL: pictures: crop, crop to shape, rotation, flips, recolor (grayscale, duotone, brightness, black and white), transparency, borders, shadows, png with alpha, jpg, svg with png stand-in, picture placeholder, a large photo filling the slide" };
        byte[] morning = Art.Landscape(1600, 1000, 4), evening = Art.Landscape(1600, 1000, 5), noon = Art.Landscape(1600, 1000, 6), night = Art.Landscape(1600, 1000, 7);

        var s = d.Slide("title");
        s.Picture(Art.Landscape(3840, 2160, 9, 3), "jpg", 0, 0, 960, 540, "Panorama jeziora i gór o zachodzie słońca");
        s.Shape("rect", 0, 330, 960, 210, "", new Look { Fill = Dml.Grad(90, "0 #000000 alpha=0", "100000 #000000 alpha=80000"), Line = Dml.NoLine });
        s.Title("{bg1|Wyprawa nad jeziora}", box: (60, 360, 840, 90));
        s.Body(1, "{bg1|Relacja z siedmiu dni, czerwiec 2026}", box: (60, 455, 840, 40));

        s = d.Slide("picTx");
        s.Title("Pierwszy poranek");
        s.PictureIn(1, morning, "jpg", "Mgła nad wodą o świcie", "l=\"10397\" r=\"10397\"");
        s.Body(2, "Obóz rozbiliśmy na wschodnim brzegu. Mgła utrzymywała się do dziewiątej, a woda była zupełnie gładka.\nTego dnia przepłynęliśmy jedenaście kilometrów.");

        s = d.Slide("titleOnly");
        s.Title("Kadrowanie", box: TopTitle);
        (string Text, string Crop, string Shape, string Adj)[] crops = [("całe zdjęcie", "", "rect", ""), ("przycięte boki", "l=\"25000\" r=\"25000\"", "rect", ""), ("przycięty dół", "b=\"40000\"", "rect", ""), ("do elipsy", "l=\"18750\" r=\"18750\"", "ellipse", ""), ("zaokrąglone rogi", "", "roundRect", "adj=12000"), ("do gwiazdy", "l=\"18750\" r=\"18750\"", "star5", "adj=25000;hf=105146;vf=110557"), ("do sześciokąta", "l=\"10000\" r=\"10000\"", "hexagon", "adj=25000;vf=115470"), ("do chmury", "", "cloud", "")];
        for (var i = 0; i < 8; i++)
        {
            // The box keeps the proportions of what is left of the 16:10 picture.
            double part = i == 1 ? 0.5 : i is 3 or 5 ? 0.625 : i == 6 ? 0.8 : 1, high = i == 2 ? 0.6 : 1, w = 200 * part, h = 125 * high, x = 60 + i % 4 * 215, y = 90 + i / 4 * 215;
            s.Picture(evening, "jpg", x + (200 - w) / 2, y + (125 - h) / 2, w, h, null, crops[i].Crop, crops[i].Shape, crops[i].Adj);
            Label(s, x, y + 135, 200, crops[i].Text, 12);
        }

        s = d.Slide("titleOnly");
        s.Title("Kolor i przezroczystość", box: TopTitle);
        (string, string)[] colors =
        [
            ("oryginał", ""), ("skala szarości", "<a:grayscl/>"), ("czerń i biel", "<a:biLevel thresh=\"50000\"/>"), ("jasność +30%", "<a:lum bright=\"30000\"/>"), ("kontrast −40%", "<a:lum contrast=\"-40000\"/>"),
            ("dwa kolory: niebieski", $"<a:duotone>{Dml.Clr("prst:black")}{Dml.Clr("accent1 tint=45000 satMod=400000")}</a:duotone>"), ("sepia", $"<a:duotone>{Dml.Clr("prst:black")}{Dml.Clr("#D9C3A5 tint=50000 satMod=180000")}</a:duotone>"), ("wyblakłe", "<a:lum bright=\"70000\" contrast=\"-70000\"/>"), ("przezroczystość 50%", "<a:alphaModFix amt=\"50000\"/>"), ("przezroczystość 80%", "<a:alphaModFix amt=\"20000\"/>"),
        ];
        s.Shape("rect", 40, 270, 880, 110, "", new Look { Fill = Dml.Pattern("lgCheck", "bg1 lumMod=75000", "bg1"), Line = Dml.NoLine });
        for (var i = 0; i < colors.Length; i++)
        {
            double x = 50 + i % 5 * 175, y = 90 + i / 5 * 190;
            s.Picture(noon, "jpg", x, y, 160, 100, null, blip: colors[i].Item2);
            Label(s, x, y + 112, 160, colors[i].Item1, 11);
        }

        s = d.Slide("titleOnly");
        s.Title("Ramki, cienie i obroty", box: TopTitle);
        s.Picture(night, "jpg", 70, 100, 220, 137.5, "Noc nad jeziorem", line: Dml.Ln(8, "bg1", join: "miter"), effects: Dml.Effects(Dml.Shadow(8, 4, 90, "prst:black alpha=45000", "t")), rot: 352);
        s.Picture(morning, "jpg", 370, 100, 220, 137.5, null, line: Dml.Ln(3, "accent2", "sysDash"));
        s.Picture(evening, "jpg", 670, 100, 220, 137.5, null, geometry: "roundRect", adj: "adj=8594", effects: Dml.Effects(Dml.Reflection(0.5, 38000, 0, 28000)));
        s.Picture(noon, "jpg", 90, 320, 220, 137.5, null, flipH: true);
        s.Picture(noon, "jpg", 370, 320, 220, 137.5, null, flipV: true, line: Dml.Ln(1, "tx1"));
        s.Picture(noon, "jpg", 690, 320, 180, 112.5, null, effects: Dml.Effects(Dml.SoftEdge(9)), rot: 90);

        s = d.Slide("titleOnly");
        s.Title("Logo, ikony, przezroczyste PNG", box: TopTitle);
        s.Shape("rect", 60, 100, 840, 170, "", new Look { Fill = Dml.Grad(0, "0 accent1", "100000 accent6"), Line = Dml.NoLine });
        s.Picture(Art.Logo("JZ", "C0392B"), "png", 90, 115, 140, 140, "Znak wyprawy");
        s.Picture(Art.Glow(600, 400, "FFF176"), "png", 300, 110, 225, 150, "Poświata");
        s.Picture(Art.Logo("7", "2C3E50"), "png", 600, 115, 140, 140, null, blip: "<a:alphaModFix amt=\"60000\"/>");
        string[] kinds = ["leaf", "chart", "clock"], tints = ["2E7D32", "1565C0", "EF6C00"];
        for (var i = 0; i < 3; i++) s.Picture(Art.SvgStandIn(kinds[i], tints[i]), "png", 120 + i * 260, 310, 110, 110, "Grafika " + kinds[i], svg: Art.Svg(kinds[i], tints[i]), name: "Grafika " + (i + 1));
        foreach (var (x, text) in new[] { (95, "Trasa bez śmieci"), (355, "41 km na wodzie"), (615, "7 dni, 6 noclegów") }) s.TextBox(x, 430, 160, 30, P(text, attrs: "algn=\"ctr\"", size: 16), Box);

        s = d.Slide("twoObj");
        s.Title("Miasto na koniec");
        s.Picture(Art.City(1200, 900, 12), "png", 66, 143.75, 408, 306, "Rysunek miasta o zmierzchu");
        s.Body(2, "Ostatni nocleg w mieście\nPociąg powrotny o 6:42\nW przyszłym roku płyniemy w górę rzeki");
        return d;
    }

    private static Deck SmartArts(string name)
    {
        var d = new Deck(name, "Diagrams for the training day", "en-GB") { About = "EN: SmartArt with data, layout, style, colors and drawing parts: basic block list, basic process, hierarchy of three levels, basic cycle; free on the slide and in a content placeholder" };
        var s = d.Slide("title");
        s.Title("Diagrams for the training day");
        s.Body(1, "Four kinds of SmartArt");
        s = d.Slide("obj");
        s.Title("What we cover");
        s.SmartArt(66, 143.75, 828, 342.6, new SmartArtSpec("list", new("Safety rules"), new("Tools and parts"), new("Reading a drawing"), new("Assembly"), new("Testing"), new("Paperwork")) { TextSize = 40 }, s.In(1));
        s = d.Slide("titleOnly");
        s.Title("From order to delivery");
        s.SmartArt(66, 170, 828, 220, new SmartArtSpec("process", new("Order"), new("Check stock"), new("Build"), new("Test"), new("Ship")) { TextSize = 25 });
        s.TextBox(66, 410, 828, 40, P("Every step has one person who signs for it.", size: 18), Box);
        s = d.Slide("titleOnly");
        s.Title("Who answers for what");
        s.SmartArt(66, 130, 828, 350, new SmartArtSpec("hierarchy", new Node("Plant manager", new Node("Production", new Node("Line A"), new Node("Line B")), new Node("Quality", new Node("Laboratory")), new Node("Logistics", new Node("Store"), new Node("Transport")))) { TextSize = 27 });
        s = d.Slide("titleOnly");
        s.Title("Improve, again and again");
        s.SmartArt(180, 125, 600, 365, new SmartArtSpec("cycle", new("Plan"), new("Do"), new("Check"), new("Act"), new("Share")) { TextSize = 25 });
        s = d.Slide("twoObj");
        s.Title("Diagram beside text");
        s.SmartArt(66, 143.75, 408, 342.6, new SmartArtSpec("cycle", new("Listen"), new("Try"), new("Correct")) { TextSize = 29 }, s.In(1));
        s.Body(2, "Short rounds work better than one long lesson\n- twenty minutes of theory\n- forty minutes of practice\nQuestions are welcome at any time");
        return d;
    }

    private static Deck FourByThree(string name)
    {
        var d = new Deck(name, "Szkolenie z pierwszej pomocy", "pl-PL", 720, 540) { About = "PL: 4:3 slide (720 x 540): bullets, table, picture, numbered steps, footers" };
        const string footer = "Szkolenie BHP", day = "23.12.2026";
        var s = d.Slide("title");
        s.Title("Szkolenie z pierwszej pomocy");
        s.Body(1, "Dla pracowników biura, dwie godziny");
        s = d.Slide("obj");
        s.Title("Zanim podejdziesz");
        s.Body(1, "Sprawdź, czy jest bezpiecznie\nZałóż rękawiczki z apteczki\nPoproś kogoś o wezwanie pomocy\n- numer alarmowy 112\n- podaj adres, piętro i liczbę osób\nNie rozłączaj się pierwszy");
        s.Footer(day, footer, true);
        s = d.Slide("obj");
        s.Title("Kolejne kroki");
        s.Body(1, string.Concat(new[] { "Oceń przytomność: zapytaj i potrząśnij za ramię", "Udrożnij drogi oddechowe", "Sprawdzaj oddech przez dziesięć sekund", "Brak oddechu: trzydzieści uciśnięć i dwa wdechy", "Użyj defibrylatora, gdy tylko będzie dostępny" }.Select(t => P(t, attrs: "marL=\"514350\" indent=\"-514350\"", ppr: "<a:buFont typeface=\"+mj-lt\"/><a:buAutoNum type=\"arabicPeriod\"/>"))));
        s.Footer(day, footer, true);
        s = d.Slide("titleOnly");
        s.Title("Co jest w apteczce");
        s.Table(49.5, 140, new TableSpec([300, 120, 201], 32, "Wyposażenie|^Sztuk|Termin ważności\nBandaż elastyczny|^4|05.2029\nKompresy jałowe|^10|11.2028\nRękawiczki nitrylowe|^20|01.2030\nKoc ratunkowy|^2|bez terminu\nPlastry w rolce|^1|08.2027") { Size = 16 });
        s.Footer(day, footer, true);
        s = d.Slide("twoObj");
        s.Title("Gdzie szukać pomocy");
        s.Body(1, "Apteczka: kuchnia na pierwszym piętrze\nDefibrylator: recepcja, obok windy\nPunkt zbiórki: parking od północy");
        s.Picture(Art.City(900, 1000, 8), "png", 380, 150, 280, 311, "Budynek i parking");
        s.Footer(day, footer, true);
        return d;
    }

    private static Deck Portrait(string name)
    {
        // A4 paper held upright.
        var d = new Deck(name, "Spring market poster and programme", "en-GB", 595.3, 841.9) { About = "EN: portrait custom size (595.3 x 841.9 pt = A4): poster with large type and a turned star, programme table, bullets" };
        var s = d.Slide("blank");
        s.Background = Bg(Dml.Grad(90, "0 #FFF3C4", "60000 #FFFFFF", "100000 #C8E6C9"));
        s.Picture(Art.Landscape(1200, 700, 6), "jpg", 0, 0, 595.3, 347.3, "Fields in the morning sun");
        s.TextBox(40, 370, 515, 150, P("SPRING", attrs: "algn=\"ctr\"", ppr: LnSpcPct(80), size: 80, b: true, color: "accent6") + P("market", attrs: "algn=\"ctr\"", ppr: LnSpcPct(80), size: 60, color: "accent2"), Box);
        s.TextBox(40, 560, 515, 120, Lines("Saturday, 24 April, 9 am – 4 pm\nOld School Square\nPlants, honey, bread, music", 24, attrs: "algn=\"ctr\""), Box);
        s.Shape("star12", 420, 680, 140, 140, P("free entry", attrs: "algn=\"ctr\"", size: 20, b: true), new Look { Style = Dml.Style("accent2"), Rot = 12 });
        s = d.Slide("titleOnly");
        s.Title("Programme");
        s.Table(41, 210, new TableSpec([90, 260, 163], 44, "Time|What|Where\n9:00|Opening, brass band|Main stage\n10:00|How to graft an apple tree|Garden tent\n11:30|Bread baking for children|School kitchen\n13:00|Lunch and folk songs|Square\n14:30|Plant swap|Garden tent\n16:00|Prize draw|Main stage") { Size = 18, Style = TableSpec.Medium2Accent6 });
        s = d.Slide("obj");
        s.Title("Good to know");
        s.Body(1, "Parking behind the library\nDogs on a lead are welcome\nPay in cash or by card\nIn case of rain we move to the gym");
        return d;
    }
}
