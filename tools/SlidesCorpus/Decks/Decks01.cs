using SlidesCorpus.Xml;
using static SlidesCorpus.Xml.Txt;

namespace SlidesCorpus.Decks;

public static partial class Corpus
{
    private static Deck Thesis(string name)
    {
        var d = new Deck(name, "Bezprzewodowy system monitorowania drgań maszyn", masters: new MasterSpec
        {
            Theme = ThemeSpec.Office2013 with { Name = "Obrona", Colors = ["", "", "1F3A4D", "EEF2F4", "1B6E8C", "D9792B", "5E8C4A", "B23A48", "7A6FA8", "C9A227", "0B6FA4", "6B4C7A"], ColorName = "Obrona", Major = "Calibri", Minor = "Calibri" },
            TitleSize = 36, TitleRun = "b=\"1\"", TitleColor = "tx2",
            Decor = t =>
            {
                t.Shape("rect", 0, 0, 960, 14, "", new Look { Fill = Dml.Solid("accent1"), Line = Dml.NoLine, Name = "Pasek górny" });
                t.Shape("rect", 0, 14, 210, 5, "", new Look { Fill = Dml.Solid("accent2"), Line = Dml.NoLine, Name = "Pasek akcentu" });
            },
        }) { About = "PL: thesis defence: title, agenda, three bullet levels, picture with caption, equation, table, process of shapes, closing; footer and slide numbers" };
        const string footer = "Obrona pracy inżynierskiej";

        var s = d.Slide("title");
        s.Title("Bezprzewodowy system monitorowania drgań maszyn", "<a:bodyPr><a:normAutofit fontScale=\"90000\"/></a:bodyPr>");
        s.Body(1, "Praca dyplomowa inżynierska\nAutor: Jan Przykładowy\nPromotor: dr inż. Anna Wzorcowa", "<a:bodyPr><a:normAutofit/></a:bodyPr>");
        s.Picture(Art.Logo("WE", "1B6E8C"), "png", 60, 40, 76, 76, "Godło wydziału: litery WE w kole");

        s = d.Slide("obj");
        s.Title("Plan prezentacji");
        s.Body(1, "Cel i zakres pracy\nPrzegląd istniejących rozwiązań\nProjekt układu pomiarowego\nOprogramowanie węzła i bramki\nWyniki pomiarów\nWnioski i kierunki dalszych prac");
        s.Footer("23.12.2026", footer, true);
        s.Notes = "Przywitać komisję i przedstawić temat.\nNa plan poświęcić **najwyżej pół minuty**.";

        s = d.Slide("obj");
        s.Title("Cel i zakres pracy");
        s.Body(1, "Zaprojektowanie i wykonanie układu, który wykrywa nietypowe drgania silników\n- Zakres sprzętowy\n-- węzeł pomiarowy zasilany z baterii\n--- pobór prądu w uśpieniu poniżej 10 µA\n--- czas pracy co najmniej dwanaście miesięcy\n-- bramka z łączem Wi-Fi i kartą pamięci\n- Zakres programowy\n-- filtracja sygnału i analiza widma w węźle\n-- panel z wykresami dostępny w przeglądarce\n- Poza zakresem: sterowanie maszyną i automatyczne wyłączanie", "<a:bodyPr><a:normAutofit fontScale=\"85000\" lnSpcReduction=\"10000\"/></a:bodyPr>");
        s.Footer("23.12.2026", footer, true);

        s = d.Slide("twoTxTwoObj");
        s.Title("Przegląd istniejących rozwiązań");
        s.Body(1, "Systemy przewodowe");
        s.Body(2, "Duża dokładność i stałe zasilanie\nKosztowne okablowanie hali\nTrudna rozbudowa o kolejne punkty\nTypowa cena punktu: 2400 zł");
        s.Body(3, "Systemy bezprzewodowe");
        s.Body(4, "Montaż w kilka minut, bez przestoju\nOgraniczony czas pracy baterii\nMniejsza liczba próbek na sekundę\nTypowa cena punktu: 650 zł");
        s.Footer("23.12.2026", footer, true);

        s = d.Slide("titleOnly");
        s.Title("Układ pomiarowy");
        s.Picture(Art.Device(1600, 1000, true), "png", 216, 126, 528, 330, "Schemat: trzy czujniki podłączone do płytki z mikrokontrolerem i anteną", line: Dml.Ln(0.75, "bg1 lumMod=75000"));
        s.TextBox(200, 462, 560, 24, P("**Rysunek 1.** Węzeł pomiarowy: czujniki, mikrokontroler i antena 2,4 GHz", attrs: "algn=\"ctr\"", size: 14), Box);
        s.Footer("23.12.2026", footer, true);
        s.Notes = "Pokazać fizyczny egzemplarz węzła.";

        s = d.Slide("titleOnly");
        s.Title("Wyznaczanie wartości skutecznej drgań");
        s.TextBox(66, 140, 828, 30, P("Z każdego okna pomiarowego o długości *N* próbek węzeł liczy wartość skuteczną prędkości drgań:", size: 20), Box);
        s.Equation(230, 172, 500, 132, Omml.Sub(Omml.T("v"), Omml.Up("RMS")) + Omml.T("=") + Omml.Root(Omml.Frac(Omml.T("1"), Omml.T("N")) + Omml.Nary("∑", Omml.T("i=1"), Omml.T("N"), Omml.SubSup(Omml.T("v"), Omml.T("i"), Omml.T("2")))), 28, plain: "v = √( 1/N · Σ vᵢ² )");
        s.TextBox(66, 322, 828, 30, P("Częstotliwość dominującą wyznacza szybka transformata Fouriera:", size: 20), Box);
        s.Equation(230, 362, 500, 110, Omml.T("X") + Omml.Paren(Omml.T("k")) + Omml.T("=") + Omml.Nary("∑", Omml.T("n=0"), Omml.T("N-1"), Omml.T("x") + Omml.Paren(Omml.T("n")) + Omml.T("·") + Omml.Sup(Omml.T("e"), Omml.T("-j2πkn/N"))), 28, plain: "X(k) = Σ x(n)·e^(−j2πkn/N)");
        s.Footer("23.12.2026", footer, true);

        s = d.Slide("titleOnly");
        s.Title("Wyniki pomiarów na trzech silnikach");
        s.Table(96, 140, new TableSpec([228, 135, 135, 135, 135], 38, """
            Silnik|^Moc [kW]|^RMS [mm/s]|^Widmo [Hz]|^Ocena
            Pompa obiegowa|^2,2|^1,12|^24,7|^dobra
            Wentylator dachowy|^4,0|^2,84|^49,3|^dopuszczalna
            Sprężarka powietrza|^7,5|^7,31|^98,6|^zła
            Przenośnik taśmowy|^3,0|^1,95|^16,4|^dobra
            """) { Size = 18, Cell = (r, c) => c == 4 && r > 0 ? new CellLook { Bold = true, Color = r switch { 3 => "accent4", 2 => "accent2", _ => "accent3" } } : null });
        s.TextBox(96, 350, 768, 60, P("Ocena według klasy I normy ISO 10816-1. Sprężarka wymagała wymiany łożyska, po naprawie wartość spadła do **1,48 mm/s**.", size: 18), Box);
        s.Footer("23.12.2026", footer, true);

        s = d.Slide("titleOnly");
        s.Title("Droga danych od czujnika do użytkownika");
        string[] steps = ["Pomiar\v3200 próbek/s", "Filtr\vi okno Hanna", "Widmo\vFFT 1024", "Radio\v32 bajty", "Panel\vw przeglądarce"];
        for (var i = 0; i < steps.Length; i++)
            s.Shape(i == 0 ? "homePlate" : "chevron", 60 + i * 168, 200, 180, 100, P(steps[i], attrs: "algn=\"ctr\"", size: 16), new Look { Adj = "adj=28000", Fill = Dml.Solid("accent1 lumMod=" + (60000 + i * 10000)), Line = Dml.NoLine });
        s.TextBox(60, 340, 840, 60, Lines("Do bramki trafia tylko wynik analizy, a nie surowe próbki.\nDzięki temu bateria wystarcza na **ponad rok** pracy.", 20), Box);
        s.Footer("23.12.2026", footer, true);

        s = d.Slide("obj");
        s.Title("Wnioski");
        s.Body(1, "Cel pracy został osiągnięty: układ działa nieprzerwanie od czterech miesięcy\nBłąd pomiaru względem przyrządu wzorcowego nie przekracza **3,5%**\nWykryto uszkodzone łożysko, zanim doszło do awarii\n- Dalsze prace\n-- pomiar w trzech osiach jednocześnie\n-- zasilanie z ogniwa termoelektrycznego");
        s.Footer("23.12.2026", footer, true);

        s = d.Slide("secHead");
        s.Title("Dziękuję za uwagę");
        s.Body(1, "Zapraszam do zadawania pytań");
        return d;
    }

    private static readonly string[] Months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

    private static Deck Report(string name)
    {
        var d = new Deck(name, "Annual report 2026 – Northwind Kettles", "en-GB", masters: new MasterSpec { Theme = ThemeSpec.Office2023, TitleSize = 36, BodySizes = [24, 20, 18, 16, 16] })
        {
            About = "EN: company report with charts (column, stacked, bar, line, pie, doughnut, scatter with trend line, area, combined columns and line on two axes), embedded workbooks, charts in placeholders and free, key figures",
        };
        const string footer = "Annual report 2026";
        var s = d.Slide("title");
        s.Title("Annual report 2026");
        s.Body(1, "Northwind Kettles Ltd (invented company)\nManagement presentation");

        s = d.Slide("titleOnly");
        s.Title("The year in four numbers");
        (string, string, string)[] facts = [("£48.2m", "revenue", "+11% on last year"), ("312", "people", "27 more than in January"), ("94%", "on-time delivery", "target was 92%"), ("4.6", "customer rating", "out of 5, 8,140 reviews")];
        for (var i = 0; i < 4; i++)
            s.Shape("roundRect", 66 + i * 212, 160, 192, 210, P(facts[i].Item1, attrs: "algn=\"ctr\"", size: 40, b: true) + P(facts[i].Item2, attrs: "algn=\"ctr\"", size: 18) + P(facts[i].Item3, attrs: "algn=\"ctr\"", ppr: Before(12), size: 12), new Look { Adj = "adj=6000", Fill = Dml.Solid("accent" + (i + 1)), Line = Dml.NoLine });
        s.TextBox(66, 400, 828, 34, P("Figures are unaudited and rounded. The comparison is with the year to December 2025.", size: 14, color: "tx1 lumMod=65000 lumOff=35000"), Box);
        s.Footer("23 December 2026", footer, true);

        s = d.Slide("obj");
        s.Title("Sales grew in every quarter");
        s.Chart(66, 143.75, 828, 342.6, new ChartSpec("col", null, ["Q1", "Q2", "Q3", "Q4"], new Series("2024", [9.1, 9.8, 10.2, 11.4]), new Series("2025", [9.9, 10.6, 10.9, 12.1]), new Series("2026", [11.0, 11.7, 12.0, 13.5])) { AxisTitle = "£ million", Format = "0.0", Labels = "val outEnd", GapWidth = 80 }, s.In(1), "Column chart of quarterly sales for three years");
        s.Footer("23 December 2026", footer, true);

        s = d.Slide("twoObj");
        s.Title("Where the money comes from");
        s.Chart(66, 143.75, 408, 342.6, new ChartSpec("pie", "Revenue by product", ["Kettles", "Toasters", "Mixers", "Spare parts", "Service"], new Series("Share", [46, 22, 17, 9, 6])) { Labels = "percent inEnd", LabelColor = "bg1", Legend = "r", Exploded = 0 }, s.In(1));
        s.Chart(486, 143.75, 408, 342.6, new ChartSpec("doughnut", "Revenue by region", ["Britain", "Germany", "Poland", "France", "Other"], new Series("Share", [38, 21, 18, 12, 11])) { Labels = "percent", LabelColor = "bg1", Legend = "r" }, s.In(2));
        s.Footer("23 December 2026", footer, true);

        s = d.Slide("obj");
        s.Title("Orders and returns month by month");
        s.Chart(66, 143.75, 828, 342.6, new ChartSpec("lineMarkers", null, Months, new Series("Orders (thousand)", [31, 29, 34, 36, 35, 38, 37, 33, 41, 44, 52, 58]), new Series("Returns (thousand)", [2.2, 2.1, 2.0, 2.4, 1.9, 1.8, 1.9, 1.7, 1.8, 1.7, 2.3, 2.6])) { Legend = "t" }, s.In(1));
        s.Footer("23 December 2026", footer, true);

        s = d.Slide("obj");
        s.Title("Margin holds while volume rises");
        s.Chart(66, 143.75, 828, 342.6, new ChartSpec("col", null, Months, new Series("Revenue (£ thousand)", [3410, 3290, 3780, 3890, 3820, 4010, 3990, 3650, 4280, 4520, 4790, 4770]), new Series("Margin", [0.31, 0.305, 0.32, 0.324, 0.318, 0.327, 0.33, 0.321, 0.335, 0.338, 0.329, 0.334]) { Kind = "lineMarkers", Second = true, Color = "accent2" }) { Format = "#,##0", GapWidth = 60 }, s.In(1), "Columns for revenue, a line for margin on a second axis");
        s.Footer("23 December 2026", footer, true);

        s = d.Slide("twoObj");
        s.Title("Customers and costs");
        s.Chart(66, 143.75, 408, 342.6, new ChartSpec("bar", "Complaints by cause", ["Late delivery", "Damaged box", "Wrong item", "Missing manual", "Other"], new Series("Cases", [412, 268, 143, 96, 71])) { Legend = "", Labels = "val outEnd", GapWidth = 50 }, s.In(1));
        s.Chart(486, 143.75, 408, 342.6, new ChartSpec("colStacked", "Costs by type (£m)", ["2023", "2024", "2025", "2026"], new Series("Materials", [14.2, 15.0, 15.9, 17.1]), new Series("People", [8.8, 9.3, 10.1, 11.2]), new Series("Energy", [2.1, 2.9, 2.6, 2.4]), new Series("Transport", [1.9, 2.2, 2.3, 2.6])) { Format = "0", GapWidth = 70 }, s.In(2));
        s.Footer("23 December 2026", footer, true);

        s = d.Slide("titleOnly");
        s.Title("Price against rating");
        s.Chart(66, 130, 560, 350, new ChartSpec("scatter", null, [], new Series("Kettles", [3.9, 4.1, 4.0, 4.4, 4.5, 4.3, 4.7, 4.8]) { X = [19, 24, 27, 35, 42, 45, 59, 72] }, new Series("Toasters", [3.6, 4.0, 4.2, 4.1, 4.5, 4.6]) { X = [22, 29, 34, 41, 55, 68] }) { Min = 3, Max = 5, Format = "0.0", CategoryTitle = "Price in pounds", AxisTitle = "Rating", Trendline = true });
        s.TextBox(650, 150, 250, 200, Lines("**What we learned**\nPeople accept a higher price when the product lasts.\nModels below £25 bring one return in nine.\nNo model above £55 is rated below 4.5.", 18, ppr: After(8)), Box);
        s.Footer("23 December 2026", footer, true);

        s = d.Slide("titleOnly");
        s.Title("Web visits by channel");
        s.Chart(66, 130, 828, 350, new ChartSpec("areaStacked", null, Months, new Series("Search", [120, 118, 131, 140, 138, 150, 149, 141, 160, 171, 190, 204]), new Series("Newsletter", [40, 42, 41, 48, 47, 52, 50, 46, 55, 60, 72, 80]), new Series("Social media", [25, 27, 33, 31, 38, 41, 45, 47, 44, 52, 61, 66])) { Format = "#,##0", AxisTitle = "Thousand visits" });
        s.Footer("23 December 2026", footer, true);

        s = d.Slide("objTx");
        s.Title("Plans for 2027");
        s.Body(1, "Open a warehouse in Poznań\nRelaunch the web shop in four languages\nCut returns below 4%\n- better boxes\n- photo guides in place of manuals");
        s.Body(2, "The board approved the budget on 14 December. Every project has an owner and a review date.");
        s.Footer("23 December 2026", footer, true);
        return d;
    }

    private static Deck Tables(string name)
    {
        var d = new Deck(name, "Tabele w prezentacji") { About = "PL: tables: twelve built-in styles, all parts of a style, merged cells, own borders and diagonals, fills, margins, vertical text, right and centered numbers, a tall table" };
        const string quarter = """
            Oddział|>I kw.|>II kw.|>III kw.|>IV kw.|>Razem
            Lublin|>120,5|>131,0|>128,4|>150,2|>530,1
            Gdańsk|>98,1|>102,7|>140,9|>117,3|>459,0
            Wrocław|>143,8|>139,2|>151,6|>160,4|>595,0
            Łódź|>76,4|>81,9|>79,5|>90,3|>328,1
            Suma|>438,8|>454,8|>500,4|>518,2|>1912,2
            """;
        var s = d.Slide("title");
        s.Title("Tabele w prezentacji");
        s.Body(1, "Style, scalanie, obramowania");

        s = d.Slide("obj");
        s.Title("Sprzedaż w oddziałach (tys. zł)");
        s.Table(66, 143.75, new TableSpec([208, 124, 124, 124, 124, 124], 40, quarter) { Flags = "firstRow lastRow bandRow", Size = 18 }, s.In(1));

        (string Id, string Label)[] styles =
        [
            (TableSpec.Medium2, "Styl pośredni 2 – akcent 1"), (TableSpec.Medium2Accent2, "Styl pośredni 2 – akcent 2"), (TableSpec.Medium2Dark, "Styl pośredni 2"), (TableSpec.PlainGrid, "Bez stylu, siatka"),
            (TableSpec.None, "Bez stylu, bez siatki"), (TableSpec.Light1Accent1, "Styl jasny 1 – akcent 1"), (TableSpec.Light2Accent1, "Styl jasny 2 – akcent 1"), (TableSpec.Light3Accent1, "Styl jasny 3 – akcent 1"),
            (TableSpec.Medium1Accent1, "Styl pośredni 1 – akcent 1"), (TableSpec.Medium3Accent1, "Styl pośredni 3 – akcent 1"), (TableSpec.Medium4Accent1, "Styl pośredni 4 – akcent 1"), (TableSpec.Dark1, "Styl ciemny 1"),
        ];
        for (var page = 0; page < 3; page++)
        {
            s = d.Slide("titleOnly");
            s.Title($"Style wbudowane ({page + 1} z 3)");
            for (var i = 0; i < 4; i++)
            {
                var (id, label) = styles[page * 4 + i];
                double x = 66 + i % 2 * 424, y = 130 + i / 2 * 190;
                Label(s, x, y, 400, label, 12, "l");
                s.Table(x, y + 20, new TableSpec([130, 90, 90, 90], 26, "Miasto|>2024|>2025|>2026\nLublin|>12|>15|>19\nGdańsk|>31|>28|>30\nŁódź|>8|>11|>14\nRazem|>51|>54|>63") { Style = id, Size = 12, Flags = "firstRow lastRow bandRow" });
            }
        }

        s = d.Slide("titleOnly");
        s.Title("Części stylu włączane osobno");
        string[] flags = ["firstRow", "firstCol bandRow", "bandCol", "firstRow lastCol", "lastRow bandRow", "firstRow firstCol lastRow lastCol bandRow"];
        for (var i = 0; i < 6; i++)
        {
            double x = 66 + i % 3 * 284, y = 140 + i / 3 * 180;
            Label(s, x, y, 260, flags[i], 11, "l");
            s.Table(x, y + 20, new TableSpec([80, 60, 60, 60], 26, "Dzień|^A|^B|^C\nPon.|^4|^7|^1\nWt.|^5|^2|^8\nŚr.|^9|^3|^6\nRazem|^18|^12|^15") { Size = 12, Flags = flags[i] });
        }

        s = d.Slide("titleOnly");
        s.Title("Plan tygodnia – komórki scalone");
        s.Table(66, 132, new TableSpec([90, 148, 148, 148, 148, 148], 44, """
            ^Godzina|^Poniedziałek|^Wtorek|^Środa|^Czwartek|^Piątek
            ^8–10|^Analiza matematyczna|<<|^Fizyka\nsala 12|^Lektorat|^Projekt zespołowy
            ^10–12|^Programowanie\nlaboratorium|^Elektronika|^^|^Lektorat|^^
            ^12–14|^^|^Przerwa obiadowa|<<|<<|^^
            ^14–16|^Seminarium|^WF|^Podstawy automatyki|<<|^–
            ^16–18|^Konsultacje i koła naukowe|<<|<<|<<|<<
            """)
        {
            Size = 14, Flags = "firstRow firstCol",
            Cell = (r, c) => (r, c) switch
            {
                (3, 2) => new CellLook { Fill = Dml.Solid("accent4 lumMod=40000 lumOff=60000"), Attrs = "anchor=\"ctr\"" },
                (1, 5) => new CellLook { Fill = Dml.Solid("accent6 lumMod=40000 lumOff=60000"), Attrs = "anchor=\"ctr\"" },
                _ => new CellLook { Attrs = "anchor=\"ctr\"" },
            },
        });
        s.TextBox(66, 420, 828, 30, P("Dwa bloki zajmują kilka godzin naraz, przerwa jest wspólna dla trzech dni.", size: 16), Box);

        s = d.Slide("titleOnly");
        s.Title("Własne obramowania i wypełnienia");
        s.Table(66, 140, new TableSpec([120, 120, 120], 50, "gruba góra|kreski|kropki\nprzekątna|obie przekątne|gradient\ndół podwójny|czerwona lewa|wzór")
        {
            Style = TableSpec.None, Flags = "", Size = 14,
            Cell = (r, c) => (r * 3 + c) switch
            {
                0 => new CellLook { Lines = { ["T"] = Dml.Ln(4.5, "accent1") } },
                1 => new CellLook { Lines = { ["L"] = Dml.Ln(1.5, "tx1", "dash"), ["R"] = Dml.Ln(1.5, "tx1", "dash"), ["T"] = Dml.Ln(1.5, "tx1", "dash"), ["B"] = Dml.Ln(1.5, "tx1", "dash") } },
                2 => new CellLook { Lines = { ["B"] = Dml.Ln(2.25, "accent2", "sysDot"), ["R"] = Dml.Ln(2.25, "accent2", "sysDot") } },
                3 => new CellLook { Lines = { ["TlToBr"] = Dml.Ln(1, "tx1") } },
                4 => new CellLook { Lines = { ["TlToBr"] = Dml.Ln(1, "accent5"), ["BlToTr"] = Dml.Ln(1, "accent5") } },
                5 => new CellLook { Fill = Dml.Grad(90, "0 accent1 lumMod=20000 lumOff=80000", "100000 accent1") },
                6 => new CellLook { Lines = { ["B"] = Dml.Ln(3, "tx1", compound: "dbl") } },
                7 => new CellLook { Lines = { ["L"] = Dml.Ln(3, "#C00000") } },
                _ => new CellLook { Fill = Dml.Pattern("ltUpDiag", "accent6", "bg1") },
            },
        });
        s.Table(500, 140, new TableSpec([44, 110, 110, 110], 50, """
            ^Kwartały|^Plan|^Wykonanie|^Różnica
            ^^|>100|>112|>{#2E7D32|+12}
            ^^|>120|>109|>{#C00000|−11}
            """)
        {
            Style = TableSpec.PlainGrid, Flags = "firstRow", Size = 16,
            Cell = (r, c) => c == 0 ? new CellLook { Attrs = "vert=\"vert270\" anchor=\"ctr\"", Fill = Dml.Solid("bg2") } : new CellLook { Attrs = r == 0 ? "anchor=\"b\"" : r == 1 ? "anchor=\"ctr\"" : "marL=\"0\" marR=\"254000\" marT=\"127000\" marB=\"0\"" },
        });
        s.TextBox(66, 330, 828, 90, Lines("Komórki po lewej mają własne linie, po prawej pierwsza kolumna jest pisana od dołu do góry.\nOstatni wiersz prawej tabeli ma zmienione marginesy wewnętrzne.", 16, ppr: After(6)), Box);

        s = d.Slide("titleOnly");
        s.Title("Dużo wierszy i zawijany tekst", box: (66, 14, 828, 60));
        s.Table(66, 78, new TableSpec([40, 190, 408, 100, 90], 22, """
            >Lp.|Zadanie|Opis|Termin|>Koszt
            >1|Zakup czujników|Dwadzieścia sztuk wraz z obudowami, dostawa w dwóch partiach|10.01.2027|>3 200,00
            >2|Montaż w hali A|Osiem punktów pomiarowych, prace po godzinach, konieczny podnośnik i osoba z uprawnieniami|15.01.2027|>1 850,00
            >3|Montaż w hali B|Dwanaście punktów|22.01.2027|>2 400,00
            >4|Uruchomienie bramki|Konfiguracja sieci i kopii zapasowej|25.01.2027|>900,00
            >5|Szkolenie|Dwie grupy po sześć osób, materiały drukowane|29.01.2027|>1 200,00
            >6|Okres próbny|Cztery tygodnie obserwacji, raport co tydzień, poprawki progów alarmowych po każdym raporcie|26.02.2027|>0,00
            >7|Odbiór|Protokół podpisany przez obie strony|01.03.2027|>0,00
            >8|Serwis|Przegląd co pół roku przez dwa lata|01.03.2029|>4 000,00
            Razem|<<|<<|<<|>13 550,00
            """) { Size = 12, Style = TableSpec.Medium2Accent6, Flags = "firstRow lastRow bandRow", Heights = { [2] = 38, [6] = 38 } });
        return d;
    }
}
