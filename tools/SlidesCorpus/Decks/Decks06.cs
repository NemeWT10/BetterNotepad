using SlidesCorpus.Xml;
using static SlidesCorpus.Xml.Txt;

namespace SlidesCorpus.Decks;

public static partial class Corpus
{
    private static Deck Long(string name)
    {
        var d = new Deck(name, "Podręcznik obsługi stacji pogodowej", masters: new MasterSpec { Theme = ThemeSpec.Office2023, TitleSize = 32, BodySizes = [22, 18, 16, 14, 14] }) { About = "PL: 150 slides for speed: ten chapters as sections, text, two columns, tables, charts, pictures, shapes; repeated pictures are stored once" };
        string[] chapters = ["Wprowadzenie", "Montaż", "Pierwsze uruchomienie", "Czujniki", "Łączność", "Panel i wykresy", "Alarmy", "Konserwacja", "Rozwiązywanie problemów", "Dodatki"];
        string[] who = ["Użytkownik", "Instalator", "Stacja", "Czujnik wiatru", "Bramka", "Panel", "Administrator", "Zasilacz"], does = ["sprawdza", "zapisuje", "wysyła", "odczytuje", "porównuje", "zeruje", "wyświetla", "potwierdza"];
        string[] what = ["temperaturę powietrza", "stan baterii", "sumę opadów", "kierunek wiatru", "wynik ostatniej kalibracji", "listę urządzeń", "wilgotność gleby", "ciśnienie na poziomie morza"], when = ["co dziesięć minut", "po każdym uruchomieniu", "raz na dobę o północy", "gdy wartość przekroczy próg", "przed wysłaniem raportu", "po naciśnięciu przycisku", "w czasie burzy", "na początku miesiąca"];
        var random = new Random(150);
        string Sentence() => $"{who[random.Next(8)]} {does[random.Next(8)]} {what[random.Next(8)]} {when[random.Next(8)]}";
        var photos = Enumerable.Range(20, 5).Select(i => Art.Landscape(1280, 800, i)).ToArray();
        for (var i = 0; i < 150; i++)
        {
            var chapter = i / 15;
            Slide s;
            string number = $"{chapter + 1}.{i % 15}";
            switch (i % 15)
            {
                case 0:
                    s = d.Slide(i == 0 ? "title" : "secHead");
                    s.Title(i == 0 ? "Podręcznik obsługi stacji pogodowej" : $"{chapter + 1}. {chapters[chapter]}");
                    s.Body(1, i == 0 ? "Wydanie drugie, 150 slajdów" : Sentence() + ".");
                    d.Sections.Add((chapters[chapter], 15));
                    continue;
                case 4 or 11:
                    s = d.Slide("twoObj");
                    s.Title($"{number} {chapters[chapter]}: porównanie");
                    s.Body(1, string.Join('\n', Enumerable.Range(0, 4).Select(_ => Sentence())));
                    s.Body(2, string.Join('\n', Enumerable.Range(0, 4).Select(k => (k > 1 ? "- " : "") + Sentence())));
                    break;
                case 6:
                    s = d.Slide("titleOnly");
                    s.Title($"{number} Zakresy pracy");
                    s.Table(66, 130, new TableSpec([228, 200, 200, 200], 30, "Wielkość|>Minimum|>Maksimum|>Dokładność\n" + string.Join('\n', what.Select(w => $"{w}|>{random.Next(-40, 10)}|>{random.Next(40, 120)}|>±{random.Next(1, 30) / 10.0:0.0}".Replace('.', ',')))) { Size = 14 });
                    break;
                case 8:
                    s = d.Slide("obj");
                    s.Title($"{number} Pomiary w ciągu roku");
                    s.Chart(66, 143.75, 828, 342.6, new ChartSpec(chapter % 3 == 0 ? "col" : chapter % 3 == 1 ? "lineMarkers" : "area", null, ["sty", "lut", "mar", "kwi", "maj", "cze", "lip", "sie", "wrz", "paź", "lis", "gru"], new Series("Stacja A", Enumerable.Range(0, 12).Select(m => Math.Round(8 - 10 * Math.Cos(m * Math.PI / 6) + random.NextDouble() * 3, 1)).ToArray()), new Series("Stacja B", Enumerable.Range(0, 12).Select(m => Math.Round(6 - 9 * Math.Cos(m * Math.PI / 6) + random.NextDouble() * 3, 1)).ToArray())), s.In(1));
                    break;
                case 9:
                    s = d.Slide("picTx");
                    s.Title($"{number} Miejsce montażu");
                    s.PictureIn(1, photos[chapter % 5], "jpg", "Widok ze stacji", "l=\"10000\" r=\"10000\"");
                    s.Body(2, Sentence() + ".\n" + Sentence() + ".");
                    break;
                case 13:
                    s = d.Slide("titleOnly");
                    s.Title($"{number} Kolejność czynności");
                    for (var k = 0; k < 5; k++) s.Shape("homePlate", 66 + k * 166, 190 + k % 2 * 60, 156, 80, P(does[(k + chapter) % 8], attrs: "algn=\"ctr\"", size: 16), new Look { Style = Dml.Style("accent" + ((k + chapter) % 6 + 1)) });
                    break;
                default:
                    s = d.Slide("obj");
                    s.Title($"{number} {who[i % 8]} i {what[(i + chapter) % 8]}");
                    s.Body(1, string.Join('\n', Enumerable.Range(0, 4 + i % 3).Select(k => (k % 3 == 2 ? "- " : "") + Sentence())));
                    break;
            }
            s.Footer("23.12.2026", "Podręcznik, wydanie drugie", true);
            if (i % 10 == 2) s.Notes = Sentence() + ".\n" + Sentence() + ".";
        }
        return d;
    }

    private static Deck Heavy(string name)
    {
        var d = new Deck(name, "Album: dwanaście wielkich zdjęć") { About = "PL: heavy pictures for memory: twelve photos of 6000 x 4000 pixels with grain, one of them on two slides, a slide with small copies of six" };
        var photos = Enumerable.Range(0, 12).Select(i => Art.Landscape(6000, 4000, 40 + i, 10, 89)).ToArray();
        var s = d.Slide("title");
        s.Title("Album wielkich zdjęć");
        s.Body(1, "Każde ma 24 miliony pikseli");
        for (var i = 0; i < 12; i++)
        {
            s = d.Slide("blank");
            // 3:2 photo on a 16:9 slide: cut above and below.
            s.Picture(photos[i], "jpg", 0, 0, 960, 540, $"Zdjęcie {i + 1}", "t=\"7813\" b=\"7812\"");
            s.TextBox(30, 480, 400, 34, P($"Zdjęcie {i + 1}", size: 20, color: "bg1"), Box);
        }
        s = d.Slide("titleOnly");
        s.Title("Sześć małych kopii");
        for (var i = 0; i < 6; i++) s.Picture(photos[i], "jpg", 80 + i % 3 * 275, 130 + i / 3 * 180, 250, 166.7, $"Kopia zdjęcia {i + 1}");
        return d;
    }

    private static Deck WordArt(string name)
    {
        var d = new Deck(name, "WordArt and writing systems", "en-GB") { About = "EN: WordArt: gradient and outlined letters, shadow, glow, reflection, bevel, 24 text warps; right-to-left Arabic and Hebrew, mixed directions, Japanese, Chinese, Korean, vertical East Asian text" };
        var s = d.Slide("title");
        s.Title("WordArt and writing systems");
        s.Body(1, "Letters with effects, letters of the world");

        s = d.Slide("titleOnly");
        s.Title("Letters with effects", box: TopTitle);
        string Big(string t, string fill, string line = "", string effects = "", string more = "") => P(Run(t, 44, true, false, fill, "cap=\"none\" spc=\"0\"", effects + more, line), attrs: "algn=\"ctr\"");
        (string Text, string Body)[] looks =
        [
            ("filled", Big("Gradient", Dml.Grad(90, "0 accent1", "100000 accent2"))), ("outline only", Big("Outline", Dml.NoFill, Dml.Ln(1.5, "accent2"))), ("outline and fill", Big("Both", "accent4", Dml.Ln(1, "accent2"))), ("shadow", Big("Shadow", "accent1", "", Dml.Effects(Dml.Shadow(3, 3, 45)))),
            ("glow", Big("Glow", "bg1", "", Dml.Effects(Dml.Glow(10, "accent6 alpha=60000")))), ("reflection", Big("Mirror", "accent5", "", Dml.Effects(Dml.Reflection()))), ("pattern", Big("Pattern", Dml.Pattern("dkUpDiag", "accent2", "bg1"), Dml.Ln(0.75, "accent2"))), ("transparent", Big("Glass", "accent1 alpha=40000", Dml.Ln(0.5, "accent1"))),
            ("picture", Big("Lake", Dml.Picture(s.Links.Add("image", d.Parts.Media(Art.Landscape(800, 400, 5), "jpg"))))), ("inner shadow", Big("Cut", "bg1 lumMod=85000", "", Dml.Effects(Dml.InnerShadow(3, 2)))),
        ];
        for (var i = 0; i < looks.Length; i++)
        {
            double x = 60 + i % 3 * 285, y = 86 + i / 3 * 108;
            s.TextBox(x, y, 270, 62, looks[i].Body, new Look { BodyAttrs = "wrap=\"square\" rtlCol=\"0\" anchor=\"ctr\"", BodyInner = "<a:noAutofit/>" });
            Label(s, x, y + 66, 270, looks[i].Text, 11);
        }
        s.TextBox(345, 410, 270, 62, Big("Bevel", "accent3"), new Look { BodyAttrs = "wrap=\"square\" rtlCol=\"0\" anchor=\"ctr\"", BodyInner = "<a:noAutofit/><a:scene3d><a:camera prst=\"orthographicFront\"/><a:lightRig rig=\"threePt\" dir=\"t\"/></a:scene3d><a:sp3d><a:bevelT w=\"25400\" h=\"25400\"/></a:sp3d>" });

        string[] warps = ["textNoShape", "textPlain", "textStop", "textTriangle", "textTriangleInverted", "textChevron", "textChevronInverted", "textRingInside", "textRingOutside", "textArchUp", "textArchDown", "textCircle", "textButton", "textArchUpPour", "textCirclePour", "textCurveUp", "textCurveDown", "textWave1", "textWave2", "textInflate", "textDeflate", "textSlantUp", "textFadeRight", "textCascadeUp"];
        for (var page = 0; page < 2; page++)
        {
            s = d.Slide("titleOnly");
            s.Title($"Text warps ({page + 1} of 2)", box: TopTitle);
            for (var i = 0; i < 12; i++)
            {
                var warp = warps[page * 12 + i];
                double x = 60 + i % 4 * 215, y = 84 + i / 4 * 145;
                s.TextBox(x, y, 190, 110, Big("Warped text", "accent" + (i % 6 + 1)), new Look { BodyAttrs = "wrap=\"none\" lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\" rtlCol=\"0\" anchor=\"ctr\"", BodyInner = Dml.Prst(warp, tag: "a:prstTxWarp") + "<a:noAutofit/>", Line = Dml.Ln(0.25, "bg1 lumMod=75000") });
                Label(s, x, y + 114, 190, warp, 10);
            }
        }

        s = d.Slide("obj");
        s.Title(P(Run("مرحبا بالعالم", lang: "ar-SA"), attrs: "algn=\"r\" rtl=\"1\""));
        s.Body(1, string.Concat(new[] { ("هذا عرض تجريبي مكتوب من اليمين إلى اليسار", "ar-SA"), ("يحتوي على أرقام 123 وكلمة PowerPoint في الوسط", "ar-SA"), ("זוהי שורה בעברית", "he-IL"), ("השורה הזאת מכילה גם English באמצע", "he-IL") }.Select((t, i) => P(Run(t.Item1, lang: t.Item2, inner: "<a:cs typeface=\"Arial\"/>"), i == 1 ? 1 : 0, i == 1 ? "marR=\"685800\" algn=\"r\" rtl=\"1\"" : "marR=\"228600\" algn=\"r\" rtl=\"1\""))));

        s = d.Slide("twoObj");
        s.Title(P(Run("日本語・中文・한국어", lang: "ja-JP", inner: "<a:ea typeface=\"Yu Gothic\"/>")));
        string E(string t, string lang, string font) => P(Run(t, lang: lang, inner: $"<a:ea typeface=\"{font}\"/>"));
        s.Body(1, E("これは日本語の長い文章です。行の終わりで句読点がどこに置かれるかを確かめます。", "ja-JP", "Yu Gothic") + E("这是一段中文文字，用来测试换行和标点符号的位置。", "zh-CN", "Microsoft YaHei") + E("한국어 문장은 단어 사이에 공백이 있습니다.", "ko-KR", "Malgun Gothic"));
        s.TextBox(560, 140, 130, 330, P(Run("春の海 ひねもす のたり のたりかな", 24, lang: "ja-JP", inner: "<a:ea typeface=\"Yu Mincho\"/>")), new Look { BodyAttrs = "vert=\"eaVert\" wrap=\"square\" rtlCol=\"0\"", BodyInner = "<a:noAutofit/>", Line = Dml.Ln(1, "accent1") });
        s.TextBox(720, 140, 170, 330, P("Mixed: 2026年12月23日 (水) café naïve Ελληνικά Кириллица ₿ € ½ → ✓ 😀", size: 20), new Look { BodyAttrs = "wrap=\"square\" rtlCol=\"0\"", BodyInner = "<a:noAutofit/>", Line = Dml.Ln(1, "accent2") });
        return d;
    }

    private static Deck Dark(string name)
    {
        string[] night = ["0B1020", "F5F7FF", "1B2440", "C9D2EE", "6C8CFF", "FF7AB6", "3DDBD9", "FFD166", "9B8CFF", "7BE495", "8AB4FF", "C58AF9"], copper = ["17100C", "FFF8F2", "35241B", "EAD8C8", "FF9F6E", "7FD1AE", "FFD166", "F27C8D", "9CC5F2", "C9E265", "FFB38A", "D7A9E3"];
        MasterSpec Look(string title, string[] colors) => new()
        {
            Theme = new ThemeSpec("Nocny", colors, "Segoe UI Semibold", "Segoe UI") { ColorName = title, FontName = "Nocny", Tail = "<a:objectDefaults/><a:extraClrSchemeLst><a:extraClrScheme>" + ThemeXml.ColorScheme("Nocny jasny", ["1B2440", "FFFFFF", "0B1020", "EEF1FB", .. colors[4..]]) + $"<a:clrMap {MasterSpec.Light}/></a:extraClrScheme></a:extraClrSchemeLst>" },
            ColorMap = MasterSpec.Dark, TitleSize = 34, BodySizes = [22, 18, 16, 14, 14], Bullets = ["Arial|•|accent1", "Arial|•|accent2", "Arial|•|accent3", "Arial|•", "Arial|•"], Preserve = title != "Nocny",
            Background = Bg(Dml.GradPath("circle", 20000, 10000, 80000, 90000, "0 bg2", "100000 bg1")),
            Decor = t => { t.Shape("ellipse", 760, -140, 360, 360, "", new Look { Fill = Dml.Solid("accent1 alpha=12000"), Line = Dml.NoLine }); t.Shape("ellipse", 840, -60, 200, 200, "", new Look { Fill = Dml.Solid("accent2 alpha=14000"), Line = Dml.NoLine }); t.Connector(66, 128, 170, 128, Dml.Ln(3, "accent1", cap: "rnd")); },
        };
        var d = new Deck(name, "Ciemny motyw z wariantem", masters: [Look("Nocny", night), Look("Miedziany", copper)]) { About = "PL: dark design: dark color map in the master, theme fonts (Segoe UI), radial background, translucent decorations, chart, table and shapes on dark, a second master as a color variant, extra color scheme in the theme" };
        for (var m = 0; m < 2; m++)
        {
            var s = d.Slide("title", m);
            s.Title(m == 0 ? "Noc nad miastem" : "Ten sam układ, inne kolory");
            s.Body(1, "Obserwacje astronomiczne w mieście");
            s = d.Slide("obj", m);
            s.Title("Co widać gołym okiem");
            s.Body(1, "Księżyc i jego największe morza\nPlanety: Wenus, Jowisz, Mars, Saturn\n- najjaśniejsza po zachodzie jest Wenus\n- Saturn bez pierścieni, te pokaże dopiero luneta\nOkoło stu gwiazd zamiast trzech tysięcy");
            s.Footer("23.12.2026", "Klub obserwatorów", true);
            s = d.Slide("obj", m);
            s.Title("Bezchmurne noce w roku");
            s.Chart(66, 143.75, 828, 342.6, new ChartSpec("col", null, ["sty", "lut", "mar", "kwi", "maj", "cze", "lip", "sie", "wrz", "paź", "lis", "gru"], new Series("2025", [5, 7, 9, 11, 12, 10, 13, 15, 12, 9, 4, 3]), new Series("2026", [4, 8, 11, 10, 14, 12, 12, 17, 11, 8, 5, 4])) { TextColor = "tx1", GapWidth = 70 }, s.In(1));
            s = d.Slide("titleOnly", m);
            s.Title("Sprzęt na początek");
            s.Table(66, 150, new TableSpec([260, 180, 180, 208], 38, "Przyrząd|^Powiększenie|>Cena|Dla kogo\nLornetka 10×50|^10|>420 zł|każdy\nLuneta 70/700|^28–140|>690 zł|dom i balkon\nTeleskop 130/900|^36–180|>1250 zł|działka") { Size = 16 });
            s.Shape("roundRect", 66, 340, 400, 90, P("Najpierw lornetka, potem teleskop", attrs: "algn=\"ctr\"", size: 20), new Look { Fill = Dml.Grad(0, "0 accent1", "100000 accent2"), Line = Dml.NoLine, Effects = Dml.Effects(Dml.Glow(12, "accent1 alpha=35000")) });
            s.Shape("roundRect", 494, 340, 400, 90, P("Kolor tekstu tx1 na bg2", attrs: "algn=\"ctr\"", size: 20, color: "tx1"), new Look { Fill = Dml.Solid("bg2"), Line = Dml.Ln(1, "accent3") });
        }
        return d;
    }

    private static Deck Equations(string name)
    {
        var d = new Deck(name, "Equations for the exam", "en-GB") { About = "EN: twenty equations: fractions, roots, sums, integrals, limits, matrices, cases, accents, aligned systems, chemistry-like scripts; in text and alone, in several sizes and colors of slide" };
        static string T(string t) => Omml.T(t);
        var s = d.Slide("title");
        s.Title("Equations for the exam");
        s.Body(1, "Everything on two slides, then harder ones");
        void Page(string title, params (string Label, string Math, string Plain)[] items)
        {
            var p = d.Slide("titleOnly");
            p.Title(title, box: TopTitle);
            for (var i = 0; i < items.Length; i++)
            {
                double x = 66 + i % 2 * 424, y = 86 + i / 2 * 136;
                Label(p, x, y, 400, items[i].Label, 13, "l");
                p.Equation(x, y + 22, 400, 96, items[i].Math, 24, plain: items[i].Plain);
            }
        }
        string root = Omml.Root(Omml.Sup(T("b"), T("2")) + T("-4ac"));
        Page("Algebra", ("Quadratic formula", T("x=") + Omml.Frac(T("-b±") + root, T("2a")), "x = (−b ± √(b² − 4ac)) / 2a"), ("Binomial theorem", Omml.Sup(Omml.Paren(T("a+b")), T("n")) + T("=") + Omml.Nary("∑", T("k=0"), T("n"), Omml.Paren(Omml.Frac(T("n"), T("k"), "noBar")) + Omml.Sup(T("a"), T("k")) + Omml.Sup(T("b"), T("n-k"))), "(a + b)ⁿ = Σ …"),
            ("Cube root", Omml.Root(T("27"), T("3")) + T("=3"), "∛27 = 3"), ("Absolute value", Omml.Paren(T("x"), "|", "|") + T("=") + Omml.Cases(T("x,  x≥0"), T("-x,  x<0")), "|x| = …"), ("Logarithm", Omml.Func("log", T("ab")) + T("=") + Omml.Func("log", T("a")) + T("+") + Omml.Func("log", T("b")), "log ab = log a + log b"), ("Nested fraction", T("1+") + Omml.Frac(T("1"), T("1+") + Omml.Frac(T("1"), T("1+x"))), "1 + 1/(1 + 1/(1 + x))"));
        Page("Analysis", ("Definition of the derivative", Omml.Sup(T("f"), T("'")) + Omml.Paren(T("x")) + T("=") + Omml.LimLow("lim", T("h→0"), Omml.Frac(T("f") + Omml.Paren(T("x+h")) + T("-f") + Omml.Paren(T("x")), T("h"))), "f′(x) = lim …"), ("Gauss integral", Omml.Nary("∫", T("-∞"), T("∞"), Omml.Sup(T("e"), T("-") + Omml.Sup(T("x"), T("2"))) + T("dx"), "subSup") + T("=") + Omml.Root(T("π")), "∫ e^(−x²) dx = √π"),
            ("Basel problem", Omml.Nary("∑", T("n=1"), T("∞"), Omml.Frac(T("1"), Omml.Sup(T("n"), T("2")))) + T("=") + Omml.Frac(Omml.Sup(T("π"), T("2")), T("6")), "Σ 1/n² = π²/6"), ("Double integral", Omml.Nary("∬", T("D"), "", T("f") + Omml.Paren(T("x,y")) + T("dxdy")), "∬ f(x, y) dx dy"), ("Product", Omml.Nary("∏", T("k=1"), T("n"), T("k")) + T("=n!"), "Π k = n!"), ("Wave equation", Omml.Frac(Omml.Sup(T("∂"), T("2")) + T("u"), T("∂") + Omml.Sup(T("t"), T("2"))) + T("=") + Omml.Sup(T("c"), T("2")) + Omml.Frac(Omml.Sup(T("∂"), T("2")) + T("u"), T("∂") + Omml.Sup(T("x"), T("2"))), "∂²u/∂t² = c² ∂²u/∂x²"));
        Page("Matrices and marks", ("Rotation", T("R=") + Omml.Paren(Omml.Matrix([Omml.Func("cos", T("θ")), T("-") + Omml.Func("sin", T("θ"))], [Omml.Func("sin", T("θ")), Omml.Func("cos", T("θ"))]), "[", "]"), "R = [cos θ …]"), ("Determinant", Omml.Paren(Omml.Matrix([T("a"), T("b")], [T("c"), T("d")]), "|", "|") + T("=ad-bc"), "|a b; c d| = ad − bc"),
            ("Mean and estimate", Omml.Bar(T("x")) + T("=") + Omml.Frac(T("1"), T("n")) + Omml.Nary("∑", T("i=1"), T("n"), Omml.Sub(T("x"), T("i"))) + T(",  ") + Omml.Accent(T("p")) + T("=") + Omml.Frac(T("k"), T("n")), "x̄ = …"), ("System", Omml.Cases(T("2x+y=7"), T("x-3y=-7")), "2x + y = 7, x − 3y = −7"), ("Isotope and scripts", Omml.SubSup(T("C"), T("6"), T("14")) + T("→") + Omml.SubSup(T("N"), T("7"), T("14")) + T("+") + Omml.Sup(T("e"), T("-")), "C → N + e⁻"), ("Vector", Omml.Accent(T("F"), "⃗") + T("=m") + Omml.Accent(T("a"), "⃗"), "F = ma"));
        s = d.Slide("titleOnly");
        s.Title("Large and small", box: TopTitle);
        double top = 90;
        foreach (var size in new[] { 14.0, 20, 32, 54 }) { s.Equation(66, top, 828, size * 1.6 + 10, Omml.Sup(T("e"), T("iπ")) + T("+1=0"), size, plain: "e^(iπ) + 1 = 0"); top += size * 1.6 + 24; }
        return d;
    }

    private static Deck Old(string name)
    {
        var d = new Deck(name, "Zebranie wspólnoty mieszkaniowej", "pl-PL", 720, 540, new MasterSpec
        {
            Theme = ThemeSpec.Office2007, Old = true, TitleAttrs = "algn=\"ctr\"", BodySizes = [32, 28, 24, 20, 20], Bullets = ["Arial|•", "Arial|–", "Arial|•", "Arial|–", "Arial|»"],
            TitleBox = (36, 21.6, 648, 90), BodyBox = (36, 126, 648, 356.4),
        }) { Legacy = true, Authors = ["Autor Testowy", "Test Author"], About = "PL: as PowerPoint 2007 writes it: 4:3, glossy Office 2007 theme with 3-D effects, percent spacing, no extensions of later versions (no creation ids, no p14), old transitions, classic comment, chart, table" };
        var s = d.Slide("title");
        s.Title("Zebranie wspólnoty mieszkaniowej");
        s.Body(1, "ul. Zmyślona 7, 14 marca");
        s.Transition = Transitions.Old("fade");
        s = d.Slide("obj");
        s.Title("Porządek obrad");
        s.Body(1, "Sprawozdanie zarządu\nRemont dachu\n- trzy oferty\n- wybór wykonawcy\nOpłaty na przyszły rok\nWolne wnioski");
        s.Transition = Transitions.Old("wipe dir=\"d\"");
        s.Comments.Add(new Comment(0, "Dodać punkt o rowerowni.", 300, 100, []));
        s = d.Slide("titleOnly");
        s.Title("Oferty na remont dachu");
        s.Table(36, 140, new TableSpec([270, 126, 126, 126], 34, "Firma|^Cena|^Termin|^Gwarancja\nDachy Górne|^84 000 zł|^6 tyg.|^5 lat\nBlacharz i Syn|^79 500 zł|^9 tyg.|^3 lata\nPewny Dach|^91 200 zł|^4 tyg.|^10 lat") { Size = 18 });
        s = d.Slide("obj");
        s.Title("Koszty w ostatnich latach");
        s.Chart(36, 126, 648, 356.4, new ChartSpec("col", null, ["2004", "2005", "2006", "2007"], new Series("Ogrzewanie", [41, 44, 47, 46]), new Series("Woda", [18, 19, 21, 22]), new Series("Remonty", [12, 30, 9, 25])) { Legend = "r" }, s.In(1));
        s = d.Slide("titleOnly");
        s.Title("Style kształtów z 2007 roku");
        for (var i = 0; i < 6; i++)
            for (var r = 0; r < 3; r++) s.Shape("roundRect", 36 + i * 110, 140 + r * 110, 98, 80, P("styl " + (r + 1), attrs: "algn=\"ctr\"", size: 14), new Look { Style = Dml.StyleRef("accent" + (i + 1), r + 1, r + 1, r + 1, r == 1 ? "dk1" : "lt1") });
        s.Notes = "Ten slajd pokazuje połysk i cienie z motywu.";
        return d;
    }

    private static Deck Template(string name)
    {
        var d = new Deck(name, "Szablon firmowy", masters: new MasterSpec { Theme = new ThemeSpec("Firmowy", ["1D1D1B", "FFFFFF", "004B87", "EEF3F8", "004B87", "F39200", "76B82A", "E6332A", "009FE3", "951B81", "004B87", "951B81"], "Verdana", "Verdana"), TitleSize = 28, TitleColor = "tx2", BodySizes = [20, 18, 16, 14, 14], Decor = t => t.Shape("rect", 0, 520, 960, 20, "", new Look { Fill = Dml.Solid("accent1"), Line = Dml.NoLine }) }) { Kind = "potx", About = "PL: template: own theme and layouts, one sample slide" };
        var s = d.Slide("title");
        s.Title("Tytuł prezentacji");
        s.Body(1, "Imię i nazwisko, dział");
        return d;
    }

    private static Deck ShowFile(string name)
    {
        var d = new Deck(name, "Pokaz w holu", masters: new MasterSpec { TitleColor = "accent1" }) { Kind = "ppsx", Show = "<p:showPr loop=\"1\" showNarration=\"1\"><p:kiosk/><p:sldAll/><p:penClr><a:srgbClr val=\"FF0000\"/></p:penClr></p:showPr>", About = "PL: slide show file (.ppsx) set to loop at a kiosk, slides advance by themselves" };
        foreach (var (title, text) in new[] { ("Witamy w naszym domu kultury", "Czynne codziennie od 10 do 20"), ("W tym tygodniu", "Wtorek: warsztaty ceramiczne\nCzwartek: koncert chóru\nSobota: targ książek"), ("Zapisy", "W recepcji i pod numerem 000 000 000") })
        {
            var s = d.Slide(d.Slides.Count == 0 ? "title" : "obj");
            s.Title(title);
            s.Body(1, text);
            s.Transition = Transitions.Old("fade", "slow", 5, false);
        }
        return d;
    }

    private static Deck Macros(string name)
    {
        var d = new Deck(name, "Prezentacja z makrem") { Kind = "pptm", About = "PL: presentation with macros (.pptm): a macro project with one empty procedure that has to survive saving" };
        var s = d.Slide("obj");
        s.Title("Plik z makrem");
        s.Body(1, "Makro nic nie robi\nPo zapisaniu ma zostać w pliku");
        return d;
    }
}
