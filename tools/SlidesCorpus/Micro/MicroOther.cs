using SlidesCorpus.Xml;
using static SlidesCorpus.Xml.Txt;

namespace SlidesCorpus.Decks;

public static partial class Corpus
{
    private static string Level(int n, string attrs, double size, string color, string more = "") => $"<a:lvl{n}pPr {attrs}>{more}<a:defRPr sz=\"{(int)(size * 100)}\">{Dml.Solid(color)}</a:defRPr></a:lvl{n}pPr>";

    private static string Bg(string fill) => $"<p:bg><p:bgPr>{fill}<a:effectLst/></p:bgPr></p:bg>";

    private static void AddOtherRules()
    {
        // A layout whose placeholders share types and differ by index, over a master with its own styles.
        LayoutSpec own = new(null, "Dwa teksty własne", "Two own texts",
            new Holder("title", null, "Tytuł", "Title", (66, 20, 828, 60)) { List = $"<a:lstStyle>{Level(1, "algn=\"r\"", 30, "accent1")}</a:lstStyle>" },
            new Holder("body", 13, "Symbol zastępczy tekstu", "Text Placeholder", (66, 100, 400, 170)) { Size = "quarter", List = $"<a:lstStyle>{Level(1, "marL=\"0\" indent=\"0\"", 26, "accent2", "<a:buNone/>")}{Level(2, "marL=\"457200\" indent=\"-228600\"", 14, "accent4")}</a:lstStyle>", Prompt = "Duży tekst" },
            new Holder("body", 14, "Symbol zastępczy tekstu", "Text Placeholder", (494, 100, 400, 170)) { Size = "quarter", BodyPr = "<a:bodyPr anchor=\"b\"><a:noAutofit/></a:bodyPr>", List = $"<a:lstStyle>{Level(1, "algn=\"r\"", 16, "accent3")}</a:lstStyle>" },
            new Holder("", 15, "Symbol zastępczy zawartości", "Content Placeholder", (66, 290, 400, 190)) { Size = "quarter" },
            new Holder("pic", 16, "Symbol zastępczy obrazu", "Picture Placeholder", (494, 290, 400, 190)) { Size = "quarter" });
        var master = new MasterSpec { Theme = ThemeSpec.Office2013 with { Major = "Arial", Minor = "Arial" }, Layouts = [.. MasterXml.Usual(960, 540), own], BodySizes = [22, 20, 18, 16, 14], Bullets = ["Arial|•|accent1", "Arial|–|accent2", "Wingdings|§|accent3", "Arial|•", "Arial|»"], BodyColor = "tx2" };
        Rule("inherit-by-index", "slide placeholders find theirs in the layout by idx, those of the layout theirs in the master by type; what the slide, layout and master each set", d =>
        {
            var s = d.Slide("Two own texts");
            s.Title("Tytuł: rozmiar i kolor z układu, do prawej");
            s.Body(13, "Indeks 13: 26 pkt bez znaku\n- drugi poziom 14 pkt\n-- trzeci poziom z wzorca");
            s.Body(14, "Indeks 14: 16 pkt, do prawej, na dole\n- drugi poziom z wzorca");
            s.Body(15, "Zawartość: wszystko z wzorca\n- poziom 2\n-- poziom 3\n--- poziom 4");
            s.PictureIn(16, Art.Landscape(800, 380, 2), "jpg", "Widok na jezioro");
            s = d.Slide("Two own texts");
            s.Title("Slajd zmienia to, co ustalił układ");
            s.Body(13, P("Przesunięty i mniejszy", size: 14) + P("Kolor z układu, drugi poziom", 1), box: (66, 300, 300, 100));
            s.Body(14, P("lstStyle slajdu: 24 pkt, zielony") + P("drugi poziom", 1), "<a:bodyPr anchor=\"t\"/>", list: $"<a:lstStyle>{Level(1, "algn=\"ctr\"", 24, "accent6")}</a:lstStyle>");
        }, master: master);
        Rule("level-styles", "nine levels of the body style, paragraphs that override indent, bullet and size, otherStyle for shapes, defaults for text boxes", d =>
        {
            var s = d.Slide("obj");
            s.Title("Dziewięć poziomów");
            s.Body(1, string.Concat(Enumerable.Range(0, 9).Select(i => P($"Poziom {i + 1}", i))), box: (66, 120, 400, 380));
            s.TextBox(500, 120, 400, 180, string.Concat(Enumerable.Range(0, 5).Select(i => P($"Pole tekstowe, poziom {i + 1}", i))), Box);
            s.Shape("rect", 500, 320, 400, 170, string.Concat(Enumerable.Range(0, 5).Select(i => P($"Kształt, poziom {i + 1}", i))));
            s = d.Slide("obj");
            s.Title("Akapity ze zmianami");
            s.Body(1, P("Zwykły pierwszy poziom") + P("Bez znaku", ppr: "<a:buNone/>") + P("Bez znaku i bez wcięcia", attrs: "marL=\"0\" indent=\"0\"", ppr: "<a:buNone/>") + P("Drugi poziom w rozmiarze 30", 1, size: 30) + P("Trzeci poziom wyśrodkowany", 2, "algn=\"ctr\"") + P("Numer w miejscu znaku", 1, ppr: "<a:buFont typeface=\"+mj-lt\"/><a:buAutoNum type=\"arabicPeriod\"/>") + P("Większe wcięcie", attrs: "marL=\"1800000\""));
        }, master: master);
        Rule("empty-placeholders", "empty placeholders show no prompt in a show or export; a placeholder without text, an empty footer", d =>
        {
            var s = d.Slide("twoObj");
            s.Title("");
            s.Body(1, "Tylko lewa strona ma tekst");
            s.Body(2, "");
            s = d.Slide("obj");
            s.Title("Bez treści");
            s.Footer(null, "", true);
        }, master: master);
        Rule("table-row-heights", "rows grow with their text and never shrink below the height given: sizes, margins, several paragraphs, joined rows", d =>
        {
            var s = d.Slide("blank");
            s.Table(20, 20, new TableSpec([110, 110, 110, 110], 20, "20 pkt|10|12|14\n20 pkt|16|18|20\n20 pkt|24|28|32\n20 pkt|dwa\\nakapity|zawijany tekst w wąskiej kolumnie|x") { Cell = (r, c) => new CellLook { Size = r == 3 || c == 0 ? 12 : new[] { 10, 12, 14, 16, 18, 20, 24, 28, 32 }[r * 3 + c - 1] } });
            s.Table(500, 20, new TableSpec([140, 140, 140], 30, "bez marginesów|duże marginesy|zwykłe\n^^|a|b\nrazem|<<|c\npionowo|x|y")
            {
                Size = 14, Heights = { [1] = 60 },
                Cell = (r, c) => new CellLook { Attrs = (r, c) switch { (0, 0) => "marL=\"0\" marR=\"0\" marT=\"0\" marB=\"0\"", (0, 1) => "marL=\"254000\" marR=\"254000\" marT=\"254000\" marB=\"254000\"", (3, 0) => "vert=\"vert270\"", (1, 1) => "anchor=\"ctr\"", (1, 2) => "anchor=\"b\"", _ => "" } },
            });
            s.Table(20, 340, new TableSpec([200, 200, 200, 200], 120, "góra|środek|dół|dwa wiersze\\ntekstu") { Size = 14, Flags = "", Style = TableSpec.PlainGrid, Cell = (_, c) => new CellLook { Attrs = c switch { 1 => "anchor=\"ctr\"", 2 => "anchor=\"b\"", 3 => "anchor=\"ctr\" anchorCtr=\"1\"", _ => "" } } });
        });
        Rule("table-borders", "which line wins where two cells meet, lines without fill, thick lines at corners, borders of joined cells", d =>
        {
            var s = d.Slide("blank");
            static Dictionary<string, string> All(string line) => new() { ["L"] = line, ["R"] = line, ["T"] = line, ["B"] = line };
            s.Table(40, 40, new TableSpec([140, 140, 140], 60, "A1 prawa niebieska|B1 lewa czerwona|C1\nA2 dół gruby|B2 góra zielona|C2 bez linii\nA3|B3|C3")
            {
                Style = TableSpec.PlainGrid, Flags = "", Size = 12,
                Cell = (r, c) => (r, c) switch
                {
                    (0, 0) => new CellLook { Lines = { ["R"] = Dml.Ln(4, "#0070C0") } }, (0, 1) => new CellLook { Lines = { ["L"] = Dml.Ln(4, "#C00000"), ["B"] = Dml.Ln(4, "#7030A0") } }, (1, 1) => new CellLook { Lines = { ["T"] = Dml.Ln(4, "#00B050") } },
                    (1, 0) => new CellLook { Lines = { ["B"] = Dml.Ln(8, "tx1") } }, (1, 2) => new CellLook { Lines = All("<a:ln w=\"12700\"><a:noFill/></a:ln>") }, _ => null,
                },
            });
            s.Table(520, 40, new TableSpec([130, 130, 130], 60, "scalone 2×2|<<|x\n^^|<<|y\nz|scalone|<<")
            {
                Style = TableSpec.None, Flags = "", Size = 12,
                Cell = (r, c) => r < 2 && c < 2 ? new CellLook { Lines = All(Dml.Ln(3, "accent2")), Fill = Dml.Solid("accent2 lumMod=20000 lumOff=80000") } : r == 2 && c > 0 ? new CellLook { Lines = { ["B"] = Dml.Ln(2, "accent1", "dash") } } : null,
            });
        });
        Rule("group-transforms", "members of scaled, turned and flipped groups; text in them keeps its size; groups in groups, a line in a group", d =>
        {
            var s = d.Slide("blank");
            void Members()
            {
                Tx(s, 0, 0, 100, 40, P("Tekst 12", size: 12));
                s.Shape("homePlate", 0, 50, 60, 30, "", new Look { Rot = 20 });
                s.Connector(70, 50, 100, 80, Dml.Ln(2, "accent2", tail: "triangle"));
            }
            (double X, double Y, double W, double H, double R, bool Fh, bool Fv)[] all = [(30, 30, 100, 80, 0, false, false), (180, 30, 200, 160, 0, false, false), (430, 30, 200, 80, 0, false, false), (700, 30, 50, 40, 0, false, false), (800, 40, 100, 80, 45, false, false), (30, 240, 100, 80, 0, true, false), (180, 240, 100, 80, 0, false, true), (330, 240, 200, 80, 90, true, false), (580, 240, 200, 80, 30, false, true)];
            foreach (var g in all) s.Group(g.X, g.Y, g.W, g.H, Members, (0, 0, 100, 80), g.R, g.Fh, g.Fv);
            s.Group(30, 380, 300, 130, () => s.Group(0, 0, 100, 100, Members, (0, 0, 100, 80), 90), (0, 0, 200, 130), 15);
            s.Group(420, 380, 200, 130, () => { Members(); s.Group(120, 0, 100, 80, Members, (0, 0, 100, 80), 0, true); }, (0, 0, 220, 80), 0, true);
        });
        Rule("theme-colors", "scheme colors with lumMod, lumOff, tint, shade, satMod, hueMod, alpha, gray, comp, inv in several orders; the other kinds of color", d =>
        {
            var s = d.Slide("blank");
            string[] rows = ["", " lumMod=75000", " lumMod=50000", " lumMod=60000 lumOff=40000", " lumMod=40000 lumOff=60000", " lumMod=20000 lumOff=80000", " tint=50000", " tint=20000", " shade=50000", " shade=80000 satMod=150000", " satMod=30000", " satMod=200000", " hueOff=3600000", " hueMod=50000", " lumOff=20000", " satOff=-40000", " alpha=50000", " gray", " comp", " inv"];
            string[] colors = ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "tx2", "bg2", "#336699"];
            for (var r = 0; r < rows.Length; r++)
            {
                Label(s, 10, 8 + r * 26, 170, rows[r].Length == 0 ? "bez zmian" : rows[r].Trim(), 10, "l");
                for (var c = 0; c < colors.Length; c++) s.Shape("rect", 185 + c * 84, 6 + r * 26, 80, 22, "", new Look { Fill = Dml.Solid(colors[c] + rows[r]), Line = Dml.NoLine });
            }
            s = d.Slide("blank");
            string[] others = ["prst:cornflowerBlue", "prst:darkOliveGreen", "sys:windowText", "sys:window", "hsl:14400000,100000,50000", "hsl:0,50000,40000", "sc:100000,0,0", "sc:50000,50000,50000", "sc:21586,21586,21586"];
            for (var i = 0; i < others.Length; i++) { s.Shape("rect", 40 + i % 3 * 300, 40 + i / 3 * 150, 240, 80, "", new Look { Fill = Dml.Solid(others[i]) }); Label(s, 40 + i % 3 * 300, 124 + i / 3 * 150, 240, others[i], 12); }
        });
        Rule("gradients", "angle on shapes that are not square with scaled on and off, flips and turns with and without rotWithShape, two stops at one place, paths", d =>
        {
            var s = d.Slide("blank");
            double[] angles = [0, 45, 90, 135, 180, 270];
            string[] paths = ["circle", "rect", "shape"];
            for (var i = 0; i < 6; i++)
            {
                var fill = Dml.Grad(angles[i], "0 #C00000", "50000 #FFFF00", "100000 #0070C0");
                var x = 20 + i * 156;
                s.Shape("rect", x, 20, 140, 60, "", new Look { Fill = fill, Line = Dml.NoLine });
                s.Shape("rect", x, 95, 140, 60, "", new Look { Fill = fill.Replace("scaled=\"0\"", "scaled=\"1\""), Line = Dml.NoLine });
                s.Shape("rect", x, 185, 140, 60, "", new Look { Fill = fill, Line = Dml.NoLine, Rot = 30, FlipH = i % 2 == 1 });
                s.Shape("rect", x, 285, 140, 60, "", new Look { Fill = fill.Replace("rotWithShape=\"1\"", "rotWithShape=\"0\""), Line = Dml.NoLine, Rot = 30 });
                s.Shape(i < 3 ? "rect" : "ellipse", x, 385, 140, 110, "", new Look { Fill = i % 2 == 0 ? Dml.GradPath(paths[i % 3], 50000, 50000, 50000, 50000, "0 #FFFFFF", "40000 #FFC000", "40000 #C00000", "100000 #400000") : Dml.GradPath(paths[i % 3], 0, 0, 100000, 100000, "0 #FFFFFF", "100000 #0070C0"), Line = Dml.NoLine });
            }
        });
        Rule("picture-crop", "crop on each side, crop beyond the picture, crop with turn and flip, fill rectangle inside and outside, tiles by scale and alignment", d =>
        {
            var s = d.Slide("blank");
            var photo = Art.City(600, 400, 3);
            string[] crops = ["", "l=\"25000\"", "t=\"25000\" b=\"25000\"", "l=\"10000\" t=\"20000\" r=\"30000\" b=\"40000\"", "l=\"-20000\" t=\"-20000\" r=\"-20000\" b=\"-20000\"", "l=\"50000\" r=\"-10000\""];
            var rid = s.Links.Add("image", d.Parts.Media(Art.Tile("D6EAF8", "1F618D"), "png"));
            var plain = Dml.Picture(rid);
            string[] fills = [plain, plain.Replace("<a:fillRect/>", "<a:fillRect l=\"20000\" t=\"20000\" r=\"20000\" b=\"20000\"/>"), plain.Replace("<a:fillRect/>", "<a:fillRect l=\"-20000\" t=\"-20000\" r=\"-20000\" b=\"-20000\"/>"), Dml.Picture(rid, "tx=\"0\" ty=\"0\" sx=\"100000\" sy=\"100000\" flip=\"none\" algn=\"tl\""), Dml.Picture(rid, "tx=\"127000\" ty=\"127000\" sx=\"50000\" sy=\"50000\" flip=\"x\" algn=\"ctr\""), Dml.Picture(rid, "tx=\"0\" ty=\"0\" sx=\"50000\" sy=\"50000\" flip=\"y\" algn=\"br\"")];
            for (var i = 0; i < 6; i++)
            {
                s.Picture(photo, "png", 20 + i * 156, 20, 140, 93, null, crops[i], line: Frame);
                s.Picture(photo, "png", 20 + i * 156, 170, 140, 93, null, crops[i], rot: 30, flipH: i % 2 == 0, line: Frame);
                s.Shape("rect", 20 + i * 156, 340, 140, 150, "", new Look { Fill = fills[i], Line = Frame });
            }
        });
        Rule("backgrounds", "bgRef 1001 to 1003 with colors; solid, gradient, pattern and picture on the slide, under a shape of the master", d =>
        {
            Slide Named(string text) { var s = d.Slide("titleOnly"); s.Title(text); return s; }
            foreach (var idx in new[] { 1001, 1002, 1003 }) foreach (var c in new[] { "bg1", "accent1" }) Named($"bgRef {idx}, {c}").Background = $"<p:bg><p:bgRef idx=\"{idx}\">{Dml.Clr(c)}</p:bgRef></p:bg>";
            Named("Kolor").Background = Bg(Dml.Solid("accent4 lumMod=40000 lumOff=60000"));
            Named("Gradient").Background = Bg(Dml.Grad(45, "0 accent5 lumMod=20000 lumOff=80000", "100000 accent5"));
            Named("Deseń").Background = Bg(Dml.Pattern("dotGrid", "accent6", "bg1"));
            var p = Named("Obraz");
            p.Background = Bg(Dml.Picture(p.Links.Add("image", d.Parts.Media(Art.Landscape(1280, 720, 6), "jpg"))));
            Named("Bez kształtów wzorca").HideMasterShapes = true;
        }, master: new MasterSpec { Decor = t => t.Shape("rect", 0, 500, 960, 40, "", new Look { Fill = Dml.Solid("accent2"), Line = Dml.NoLine }) });
    
        Rule("effects-base", "three plain shapes, the first with three paragraphs: PowerPoint adds every animation, transition and style to copies of it (ref\\effects)", d =>
        {
            var s = d.Slide("blank");
            s.Shape("rect", 80, 120, 360, 200, P("Pierwszy akapit", size: 24) + P("Drugi akapit", size: 24) + P("Podpunkt", 1, size: 20), new Look { Name = "Tekst" });
            s.Shape("ellipse", 520, 120, 160, 120, "", new Look { Name = "Owal", Style = Dml.Style("accent2") });
            s.Shape("roundRect", 720, 120, 160, 120, "", new Look { Name = "Ramka", Style = Dml.Style("accent6") });
        });
        Rule("layout-change", "slides to give another layout: untouched, moved and resized body, comparison with four texts, picture placeholder, table in a placeholder, one with footers (ref\\behaviour)", d =>
        {
            var s = d.Slide("obj"); s.Title("Nietknięty"); s.Body(1, "Pierwszy punkt\n- podpunkt");
            s = d.Slide("obj"); s.Title("Przesunięta treść"); s.Body(1, "Przesunięta i zwężona ręcznie\nDrugi punkt", box: (300, 200, 400, 150));
            s = d.Slide("twoTxTwoObj"); s.Title("Porównanie"); s.Body(1, "Nagłówek lewy"); s.Body(2, "Treść lewa"); s.Body(3, "Nagłówek prawy"); s.Body(4, "Treść prawa");
            s = d.Slide("twoTxTwoObj"); s.Title("Porównanie częściowo puste"); s.Body(1, "Nagłówek lewy"); s.Body(2, "Treść lewa"); s.Body(3, ""); s.Body(4, "");
            s = d.Slide("picTx"); s.Title("Obraz"); s.PictureIn(1, Art.Landscape(600, 474, 6), "jpg", "Jezioro"); s.Body(2, "Podpis obrazu");
            s = d.Slide("obj"); s.Title("Tabela w miejscu treści"); s.Table(66, 143.75, new TableSpec([414, 414], 30, "A|B\n1|2"), s.In(1));
            s = d.Slide("obj"); s.Title("Ze stopką"); s.Body(1, "Data, stopka i numer"); s.Footer("23.12.2026", "Stopka testowa", true);
            s = d.Slide("titleOnly"); s.Title("Tytuł przesunięty i pole tekstowe", box: (200, 60, 600, 80)); s.TextBox(100, 300, 300, 40, P("Zwykłe pole tekstowe"), Box);
        });
        // The names carry the preset (and its adjust values): the reference script reads the sites by name.
        Rule("connection-sites", "all 187 presets, 160 x 90 pt, for the connection sites as PowerPoint numbers them (ref: sites.json); the last slide with changed adjust values", d =>
        {
            Slide? s = null;
            for (var i = 0; i < AllPresets.Length; i++)
            {
                if (i % 20 == 0) s = d.Slide("blank");
                s!.Shape(AllPresets[i], 25 + i % 5 * 187, 15 + i % 20 / 5 * 130, 160, 90, "", new Look { Name = AllPresets[i], Style = Dml.Style("accent" + (i % 6 + 1)) });
                Label(s, 25 + i % 5 * 187, 108 + i % 20 / 5 * 130, 160, AllPresets[i], 8);
            }
            (string, string)[] changed =
            [
                ("rightArrow", "adj1=80000;adj2=90000"), ("upArrow", "adj1=30000;adj2=80000"), ("bentUpArrow", "adj1=15000;adj2=35000;adj3=40000"), ("leftRightArrow", "adj1=30000;adj2=80000"), ("chord", "adj1=1800000;adj2=12600000"), ("corner", "adj1=30000;adj2=80000"), ("halfFrame", "adj1=20000;adj2=60000"),
                ("ribbon", "adj1=30000;adj2=70000"), ("ribbon2", "adj1=30000;adj2=30000"), ("wedgeRectCallout", "adj1=60000;adj2=-70000"), ("wedgeEllipseCallout", "adj1=-70000;adj2=20000"), ("borderCallout1", "adj1=50000;adj2=100000;adj3=120000;adj4=130000"), ("triangle", "adj=20000"), ("parallelogram", "adj=60000"),
                ("trapezoid", "adj=60000"), ("hexagon", "adj=45000;vf=115470"), ("pie", "adj1=1800000;adj2=14400000"), ("blockArc", "adj1=12600000;adj2=1800000;adj3=15000"), ("cube", "adj=50000"), ("can", "adj=50000"), ("leftBrace", "adj1=20000;adj2=25000"), ("wave", "adj1=20000;adj2=8000"), ("star5", "adj=40000;hf=105146;vf=110557"), ("round2SameRect", "adj1=50000;adj2=20000"), ("diagStripe", "adj=20000"),
            ];
            for (var i = 0; i < changed.Length; i++)
            {
                if (i % 20 == 0) s = d.Slide("blank");
                s!.Shape(changed[i].Item1, 25 + i % 5 * 187, 15 + i % 20 / 5 * 130, 160, 90, "", new Look { Name = $"{changed[i].Item1};{changed[i].Item2}", Adj = changed[i].Item2 });
            }
        });
    }

    private static readonly string[] AllPresets = """
        line lineInv triangle rtTriangle rect diamond parallelogram trapezoid nonIsoscelesTrapezoid pentagon hexagon heptagon octagon decagon dodecagon star4 star5 star6 star7 star8 star10 star12 star16 star24 star32
        roundRect round1Rect round2SameRect round2DiagRect snipRoundRect snip1Rect snip2SameRect snip2DiagRect plaque ellipse teardrop homePlate chevron pieWedge pie blockArc donut noSmoking
        rightArrow leftArrow upArrow downArrow stripedRightArrow notchedRightArrow bentUpArrow leftRightArrow upDownArrow leftUpArrow leftRightUpArrow quadArrow leftArrowCallout rightArrowCallout upArrowCallout downArrowCallout leftRightArrowCallout upDownArrowCallout quadArrowCallout
        bentArrow uturnArrow circularArrow leftCircularArrow leftRightCircularArrow curvedRightArrow curvedLeftArrow curvedUpArrow curvedDownArrow swooshArrow cube can lightningBolt heart sun moon smileyFace irregularSeal1 irregularSeal2 foldedCorner bevel frame halfFrame corner diagStripe chord arc
        leftBracket rightBracket leftBrace rightBrace bracketPair bracePair straightConnector1 bentConnector2 bentConnector3 bentConnector4 bentConnector5 curvedConnector2 curvedConnector3 curvedConnector4 curvedConnector5
        callout1 callout2 callout3 accentCallout1 accentCallout2 accentCallout3 borderCallout1 borderCallout2 borderCallout3 accentBorderCallout1 accentBorderCallout2 accentBorderCallout3 wedgeRectCallout wedgeRoundRectCallout wedgeEllipseCallout cloudCallout cloud
        ribbon ribbon2 ellipseRibbon ellipseRibbon2 leftRightRibbon verticalScroll horizontalScroll wave doubleWave plus flowChartProcess flowChartDecision flowChartInputOutput flowChartPredefinedProcess flowChartInternalStorage flowChartDocument flowChartMultidocument flowChartTerminator flowChartPreparation flowChartManualInput flowChartManualOperation flowChartConnector
        flowChartPunchedCard flowChartPunchedTape flowChartSummingJunction flowChartOr flowChartCollate flowChartSort flowChartExtract flowChartMerge flowChartOfflineStorage flowChartOnlineStorage flowChartMagneticTape flowChartMagneticDisk flowChartMagneticDrum flowChartDisplay flowChartDelay flowChartAlternateProcess flowChartOffpageConnector
        actionButtonBlank actionButtonHome actionButtonHelp actionButtonInformation actionButtonForwardNext actionButtonBackPrevious actionButtonEnd actionButtonBeginning actionButtonReturn actionButtonDocument actionButtonSound actionButtonMovie
        gear6 gear9 funnel mathPlus mathMinus mathMultiply mathDivide mathEqual mathNotEqual cornerTabs squareTabs plaqueTabs chartX chartStar chartPlus
        """.Split([' ', '\n', '\r'], StringSplitOptions.RemoveEmptyEntries);
}
