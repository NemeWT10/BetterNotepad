using SlidesCorpus.Xml;
using static SlidesCorpus.Xml.Txt;

namespace SlidesCorpus.Decks;

public static partial class Corpus
{
    private static readonly (string Pl, string[] Presets)[] PresetPages =
    [
        ("Prostokąty i figury podstawowe", ["rect", "roundRect", "snip1Rect", "snip2SameRect", "snip2DiagRect", "snipRoundRect", "round1Rect", "round2SameRect", "round2DiagRect", "ellipse", "triangle", "rtTriangle", "parallelogram", "trapezoid", "diamond", "pentagon", "hexagon", "heptagon", "octagon", "decagon", "dodecagon", "pie", "chord", "teardrop", "frame", "halfFrame", "corner", "diagStripe"]),
        ("Figury podstawowe – ciąg dalszy", ["plus", "plaque", "can", "cube", "bevel", "donut", "noSmoking", "blockArc", "foldedCorner", "smileyFace", "heart", "lightningBolt", "sun", "moon", "cloud", "arc", "bracketPair", "bracePair", "leftBracket", "rightBracket", "leftBrace", "rightBrace", "mathPlus", "mathMinus", "mathMultiply", "mathDivide", "mathEqual", "mathNotEqual"]),
        ("Strzałki blokowe", ["rightArrow", "leftArrow", "upArrow", "downArrow", "leftRightArrow", "upDownArrow", "quadArrow", "leftRightUpArrow", "bentArrow", "uturnArrow", "leftUpArrow", "bentUpArrow", "curvedRightArrow", "curvedLeftArrow", "curvedUpArrow", "curvedDownArrow", "stripedRightArrow", "notchedRightArrow", "homePlate", "chevron", "rightArrowCallout", "downArrowCallout", "leftArrowCallout", "upArrowCallout", "leftRightArrowCallout", "quadArrowCallout", "circularArrow", "swooshArrow"]),
        ("Schemat blokowy", ["flowChartProcess", "flowChartAlternateProcess", "flowChartDecision", "flowChartInputOutput", "flowChartPredefinedProcess", "flowChartInternalStorage", "flowChartDocument", "flowChartMultidocument", "flowChartTerminator", "flowChartPreparation", "flowChartManualInput", "flowChartManualOperation", "flowChartConnector", "flowChartOffpageConnector", "flowChartPunchedCard", "flowChartPunchedTape", "flowChartSummingJunction", "flowChartOr", "flowChartCollate", "flowChartSort", "flowChartExtract", "flowChartMerge", "flowChartOnlineStorage", "flowChartDelay", "flowChartMagneticTape", "flowChartMagneticDisk", "flowChartMagneticDrum", "flowChartDisplay"]),
        ("Gwiazdy, wstęgi, objaśnienia i przyciski", ["irregularSeal1", "irregularSeal2", "star4", "star5", "star6", "star7", "star8", "star12", "star16", "star24", "ribbon2", "ribbon", "ellipseRibbon2", "ellipseRibbon", "verticalScroll", "horizontalScroll", "wave", "doubleWave", "wedgeRectCallout", "wedgeRoundRectCallout", "wedgeEllipseCallout", "cloudCallout", "borderCallout1", "accentCallout2", "actionButtonHome", "actionButtonForwardNext", "actionButtonInformation", "actionButtonReturn"]),
    ];

    private static Deck Shapes(string name)
    {
        var d = new Deck(name, "Galeria kształtów") { About = "PL: shapes: 140 presets, adjust values, gradients (linear, radial, rectangular), patterns, picture and tiled fills, transparency, shadows, glow, reflection, soft edges, 3-D bevel, dash, compound, cap, join and arrow styles, own geometry" };
        var s = d.Slide("title");
        s.Title("Galeria kształtów");
        s.Body(1, "Figury, wypełnienia, linie i efekty");
        foreach (var (title, presets) in PresetPages)
        {
            s = d.Slide("titleOnly");
            s.Title(title, box: (66, 14, 828, 56));
            for (var i = 0; i < presets.Length; i++)
            {
                double x = 60 + i % 7 * 122, y = 80 + i / 7 * 112;
                var open = presets[i] is "arc" or "bracketPair" or "bracePair" or "leftBracket" or "rightBracket" or "leftBrace" or "rightBrace";
                s.Shape(presets[i], x + 14, y, 80, 64, "", open ? new Look { Style = Dml.Style(line: true), Line = Dml.Ln(2, "accent1") } : new Look { Style = Dml.Style("accent" + (i % 6 + 1)) });
                Label(s, x - 6, y + 74, 120, presets[i], 9);
            }
        }

        s = d.Slide("titleOnly");
        s.Title("Wartości dopasowania", box: (66, 14, 828, 56));
        (string, string[])[] adjusted =
        [
            ("roundRect", ["adj=0", "adj=10000", "adj=30000", "adj=50000"]), ("rightArrow", ["adj1=20000;adj2=50000", "adj1=80000;adj2=50000", "adj1=50000;adj2=100000", "adj1=50000;adj2=20000"]),
            ("star5", ["adj=5000;hf=105146;vf=110557", "adj=15000;hf=105146;vf=110557", "adj=30000;hf=105146;vf=110557", "adj=45000;hf=105146;vf=110557"]), ("wedgeRoundRectCallout", ["adj1=-60000;adj2=80000;adj3=16667", "adj1=70000;adj2=-60000;adj3=16667", "adj1=0;adj2=110000;adj3=30000", "adj1=-90000;adj2=0;adj3=5000"]),
            ("pie", ["adj1=0;adj2=5400000", "adj1=2700000;adj2=18900000", "adj1=10800000;adj2=0", "adj1=16200000;adj2=10800000"]), ("trapezoid", ["adj=0", "adj=25000", "adj=50000", "adj=62500"]),
        ];
        for (var r = 0; r < adjusted.Length; r++)
            for (var c = 0; c < 4; c++)
            {
                double x = 80 + r % 2 * 430 + c * 100, y = 90 + r / 2 * 146;
                s.Shape(adjusted[r].Item1, x, y, 80, 64, "", new Look { Adj = adjusted[r].Item2[c], Style = Dml.Style("accent" + (r + 1)) });
                Label(s, x - 8, y + 84, 96, adjusted[r].Item2[c].Replace(";hf=105146;vf=110557", "").Replace(";", " "), 8);
            }

        s = d.Slide("titleOnly");
        s.Title("Wypełnienia", box: (66, 14, 828, 56));
        var photo = s.Links.Add("image", d.Parts.Media(Art.Landscape(900, 600, 4), "jpg"));
        var tile = s.Links.Add("image", d.Parts.Media(Art.Tile("FDEBD0", "CA6F1E"), "png"));
        (string, string)[] fills =
        [
            ("jednolite", Dml.Solid("accent1")), ("kolor RGB", Dml.Solid("#8E44AD")), ("przezroczystość 50%", Dml.Solid("accent2 alpha=50000")), ("brak wypełnienia", Dml.NoFill), ("jaśniejszy o 60%", Dml.Solid("accent1 lumMod=40000 lumOff=60000")),
            ("gradient z góry", Dml.Grad(90, "0 accent1 lumMod=20000 lumOff=80000", "100000 accent1")), ("gradient 45°, trzy kolory", Dml.Grad(45, "0 #FF512F", "50000 #F09819", "100000 #FFF3B0")), ("gradient do przezroczystości", Dml.Grad(0, "0 accent6", "100000 accent6 alpha=0")), ("gradient kołowy", Dml.GradPath("circle", 50000, 50000, 50000, 50000, "0 #FFFFFF", "100000 accent5")), ("gradient prostokątny", Dml.GradPath("rect", 100000, 0, 0, 100000, "0 accent4", "100000 accent2")),
            ("deseń: kratka", Dml.Pattern("smGrid", "accent1", "bg1")), ("deseń: skośne", Dml.Pattern("wdUpDiag", "accent2", "accent2 lumMod=20000 lumOff=80000")), ("deseń: cegły", Dml.Pattern("horzBrick", "#7B241C", "#E6B0AA")), ("deseń: 25%", Dml.Pattern("pct25", "tx1", "bg1")), ("deseń: romby", Dml.Pattern("solidDmnd", "accent6", "bg1")),
            ("obraz rozciągnięty", Dml.Picture(photo)), ("obraz przycięty", Dml.Picture(photo, srcRect: "l=\"30000\" t=\"20000\" r=\"30000\" b=\"30000\"")), ("obraz jako kafelki", Dml.Picture(tile, "tx=\"0\" ty=\"0\" sx=\"40000\" sy=\"40000\" flip=\"none\" algn=\"tl\"")), ("kafelki odbijane", Dml.Picture(tile, "tx=\"0\" ty=\"0\" sx=\"60000\" sy=\"60000\" flip=\"xy\" algn=\"ctr\"")), ("obraz półprzezroczysty", Dml.Picture(photo, effects: "<a:alphaModFix amt=\"40000\"/>")),
        ];
        for (var i = 0; i < fills.Length; i++)
        {
            double x = 60 + i % 5 * 170, y = 84 + i / 5 * 112;
            s.Shape(i % 5 == 3 ? "hexagon" : i % 5 == 4 ? "ellipse" : "roundRect", x, y, 150, 76, "", new Look { Fill = fills[i].Item2, Line = Dml.Ln(0.75, "tx1 lumMod=50000 lumOff=50000") });
            Label(s, x, y + 80, 150, fills[i].Item1, 10);
        }

        s = d.Slide("titleOnly");
        s.Title("Efekty", box: (66, 14, 828, 56));
        const string bevel = "<a:scene3d><a:camera prst=\"orthographicFront\"/><a:lightRig rig=\"threePt\" dir=\"t\"/></a:scene3d><a:sp3d><a:bevelT/></a:sp3d>";
        (string, string, string)[] effects =
        [
            ("cień w prawo i w dół", Dml.Effects(Dml.Shadow()), ""), ("cień rozmyty dookoła", Dml.Effects(Dml.Shadow(12, 0, 0, "prst:black alpha=50000", "ctr")), ""), ("cień kolorowy, daleki", Dml.Effects(Dml.Shadow(2, 14, 60, "accent2 alpha=70000")), ""), ("cień wewnętrzny", Dml.Effects(Dml.InnerShadow()), ""),
            ("poświata", Dml.Effects(Dml.Glow(14, "accent4 alpha=60000")), ""), ("odbicie", Dml.Effects(Dml.Reflection()), ""), ("miękkie krawędzie", Dml.Effects(Dml.SoftEdge(10)), ""), ("faza 3-W", "", bevel),
            ("cień perspektywiczny", Dml.Effects(Dml.Shadow(6, 0, 0, "prst:black alpha=30000", "bl", " sy=\"23000\" kx=\"-1200000\"")), ""), ("cień i poświata", Dml.Effects(Dml.Shadow(6, 6, 90), Dml.Glow(6, "accent6 alpha=50000")), ""), ("odbicie z odstępem", Dml.Effects("<a:reflection blurRad=\"6350\" stA=\"52000\" endA=\"300\" endPos=\"35000\" dist=\"60000\" dir=\"5400000\" sy=\"-100000\" algn=\"bl\" rotWithShape=\"0\"/>"), ""), ("styl motywu 3", "", ""),
        ];
        for (var i = 0; i < effects.Length; i++)
        {
            double x = 80 + i % 4 * 214, y = 92 + i / 4 * 144;
            s.Shape(i == 7 ? "roundRect" : i % 3 == 2 ? "ellipse" : "roundRect", x, y, 150, 70, P(effects[i].Item1, attrs: "algn=\"ctr\"", size: 12), new Look { Effects = effects[i].Item2, Tail3D = effects[i].Item3, Style = i == 11 ? Dml.StyleRef("accent1", 0, 3, 3) : Dml.Style("accent" + (i % 6 + 1)) });
        }

        s = d.Slide("titleOnly");
        s.Title("Linie i groty", box: (66, 14, 828, 56));
        string[] dashes = ["solid", "sysDot", "sysDash", "dash", "dashDot", "lgDash", "lgDashDot", "lgDashDotDot", "sysDashDot", "sysDashDotDot", "cust:400000,200000;100000,200000"];
        for (var i = 0; i < dashes.Length; i++)
        {
            Label(s, 60, 84 + i * 26, 110, dashes[i].Split(':')[0], 11, "l");
            s.Connector(180, 91 + i * 26, 440, 91 + i * 26, Dml.Ln(3, "accent1", dashes[i]));
        }
        string[] ends = ["triangle", "arrow", "stealth", "diamond", "oval"];
        for (var i = 0; i < ends.Length; i++)
        {
            Label(s, 500, 84 + i * 26, 80, ends[i], 11, "l");
            s.Connector(590, 91 + i * 26, 730, 91 + i * 26, Dml.Ln(2.25, "tx1", head: ends[i], tail: ends[i]));
            s.Connector(760, 91 + i * 26, 890, 91 + i * 26, Dml.Ln(2.25, "accent2", head: ends[i] + " sm sm", tail: ends[i] + " lg lg"));
        }
        string[] compounds = ["sng", "dbl", "thickThin", "thinThick", "tri"];
        for (var i = 0; i < compounds.Length; i++)
        {
            Label(s, 500, 226 + i * 26, 80, compounds[i], 11, "l");
            s.Connector(590, 233 + i * 26, 890, 233 + i * 26, Dml.Ln(8, "accent5", compound: compounds[i]));
        }
        (string, string?, string?)[] corners = [("round", "rnd", "round"), ("bevel", "sq", "bevel"), ("miter", "flat", "miter")];
        for (var i = 0; i < 3; i++)
        {
            s.Shape("triangle", 80 + i * 130, 396, 90, 76, "", new Look { Fill = Dml.NoFill, Line = Dml.Ln(12, "accent6", join: corners[i].Item3) });
            Label(s, 70 + i * 130, 484, 110, "narożnik " + corners[i].Item1, 10);
            s.Connector(520 + i * 130, 440, 610 + i * 130, 440, Dml.Ln(14, "accent4", "dash", cap: corners[i].Item2));
            Label(s, 510 + i * 130, 484, 110, "koniec " + corners[i].Item2, 10);
        }

        s = d.Slide("titleOnly");
        s.Title("Własna geometria i tekst w kształtach", box: (66, 14, 828, 56));
        const string house = "<a:custGeom><a:avLst/><a:gdLst><a:gd name=\"roof\" fmla=\"*/ h 2 5\"/></a:gdLst><a:ahLst/><a:cxnLst><a:cxn ang=\"16200000\"><a:pos x=\"hc\" y=\"t\"/></a:cxn><a:cxn ang=\"5400000\"><a:pos x=\"hc\" y=\"b\"/></a:cxn></a:cxnLst><a:rect l=\"l\" t=\"roof\" r=\"r\" b=\"b\"/><a:pathLst><a:path><a:moveTo><a:pt x=\"l\" y=\"roof\"/></a:moveTo><a:lnTo><a:pt x=\"hc\" y=\"t\"/></a:lnTo><a:lnTo><a:pt x=\"r\" y=\"roof\"/></a:lnTo><a:lnTo><a:pt x=\"r\" y=\"b\"/></a:lnTo><a:lnTo><a:pt x=\"l\" y=\"b\"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>";
        s.Shape("rect", 80, 100, 180, 150, P("Dom", attrs: "algn=\"ctr\"", size: 20), new Look { Geometry = house, Name = "Dowolny kształt: dom" });
        const string free = "<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l=\"0\" t=\"0\" r=\"r\" b=\"b\"/><a:pathLst><a:path w=\"200\" h=\"100\" fill=\"none\"><a:moveTo><a:pt x=\"0\" y=\"50\"/></a:moveTo><a:cubicBezTo><a:pt x=\"40\" y=\"-40\"/><a:pt x=\"60\" y=\"140\"/><a:pt x=\"100\" y=\"50\"/></a:cubicBezTo><a:quadBezTo><a:pt x=\"130\" y=\"-20\"/><a:pt x=\"150\" y=\"50\"/></a:quadBezTo><a:arcTo wR=\"25\" hR=\"25\" stAng=\"10800000\" swAng=\"10800000\"/></a:path></a:pathLst></a:custGeom>";
        s.Shape("rect", 320, 120, 260, 110, "", new Look { Geometry = free, Line = Dml.Ln(4, "accent2", tail: "triangle"), Fill = Dml.NoFill, Name = "Dowolny kształt: fala" });
        const string two = "<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l=\"0\" t=\"0\" r=\"r\" b=\"b\"/><a:pathLst><a:path w=\"100\" h=\"100\"><a:moveTo><a:pt x=\"0\" y=\"0\"/></a:moveTo><a:lnTo><a:pt x=\"100\" y=\"0\"/></a:lnTo><a:lnTo><a:pt x=\"100\" y=\"100\"/></a:lnTo><a:lnTo><a:pt x=\"0\" y=\"100\"/></a:lnTo><a:close/><a:moveTo><a:pt x=\"25\" y=\"25\"/></a:moveTo><a:lnTo><a:pt x=\"25\" y=\"75\"/></a:lnTo><a:lnTo><a:pt x=\"75\" y=\"75\"/></a:lnTo><a:lnTo><a:pt x=\"75\" y=\"25\"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>";
        s.Shape("rect", 640, 110, 130, 130, "", new Look { Geometry = two, Style = Dml.Style("accent6"), Name = "Dowolny kształt: ramka z otworem" });
        s.Shape("wedgeRoundRectCallout", 80, 310, 220, 90, P("Dymek z tekstem w dwóch wierszach", attrs: "algn=\"ctr\"", size: 16), new Look { Adj = "adj1=-30000;adj2=85000;adj3=16667", Style = Dml.Style("accent5") });
        s.Shape("ellipse", 340, 290, 200, 130, P("Elipsa mieści mniej tekstu niż prostokąt tej samej wielkości", attrs: "algn=\"ctr\"", size: 14), new Look { Style = Dml.Style("accent3") });
        s.Shape("rightArrow", 580, 290, 240, 130, P("Strzałka obrócona o 15°", attrs: "algn=\"ctr\"", size: 16), new Look { Rot = 15, Style = Dml.Style("accent2") });
        return d;
    }

    /// <summary>An elbow going down first and then right: the plain one, which goes right first, turned by 270 degrees and mirrored.</summary>
    private static void Elbow(ShapeTree s, double x1, double y1, double x2, double y2, string line, (int, int)? from, (int, int)? to)
    {
        double w = y2 - y1, h = x2 - x1, cx = (x1 + x2) / 2, cy = (y1 + y2) / 2;
        s.Connector(cx - w / 2, cy - h / 2, cx + w / 2, cy + h / 2, line, "bentConnector2", from, to, rot: 270, flipH: true, flipV: false);
    }

    private static Deck Connectors(string name)
    {
        var d = new Deck(name, "Process maps and groups", "en-GB") { About = "EN: straight, elbow and curved connectors glued to shapes, a flow chart, an organisation chart of shapes, groups scaled, rotated and flipped, groups in groups" };
        var s = d.Slide("title");
        s.Title("Process maps and groups");
        s.Body(1, "Connectors, groups, rotation and flips");

        Look C(string accent) => new() { Style = Dml.Style(accent) };
        string T(string t, double size = 14) => P(t, attrs: "algn=\"ctr\"", size: size);

        s = d.Slide("titleOnly");
        s.Title("How a repair request is handled", box: (66, 14, 828, 56));
        var start = s.Shape("flowChartTerminator", 60, 100, 140, 50, T("Request received"), C("accent6"));
        var check = s.Shape("flowChartProcess", 260, 95, 150, 60, T("Read the description"), C("accent1"));
        var known = s.Shape("flowChartDecision", 480, 75, 170, 100, T("Known fault?", 13), C("accent4"));
        var fix = s.Shape("flowChartProcess", 730, 95, 150, 60, T("Send the guide"), C("accent1"));
        var visit = s.Shape("flowChartProcess", 490, 250, 150, 60, T("Plan a visit"), C("accent1"));
        var part = s.Shape("flowChartDocument", 260, 245, 150, 70, T("Order parts"), C("accent5"));
        var done = s.Shape("flowChartTerminator", 730, 400, 150, 50, T("Request closed"), C("accent2"));
        var store = s.Shape("flowChartMagneticDisk", 60, 240, 120, 80, T("Stock list"), C("accent3"));
        var arrow = Dml.Ln(1.5, "tx1", tail: "triangle");
        s.Connector(200, 125, 260, 125, arrow, "straightConnector1", (start, 3), (check, 1));
        s.Connector(410, 125, 480, 125, arrow, "straightConnector1", (check, 3), (known, 1));
        s.Connector(650, 125, 730, 125, arrow, "straightConnector1", (known, 3), (fix, 1));
        s.Connector(565, 175, 565, 250, arrow, "straightConnector1", (known, 2), (visit, 0));
        s.Connector(490, 280, 410, 280, arrow, "straightConnector1", (visit, 1), (part, 3));
        s.Connector(260, 280, 180, 280, Dml.Ln(1.5, "tx1", "dash", tail: "triangle"), "straightConnector1", (part, 1), (store, 4));
        s.Connector(805, 155, 805, 400, arrow, "straightConnector1", (fix, 2), (done, 0));
        Elbow(s, 565, 310, 730, 425, arrow, (visit, 2), (done, 1));
        Label(s, 655, 106, 40, "yes", 11, "l");
        Label(s, 572, 200, 40, "no", 11, "l");
        s.TextBox(60, 420, 420, 60, Lines("Most requests end with the guide. A visit is planned within two working days.", 14), Box);

        s = d.Slide("titleOnly");
        s.Title("Kinds of connectors", box: (66, 14, 828, 56));
        (string, string)[] kinds = [("straightConnector1", ""), ("bentConnector3", "adj1=50000"), ("bentConnector3", "adj1=20000"), ("curvedConnector3", "adj1=50000"), ("curvedConnector3", "adj1=80000"), ("bentConnector3", "adj1=-30000")];
        for (var i = 0; i < kinds.Length; i++)
        {
            double x = 70 + i % 3 * 290, y = 100 + i / 3 * 200;
            var a = s.Shape("roundRect", x, y, 80, 40, T("A"), C("accent1"));
            var b = s.Shape("roundRect", x + 170, y + 90, 80, 40, T("B"), C("accent2"));
            s.Connector(x + 80, y + 20, x + 170, y + 110, Dml.Ln(2, "tx1", head: "oval", tail: "triangle"), kinds[i].Item1, (a, 3), (b, 1), kinds[i].Item2);
            Label(s, x, y + 146, 250, kinds[i].Item1 + (kinds[i].Item2.Length > 0 ? ", " + kinds[i].Item2 : ""), 11);
        }

        s = d.Slide("titleOnly");
        s.Title("Who reports to whom", box: (66, 14, 828, 56));
        var boss = s.Shape("roundRect", 390, 90, 180, 56, T("Maria Sample\vDirector"), C("accent1"));
        string[] heads = ["Tom Placeholder\vProduction", "Eva Example\vSales", "Ian Invented\vFinance"];
        for (var i = 0; i < 3; i++)
        {
            var x = 90 + i * 300;
            var head = s.Shape("roundRect", x, 220, 180, 56, T(heads[i]), C("accent5"));
            // Vertical elbow connectors are the horizontal ones turned by 90 degrees; the box is that before turning.
            double dx = x + 90 - 480.0, w = 74, h = Math.Abs(dx);
            if (i == 1) s.Connector(480, 146, 480, 220, Dml.Ln(1.5, "tx1"), "straightConnector1", (boss, 2), (head, 0));
            else
            {
                double cx = (480 + x + 90) / 2.0, cy = 183;
                s.Connector(cx - w / 2, cy - h / 2, cx + w / 2, cy + h / 2, Dml.Ln(1.5, "tx1"), "bentConnector3", (boss, 2), (head, 0), "adj1=50000", dx > 0 ? 270 : 90, dx > 0, false);
            }
            for (var k = 0; k < 2; k++)
            {
                var person = s.Shape("rect", x + 40, 310 + k * 70, 140, 46, T(k == 0 ? "Team leader" : "Assistant", 12), new Look { Fill = Dml.Solid("bg1"), Line = Dml.Ln(1, "accent5"), Style = Dml.StyleRef("accent5", 1, 0, 0, "tx1") });
Elbow(s, x + 20, 276, x + 40, 333 + k * 70, Dml.Ln(1, "tx1 lumMod=50000 lumOff=50000"), null, (person, 1));
            }
        }

        s = d.Slide("titleOnly");
        s.Title("One group, seven times", box: (66, 14, 828, 56));
        void Badge(double x, double y)
        {
            s.Shape("rect", x, y, 120, 80, "", new Look { Style = Dml.Style("accent1") });
            s.Shape("rtTriangle", x + 10, y + 10, 40, 40, "", new Look { Style = Dml.Style("accent4") });
            s.Shape("rightArrow", x + 60, y + 14, 50, 30, "", new Look { Style = Dml.Style("accent2") });
            s.TextBox(x + 8, y + 54, 104, 20, T("Group", 11), new Look { BodyAttrs = "wrap=\"square\" lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\" anchor=\"ctr\"", BodyInner = "<a:noAutofit/>" });
        }
        (string Text, double X, double Y, double W, double H, double Rot, bool Fh, bool Fv)[] poses =
        [
            ("as drawn", 70, 100, 120, 80, 0, false, false), ("150% scaled", 270, 90, 180, 120, 0, false, false), ("only wider", 520, 100, 220, 80, 0, false, false), ("rotated 30°", 780, 110, 120, 80, 30, false, false),
            ("flipped left to right", 70, 320, 120, 80, 0, true, false), ("flipped upside down", 290, 320, 120, 80, 0, false, true), ("rotated 90° and flipped", 540, 320, 120, 80, 90, true, false),
        ];
        foreach (var p in poses)
        {
            s.Group(p.X, p.Y, p.W, p.H, () => Badge(0, 0), (0, 0, 120, 80), p.Rot, p.Fh, p.Fv);
            Label(s, p.X + p.W / 2 - 90, p.Y + Math.Max(p.H, 100) + 34, 180, p.Text, 12);
        }

        s = d.Slide("titleOnly");
        s.Title("Groups inside groups", box: (66, 14, 828, 56));
        void Car(double x, double y, string accent)
        {
            s.Group(x, y, 200, 90, () =>
            {
                s.Shape("round2SameRect", 45, 0, 110, 40, "", new Look { Adj = "adj1=40000;adj2=0", Style = Dml.Style(accent) });
                s.Shape("roundRect", 0, 35, 200, 38, "", new Look { Style = Dml.Style(accent) });
                foreach (var wheel in new[] { 28.0, 136.0 })
                    s.Group(wheel, 54, 36, 36, () =>
                    {
                        s.Shape("ellipse", 0, 0, 36, 36, "", new Look { Fill = Dml.Solid("tx1"), Line = Dml.NoLine });
                        s.Shape("ellipse", 10, 10, 16, 16, "", new Look { Fill = Dml.Solid("bg1 lumMod=75000"), Line = Dml.NoLine });
                    }, (0, 0, 36, 36));
            }, (0, 0, 200, 90));
        }
        Car(80, 120, "accent1");
        s.Group(360, 100, 300, 200, () => { Car(0, 0, "accent2"); Car(100, 110, "accent6"); }, (0, 0, 300, 200), name: "Two cars");
        s.Group(700, 120, 160, 110, () => { Car(0, 0, "accent4"); Car(100, 110, "accent5"); }, (0, 0, 300, 200), 345, true);
        s.Group(80, 330, 500, 130, () =>
        {
            for (var i = 0; i < 5; i++) s.Shape("chevron", i * 100, 0, 110, 60, T((i + 1).ToString(), 18), new Look { Rot = i == 2 ? 180 : 0, Fill = "<a:grpFill/>", Line = Dml.NoLine });
            s.TextBox(0, 80, 500, 30, P("All arrows take the gradient of the group, the third is turned round.", size: 14), Box);
        }, (0, 0, 500, 130), props: Dml.Grad(0, "0 accent1", "100000 accent2"));
        return d;
    }
}
