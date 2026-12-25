using System.Collections.Concurrent;
using System.Globalization;
using System.Text;

namespace BetterNotepad.Office.Drawing;

/// <summary>
/// The ready-made shapes of Office by their DrawingML names, as compact text parsed on first use. Short form: "@name=value" an
/// adjust value, "name=op a b c;" a formula, "[l t r b]" the text rectangle, "{flags M x y L x y A wR hR start sweep C … Z}" a path
/// (n = no fill, - = no outline, l / L = lightened / a little, d / D = darkened / a little, 5x6 = own coordinate size).
/// </summary>
public static class PresetShapes
{
    private static readonly ConcurrentDictionary<string, ShapeGeometry?> Parsed = new(StringComparer.Ordinal);

    /// <summary>The geometry of a preset, null for an unknown name.</summary>
    public static ShapeGeometry? Get(string name) => Parsed.GetOrAdd(name, static n =>
    {
        var (other, transposed, flipH, flipV) = Turned(n);
        if (Definition(other) is not { } text) return null;
        var g = ShapeGeometry.Parse(text);
        return other == n ? g : new ShapeGeometry { Adjusts = g.Adjusts, Guides = g.Guides, Paths = g.Paths, TextRect = g.TextRect, Transposed = transposed, FlipH = flipH, FlipV = flipV };
    });

    /// <summary>Lines: never filled, their ends can have arrow heads.</summary>
    public static bool IsLine(string? name) => name is "line" or "lineInv" || (name is not null && (name.StartsWith("straightConnector", StringComparison.Ordinal) || name.StartsWith("bentConnector", StringComparison.Ordinal) || name.StartsWith("curvedConnector", StringComparison.Ordinal)));

    /// <summary>Shapes that are another one turned over.</summary>
    private static (string Name, bool Transposed, bool FlipH, bool FlipV) Turned(string name) => name switch
    {
        "curvedLeftArrow" => ("curvedRightArrow", false, true, false),
        "curvedDownArrow" => ("curvedRightArrow", true, false, false),
        "curvedUpArrow" => ("curvedRightArrow", true, false, true),
        "ribbon2" => ("ribbon", false, false, true),
        "ellipseRibbon2" => ("ellipseRibbon", false, false, true),
        "horizontalScroll" => ("verticalScroll", true, false, false),
        "actionButtonBackPrevious" => ("actionButtonForwardNext", false, true, false),
        "actionButtonBeginning" => ("actionButtonEnd", false, true, false),
        _ => (name, false, false, false),
    };

    /// <summary>The rectangle inside an ellipse.</summary>
    private const string Round = "idx=cos wd2 2700000;idy=sin hd2 2700000;il=+- hc 0 idx;ir=+- hc idx 0;it=+- vc 0 idy;ib=+- vc idy 0;[il it ir ib]";

    private const string Circle = "M l vc A wd2 hd2 cd2 cd4 A wd2 hd2 3cd4 cd4 A wd2 hd2 0 cd4 A wd2 hd2 cd4 cd4 Z";
    private const string Box = "M l t L r t L r b L l b Z";

    private const string RoundedBox = "M l x1 A x1 x1 cd2 cd4 L x2 t A x1 x1 3cd4 cd4 L r y2 A x1 x1 0 cd4 L x1 b A x1 x1 cd4 cd4 Z";

    /// <summary>x1, x2, y2 of a corner size "adj" up to half the shorter side.</summary>
    private const string Corner = "a=pin 0 adj 50000;x1=*/ ss a 100000;x2=+- r 0 x1;y2=+- b 0 x1;";

    /// <summary>The start and end of an arc from adj1 to adj2.</summary>
    private const string ArcEnds = "stAng=pin 0 adj1 21599999;enAng=pin 0 adj2 21599999;sw1=+- enAng 0 stAng;sw2=+- sw1 21600000 0;swAng=?: sw1 sw1 sw2;wt1=sin wd2 stAng;ht1=cos hd2 stAng;dx1=cat2 wd2 ht1 wt1;dy1=sat2 hd2 ht1 wt1;x1=+- hc dx1 0;y1=+- vc dy1 0;";

    /// <summary>Where the pointer of a speech bubble goes and which side it leaves from.</summary>
    private const string Wedge = """
        dxPos=*/ w adj1 100000;dyPos=*/ h adj2 100000;xPos=+- hc dxPos 0;yPos=+- vc dyPos 0;dq=*/ dxPos h w;ady=abs dyPos;adq=abs dq;dz=+- ady 0 adq;
        xg1=?: dxPos 7 2;xg2=?: dxPos 10 5;x1=*/ w xg1 12;x2=*/ w xg2 12;yg1=?: dyPos 7 2;yg2=?: dyPos 10 5;y1=*/ h yg1 12;y2=*/ h yg2 12;
        t1=?: dxPos l xPos;xl=?: dz l t1;t2=?: dyPos x1 xPos;xt=?: dz t2 x1;t3=?: dxPos xPos r;xr=?: dz r t3;t4=?: dyPos xPos x1;xb=?: dz t4 x1;
        t5=?: dxPos y1 yPos;yl=?: dz y1 t5;t6=?: dyPos t yPos;yt=?: dz t6 t;t7=?: dxPos yPos y1;yr=?: dz y1 t7;t8=?: dyPos yPos b;yb=?: dz t8 b;
        """;

    private const string CloudArcs = "M 3900 14370 A 6753 9190 -11429249 7426832 A 5333 7267 -8646143 5396714 A 4365 5945 -8748475 5983381 A 4857 6595 -7859164 7034504 A 5333 7273 -4722533 6541615 A 6775 9220 -2776035 7816140 A 5785 7867 37501 6842000 A 6752 9215 1347096 6910353 A 7720 10543 3974558 4542661 A 4360 5918 -16496525 8804134 A 4345 5945 -14809710 9151131 Z";
    private const string CloudInner = "M 4693 26177 A 4345 5945 5204520 1585770 M 6928 34899 A 4360 5918 4416628 686848 M 16478 39090 A 6752 9215 8257449 844866 M 28827 34751 A 6752 9215 387196 959901 M 34129 22954 A 5785 7867 -4217541 4255042 M 41798 15354 A 5333 7273 1819082 1665090 M 38324 5426 A 4857 6595 -824660 891534 M 29078 3952 A 4857 6595 -8950887 1091722 M 22141 4720 A 4365 5945 -9809656 1061181 M 14000 5192 A 6753 9190 -4002417 739161 M 4127 15789 A 6753 9190 9459261 711490";
    private const string CloudText = "il=*/ w 2977 21600;it=*/ h 3262 21600;ir=*/ w 17087 21600;ib=*/ h 17337 21600;[il it ir ib]";

    private const string RibbonOutline = "M l t L x4 t A wd32 hR 3cd4 cd2 L x3 y1 A wd32 hR 3cd4 -10800000 L x8 y2 A wd32 hR cd4 -10800000 L x7 y1 A wd32 hR cd4 cd2 L r t L x10 y3 L r y4 L x9 y4 L x9 y5 A wd32 hR 0 cd4 L x3 b A wd32 hR cd4 cd4 L x2 y4 L l y4 L wd8 y3 Z";
    private const string EllipseRibbonOutline = "M l t Q cx1 cy1 x3 y1 L x2 y3 Q hc cy3 x5 y3 L x4 y1 Q cx2 cy1 r t L x6 y2 L r rh Q cx5 cy4 x5 y5 L x5 y6 Q hc cy6 x2 y6 L x2 y5 Q cx4 cy4 l rh L wd8 y2 Z";
    private const string LeftRightRibbonOutline = "M l ly2 L x1 t L x1 ly1 L hc ly1 A wd32 hR 3cd4 cd2 A wd32 hR 3cd4 -10800000 L x4 ry2 L x4 ry1 L r ry3 L x4 b L x4 ry4 L hc ry4 A wd32 hR cd4 cd4 L x2 ly3 L x1 ly3 L x1 ly4 Z";
    private const string MultiDocument = "M 0 3675 L 18595 3675 L 18595 18022 C 9298 18022 9298 23542 0 20782 Z M 1532 3675 L 1532 1815 L 20000 1815 L 20000 16252 C 19298 16252 18595 16352 18595 16352 M 2972 1815 L 2972 0 L 21600 0 L 21600 14392 C 20800 14392 20000 14467 20000 14467 L 20000 1815";

    private static string? Definition(string name) => name switch
    {
        // ───────────── lines ─────────────
        "line" or "straightConnector1" => "{n M l t L r b}",
        "lineInv" => "{n M l b L r t}",
        "bentConnector2" => "{n M l t L r t L r b}",
        "bentConnector3" => "@adj1=50000 x1=*/ w adj1 100000;{n M l t L x1 t L x1 b L r b}",
        "bentConnector4" => "@adj1=50000 @adj2=50000 x1=*/ w adj1 100000;y2=*/ h adj2 100000;{n M l t L x1 t L x1 y2 L r y2 L r b}",
        "bentConnector5" => "@adj1=50000 @adj2=50000 @adj3=50000 x1=*/ w adj1 100000;x3=*/ w adj3 100000;y2=*/ h adj2 100000;{n M l t L x1 t L x1 y2 L x3 y2 L x3 b L r b}",
        "curvedConnector2" => "{n M l t C wd2 t r hd2 r b}",
        "curvedConnector3" => "@adj1=50000 x2=*/ w adj1 100000;x1=+/ l x2 2;x3=+/ r x2 2;y3=*/ h 3 4;{n M l t C x1 t x2 hd4 x2 vc C x2 y3 x3 b r b}",
        "curvedConnector4" => "@adj1=50000 @adj2=50000 x2=*/ w adj1 100000;x1=+/ l x2 2;x3=+/ r x2 2;x4=+/ x2 x3 2;x5=+/ x3 r 2;y4=*/ h adj2 100000;y1=+/ t y4 2;y2=+/ t y1 2;y3=+/ y1 y4 2;y5=+/ b y4 2;{n M l t C x1 t x2 y2 x2 y1 C x2 y3 x4 y4 x3 y4 C x5 y4 r y5 r b}",
        "curvedConnector5" => "@adj1=50000 @adj2=50000 @adj3=50000 x3=*/ w adj1 100000;x6=*/ w adj3 100000;x1=+/ x3 x6 2;x2=+/ l x3 2;x4=+/ x3 x1 2;x5=+/ x6 x1 2;x7=+/ x6 r 2;y4=*/ h adj2 100000;y1=+/ t y4 2;y2=+/ t y1 2;y3=+/ y1 y4 2;y5=+/ b y4 2;y6=+/ y5 y4 2;y7=+/ y5 b 2;{n M l t C x2 t x3 y2 x3 y1 C x3 y3 x4 y4 x1 y4 C x5 y4 x6 y6 x6 y5 C x6 y7 x7 b r b}",

        // ───────────── basic shapes ─────────────
        "rect" or "flowChartProcess" or "actionButtonBlank" => "{" + Box + "}",
        "triangle" => "@adj=50000 a=pin 0 adj 100000;x1=*/ w a 200000;x2=*/ w a 100000;x3=+- x1 wd2 0;[x1 vc x3 b]{M l b L x2 t L r b Z}",
        "rtTriangle" => "it=*/ h 7 12;ir=*/ w 7 12;ib=*/ h 11 12;[wd12 it ir ib]{M l b L l t L r b Z}",
        "diamond" or "flowChartDecision" => "ir=*/ w 3 4;ib=*/ h 3 4;[wd4 hd4 ir ib]{M l vc L hc t L r vc L hc b Z}",
        "parallelogram" => "@adj=25000 maxAdj=*/ 100000 w ss;a=pin 0 adj maxAdj;x2=*/ ss a 100000;x5=+- r 0 x2;q1=*/ 5 a maxAdj;q2=+/ 1 q1 12;il=*/ q2 w 1;it=*/ q2 h 1;ir=+- r 0 il;ib=+- b 0 it;[il it ir ib]{M l b L x2 t L r t L x5 b Z}",
        "trapezoid" => "@adj=25000 maxAdj=*/ 50000 w ss;a=pin 0 adj maxAdj;x2=*/ ss a 100000;x3=+- r 0 x2;il=*/ wd3 a maxAdj;it=*/ hd3 a maxAdj;ir=+- r 0 il;[il it ir b]{M l b L x2 t L x3 t L r b Z}",
        "nonIsoscelesTrapezoid" => "@adj1=25000 @adj2=25000 maxAdj=*/ 50000 w ss;a1=pin 0 adj1 maxAdj;a2=pin 0 adj2 maxAdj;x2=*/ ss a1 100000;dx3=*/ ss a2 100000;x3=+- r 0 dx3;il=*/ wd3 a1 maxAdj;adjm=max a1 a2;it=*/ hd3 adjm maxAdj;irt=*/ wd3 a2 maxAdj;ir=+- r 0 irt;[il it ir b]{M l b L x2 t L x3 t L r b Z}",
        "pentagon" => "@hf=105146 @vf=110557 swd2=*/ wd2 hf 100000;shd2=*/ hd2 vf 100000;svc=*/ vc vf 100000;dx1=cos swd2 1080000;dx2=cos swd2 18360000;dy1=sin shd2 1080000;dy2=sin shd2 18360000;x1=+- hc 0 dx1;x2=+- hc 0 dx2;x3=+- hc dx2 0;x4=+- hc dx1 0;y1=+- svc 0 dy1;y2=+- svc 0 dy2;it=*/ y1 dx2 dx1;[x2 it x3 y2]{M x1 y1 L hc t L x4 y1 L x3 y2 L x2 y2 Z}",
        "hexagon" => "@adj=25000 @vf=115470 maxAdj=*/ 50000 w ss;a=pin 0 adj maxAdj;shd2=*/ hd2 vf 100000;x1=*/ ss a 100000;x2=+- r 0 x1;dy1=sin shd2 3600000;y1=+- vc 0 dy1;y2=+- vc dy1 0;q1=*/ maxAdj -1 2;q2=+- a q1 0;q3=?: q2 4 2;q4=?: q2 3 2;q5=?: q2 q1 0;q6=+/ a q5 q1;q7=*/ q6 q4 -1;q8=+- q3 q7 0;il=*/ w q8 24;it=*/ h q8 24;ir=+- r 0 il;ib=+- b 0 it;[il it ir ib]{M l vc L x1 y1 L x2 y1 L r vc L x2 y2 L x1 y2 Z}",
        "heptagon" => "@hf=102572 @vf=105210 swd2=*/ wd2 hf 100000;shd2=*/ hd2 vf 100000;svc=*/ vc vf 100000;dx1=*/ swd2 97493 100000;dx2=*/ swd2 78183 100000;dx3=*/ swd2 43388 100000;dy1=*/ shd2 62349 100000;dy2=*/ shd2 22252 100000;dy3=*/ shd2 90097 100000;x1=+- hc 0 dx1;x2=+- hc 0 dx2;x3=+- hc 0 dx3;x4=+- hc dx3 0;x5=+- hc dx2 0;x6=+- hc dx1 0;y1=+- svc 0 dy1;y2=+- svc dy2 0;y3=+- svc dy3 0;ib=+- b 0 y1;[x2 y1 x5 ib]{M x1 y2 L x2 y1 L hc t L x5 y1 L x6 y2 L x4 y3 L x3 y3 Z}",
        "octagon" => "@adj=29289 " + Corner + "il=*/ x1 1 2;ir=+- r 0 il;ib=+- b 0 il;[il il ir ib]{M l x1 L x1 t L x2 t L r x1 L r y2 L x2 b L x1 b L l y2 Z}",
        "decagon" => "@vf=105146 shd2=*/ hd2 vf 100000;dx1=cos wd2 2160000;dx2=cos wd2 4320000;x1=+- hc 0 dx1;x2=+- hc 0 dx2;x3=+- hc dx2 0;x4=+- hc dx1 0;dy1=sin shd2 4320000;dy2=sin shd2 2160000;y1=+- vc 0 dy1;y2=+- vc 0 dy2;y3=+- vc dy2 0;y4=+- vc dy1 0;[x1 y2 x4 y3]{M l vc L x1 y2 L x2 y1 L x3 y1 L x4 y2 L r vc L x4 y3 L x3 y4 L x2 y4 L x1 y3 Z}",
        "dodecagon" => "x1=*/ w 2894 21600;x2=*/ w 7906 21600;x3=*/ w 13694 21600;x4=*/ w 18706 21600;y1=*/ h 2894 21600;y2=*/ h 7906 21600;y3=*/ h 13694 21600;y4=*/ h 18706 21600;[x1 y1 x4 y4]{M l y2 L x1 y1 L x2 t L x3 t L x4 y1 L r y2 L r y3 L x4 y4 L x3 b L x2 b L x1 y4 L l y3 Z}",
        "ellipse" or "flowChartConnector" => Round + "{" + Circle + "}",
        "teardrop" => "@adj=100000 a=pin 0 adj 200000;r2=sqrt 2;tw=*/ wd2 r2 1;th=*/ hd2 r2 1;sw=*/ tw a 100000;sh=*/ th a 100000;dx1=cos sw 2700000;dy1=sin sh 2700000;x1=+- hc dx1 0;y1=+- vc 0 dy1;x2=+/ hc x1 2;y2=+/ vc y1 2;" + Round + "{M l vc A wd2 hd2 cd2 cd4 Q x2 t x1 y1 Q r y2 r vc A wd2 hd2 0 cd4 A wd2 hd2 cd4 cd4 Z}",
        "pie" => "@adj1=0 @adj2=16200000 " + ArcEnds + Round + "{M x1 y1 A wd2 hd2 stAng swAng L hc vc Z}",
        "chord" => "@adj1=2700000 @adj2=16200000 " + ArcEnds + Round + "{M x1 y1 A wd2 hd2 stAng swAng Z}",
        "arc" => "@adj1=16200000 @adj2=0 " + ArcEnds + Round + "{- M x1 y1 A wd2 hd2 stAng swAng L hc vc Z}{n M x1 y1 A wd2 hd2 stAng swAng}",
        "pieWedge" => "g1=cos w 13500000;g2=sin h 13500000;x1=+- r g1 0;y1=+- b g2 0;[x1 y1 r b]{M l b A w h cd2 cd4 L r b Z}",
        "blockArc" => "@adj1=10800000 @adj2=0 @adj3=25000 " + ArcEnds + "a3=pin 0 adj3 50000;iswAng=+- 0 0 swAng;dr=*/ ss a3 100000;iwd2=+- wd2 0 dr;ihd2=+- hd2 0 dr;wt2=sin iwd2 enAng;ht2=cos ihd2 enAng;dx2=cat2 iwd2 ht2 wt2;dy2=sat2 ihd2 ht2 wt2;x2=+- hc dx2 0;y2=+- vc dy2 0;" + Round + "{M x1 y1 A wd2 hd2 stAng swAng L x2 y2 A iwd2 ihd2 enAng iswAng Z}",
        "donut" => "@adj=25000 a=pin 0 adj 50000;dr=*/ ss a 100000;iwd2=+- wd2 0 dr;ihd2=+- hd2 0 dr;" + Round + "{" + Circle + " M dr vc A iwd2 ihd2 cd2 -5400000 A iwd2 ihd2 cd4 -5400000 A iwd2 ihd2 0 -5400000 A iwd2 ihd2 3cd4 -5400000 Z}",
        "noSmoking" => "@adj=18750 a=pin 0 adj 50000;dr=*/ ss a 100000;iwd2=+- wd2 0 dr;ihd2=+- hd2 0 dr;ang=at2 w h;ct=cos ihd2 ang;st=sin iwd2 ang;m=mod ct st 0;n=*/ iwd2 ihd2 m;drd2=*/ dr 1 2;dang=at2 n drd2;dang2=*/ dang 2 1;swAng=+- -10800000 dang2 0;stAng1=+- ang 0 dang;stAng2=+- stAng1 0 cd2;ct1=cos ihd2 stAng1;st1=sin iwd2 stAng1;m1=mod ct1 st1 0;n1=*/ iwd2 ihd2 m1;dx1=cos n1 stAng1;dy1=sin n1 stAng1;x1=+- hc dx1 0;y1=+- vc dy1 0;x2=+- hc 0 dx1;y2=+- vc 0 dy1;" + Round + "{" + Circle + " M x1 y1 A iwd2 ihd2 stAng1 swAng Z M x2 y2 A iwd2 ihd2 stAng2 swAng Z}",
        "roundRect" => "@adj=16667 " + Corner + "il=*/ x1 29289 100000;ir=+- r 0 il;ib=+- b 0 il;[il il ir ib]{" + RoundedBox + "}",
        "flowChartAlternateProcess" => "x1=val ssd6;x2=+- r 0 ssd6;y2=+- b 0 ssd6;il=*/ ssd6 29289 100000;ir=+- r 0 il;ib=+- b 0 il;[il il ir ib]{" + RoundedBox + "}",
        "round1Rect" => "@adj=16667 a=pin 0 adj 50000;dx1=*/ ss a 100000;x1=+- r 0 dx1;idx=*/ dx1 29289 100000;ir=+- r 0 idx;[l t ir b]{M l t L x1 t A dx1 dx1 3cd4 cd4 L r b L l b Z}",
        "round2SameRect" => "@adj1=16667 @adj2=0 a1=pin 0 adj1 50000;a2=pin 0 adj2 50000;tx1=*/ ss a1 100000;tx2=+- r 0 tx1;bx1=*/ ss a2 100000;by1=+- b 0 bx1;d=+- tx1 0 bx1;tdx=*/ tx1 29289 100000;bdx=*/ bx1 29289 100000;il=?: d tdx bdx;ir=+- r 0 il;ib=+- b 0 bdx;[il tdx ir ib]{M tx1 t L tx2 t A tx1 tx1 3cd4 cd4 L r by1 A bx1 bx1 0 cd4 L bx1 b A bx1 bx1 cd4 cd4 L l tx1 A tx1 tx1 cd2 cd4 Z}",
        "round2DiagRect" => "@adj1=16667 @adj2=0 a1=pin 0 adj1 50000;a2=pin 0 adj2 50000;x1=*/ ss a1 100000;y1=+- b 0 x1;a=*/ ss a2 100000;x2=+- r 0 a;dx1=*/ x1 29289 100000;dx2=*/ a 29289 100000;d=+- dx1 0 dx2;dx=?: d dx1 dx2;ir=+- r 0 dx;ib=+- b 0 dx;[dx dx ir ib]{M x1 t L x2 t A a a 3cd4 cd4 L r y1 A x1 x1 0 cd4 L a b A a a cd4 cd4 L l x1 A x1 x1 cd2 cd4 Z}",
        "snipRoundRect" => "@adj1=16667 @adj2=16667 a1=pin 0 adj1 50000;a2=pin 0 adj2 50000;x1=*/ ss a1 100000;dx2=*/ ss a2 100000;x2=+- r 0 dx2;il=*/ x1 29289 100000;ir=+/ x2 r 2;[il il ir b]{M x1 t L x2 t L r dx2 L r b L l b L l x1 A x1 x1 cd2 cd4 Z}",
        "snip1Rect" => "@adj=16667 a=pin 0 adj 50000;dx1=*/ ss a 100000;x1=+- r 0 dx1;it=*/ dx1 1 2;ir=+/ x1 r 2;[l it ir b]{M l t L x1 t L r dx1 L r b L l b Z}",
        "snip2SameRect" => "@adj1=16667 @adj2=0 a1=pin 0 adj1 50000;a2=pin 0 adj2 50000;tx1=*/ ss a1 100000;tx2=+- r 0 tx1;bx1=*/ ss a2 100000;bx2=+- r 0 bx1;by1=+- b 0 bx1;d=+- tx1 0 bx1;dx=?: d tx1 bx1;il=*/ dx 1 2;ir=+- r 0 il;it=*/ tx1 1 2;ib=+/ by1 b 2;[il it ir ib]{M tx1 t L tx2 t L r tx1 L r by1 L bx2 b L bx1 b L l by1 L l tx1 Z}",
        "snip2DiagRect" => "@adj1=0 @adj2=16667 a1=pin 0 adj1 50000;a2=pin 0 adj2 50000;lx1=*/ ss a1 100000;lx2=+- r 0 lx1;ly1=+- b 0 lx1;rx1=*/ ss a2 100000;rx2=+- r 0 rx1;ry1=+- b 0 rx1;d=+- lx1 0 rx1;dx=?: d lx1 rx1;il=*/ dx 1 2;ir=+- r 0 il;ib=+- b 0 il;[il il ir ib]{M lx1 t L rx2 t L r rx1 L r ly1 L lx2 b L rx1 b L l ry1 L l lx1 Z}",
        "plaque" => "@adj=16667 " + Corner + "il=*/ x1 70711 100000;ir=+- r 0 il;ib=+- b 0 il;[il il ir ib]{M l x1 A x1 x1 cd4 -5400000 L x2 t A x1 x1 cd2 -5400000 L r y2 A x1 x1 3cd4 -5400000 L x1 b A x1 x1 0 -5400000 Z}",
        "plus" => "@adj=25000 " + Corner + "d=+- w 0 h;il=?: d l x1;ir=?: d r x2;it=?: d x1 t;ib=?: d y2 b;[il it ir ib]{M l x1 L x1 x1 L x1 t L x2 t L x2 x1 L r x1 L r y2 L x2 y2 L x2 b L x1 b L x1 y2 L l y2 Z}",
        "cube" => "@adj=25000 a=pin 0 adj 100000;y1=*/ ss a 100000;y4=+- b 0 y1;x4=+- r 0 y1;[l y1 x4 b]{- M l y1 L x4 y1 L x4 b L l b Z}{-D M x4 y1 L r t L r y4 L x4 b Z}{-L M l y1 L y1 t L r t L x4 y1 Z}{n M l y1 L y1 t L r t L r y4 L x4 b L l b Z M l y1 L x4 y1 L r t M x4 y1 L x4 b}",
        "can" => "@adj=25000 maxAdj=*/ 50000 h ss;a=pin 0 adj maxAdj;y1=*/ ss a 200000;y2=+- y1 y1 0;y3=+- b 0 y1;[l y2 r y3]{- M l y1 A wd2 y1 cd2 -10800000 L r y3 A wd2 y1 0 cd2 Z}{-l M l y1 A wd2 y1 cd2 cd2 A wd2 y1 0 cd2 Z}{n M r y1 A wd2 y1 0 cd2 A wd2 y1 cd2 cd2 L r y3 A wd2 y1 0 cd2 L l y1}",
        "bevel" => "@adj=12500 " + Corner + "[x1 x1 x2 y2]{- M x1 x1 L x2 x1 L x2 y2 L x1 y2 Z}{-L M l t L r t L x2 x1 L x1 x1 Z}{-D M l b L x1 y2 L x2 y2 L r b Z}{-l M l t L x1 x1 L x1 y2 L l b Z}{-d M r t L r b L x2 y2 L x2 x1 Z}{n " + Box + " M x1 x1 L x2 x1 L x2 y2 L x1 y2 Z M l t L x1 x1 M l b L x1 y2 M r t L x2 x1 M r b L x2 y2}",
        "frame" => "@adj1=12500 a1=pin 0 adj1 50000;x1=*/ ss a1 100000;x4=+- r 0 x1;y4=+- b 0 x1;[x1 x1 x4 y4]{" + Box + " M x1 x1 L x1 y4 L x4 y4 L x4 x1 Z}",
        "halfFrame" => "@adj1=33333 @adj2=33333 maxAdj2=*/ 100000 w ss;a2=pin 0 adj2 maxAdj2;x1=*/ ss a2 100000;g1=*/ h x1 w;g2=+- h 0 g1;maxAdj1=*/ 100000 g2 ss;a1=pin 0 adj1 maxAdj1;y1=*/ ss a1 100000;dx2=*/ y1 w h;x2=+- r 0 dx2;dy2=*/ x1 h w;y2=+- b 0 dy2;{M l t L r t L x2 y1 L x1 y1 L x1 y2 L l b Z}",
        "corner" => "@adj1=50000 @adj2=50000 maxAdj1=*/ 100000 h ss;maxAdj2=*/ 100000 w ss;a1=pin 0 adj1 maxAdj1;a2=pin 0 adj2 maxAdj2;x1=*/ ss a2 100000;dy1=*/ ss a1 100000;y1=+- b 0 dy1;d=+- w 0 h;it=?: d y1 t;ir=?: d r x1;[l it ir b]{M l t L x1 t L x1 y1 L r y1 L r b L l b Z}",
        "diagStripe" => "@adj=50000 a=pin 0 adj 100000;x2=*/ w a 100000;x3=+/ x2 r 2;y2=*/ h a 100000;y3=+/ y2 b 2;[l t x3 y3]{M l y2 L x2 t L r t L l b Z}",
        "foldedCorner" => "@adj=16667 a=pin 0 adj 50000;dy2=*/ ss a 100000;dy1=*/ dy2 1 5;x1=+- r 0 dy2;x2=+- x1 dy1 0;y2=+- b 0 dy2;y1=+- y2 dy1 0;[l t r y2]{- M l t L r t L r y2 L x1 b L l b Z}{-D M x1 b L x2 y1 L r y2 Z}{n M x1 b L x2 y1 L r y2 L x1 b L l b L l t L r t L r y2}",
        "lightningBolt" => "il=*/ w 8757 21600;it=*/ h 7437 21600;ir=*/ w 13917 21600;ib=*/ h 14277 21600;[il it ir ib]{21600x21600 M 8472 0 L 12860 6080 L 11050 6797 L 16577 12007 L 14767 12877 L 21600 21600 L 10012 14915 L 12222 13987 L 5022 9705 L 7602 8382 L 0 3890 Z}",
        "heart" => "dx1=*/ w 49 48;dx2=*/ w 10 48;x1=+- hc 0 dx1;x2=+- hc 0 dx2;x3=+- hc dx2 0;x4=+- hc dx1 0;y1=+- t 0 hd3;il=*/ w 1 6;ir=*/ w 5 6;ib=*/ h 2 3;[il hd4 ir ib]{M hc hd4 C x3 y1 x4 hd4 hc b C x1 hd4 x2 y1 hc hd4 Z}",
        "sun" => """
            @adj=25000 a=pin 12500 adj 46875;g0=+- 50000 0 a;g1=*/ g0 30274 32768;g2=*/ g0 12540 32768;g5=+- 50000 0 g1;g6=+- 50000 0 g2;g7=*/ g0 23170 32768;g8=+- 50000 g7 0;g9=+- 50000 0 g7;g10=*/ g5 3 4;g11=*/ g6 3 4;
            g12=+- g10 3662 0;g13=+- g11 3662 0;g14=+- g11 12500 0;g15=+- 100000 0 g10;g16=+- 100000 0 g12;g17=+- 100000 0 g13;g18=+- 100000 0 g14;ox1=*/ w 18436 21600;oy1=*/ h 3163 21600;ox2=*/ w 3163 21600;oy2=*/ h 18436 21600;
            x8=*/ w g8 100000;x9=*/ w g9 100000;x10=*/ w g10 100000;x12=*/ w g12 100000;x13=*/ w g13 100000;x14=*/ w g14 100000;x15=*/ w g15 100000;x16=*/ w g16 100000;x17=*/ w g17 100000;x18=*/ w g18 100000;x19=*/ w a 100000;wR=*/ w g0 100000;hR=*/ h g0 100000;
            y8=*/ h g8 100000;y9=*/ h g9 100000;y10=*/ h g10 100000;y12=*/ h g12 100000;y13=*/ h g13 100000;y14=*/ h g14 100000;y15=*/ h g15 100000;y16=*/ h g16 100000;y17=*/ h g17 100000;y18=*/ h g18 100000;[x9 y9 x8 y8]
            {M r vc L x15 y18 L x15 y14 Z M ox1 oy1 L x16 y13 L x17 y12 Z M hc t L x18 y10 L x14 y10 Z M ox2 oy1 L x13 y12 L x12 y13 Z M l vc L x10 y14 L x10 y18 Z M ox2 oy2 L x12 y17 L x13 y16 Z M hc b L x14 y15 L x18 y15 Z M ox1 oy2 L x17 y16 L x16 y17 Z M x19 vc A wR hR cd2 21600000 Z}
            """,
        "moon" => "@adj=50000 a=pin 0 adj 87500;g0=*/ ss a 100000;g0w=*/ g0 w ss;g1=+- ss 0 g0;g2=*/ g0 g0 g1;g3=*/ ss ss g1;g4=*/ g3 2 1;g5=+- g4 0 g2;g6=+- g5 0 g0;g6w=*/ g6 w ss;g7=*/ g5 1 2;g8=+- g7 0 g0;dy1=*/ g8 hd2 ss;g12=*/ g0 9598 32768;g12w=*/ g12 w ss;g13=+- ss 0 g12;q1=*/ ss ss 1;q2=*/ g13 g13 1;q3=+- q1 0 q2;q4=sqrt q3;dy4=*/ q4 hd2 ss;g15h=+- vc 0 dy4;g16h=+- vc dy4 0;g17w=+- g6w 0 g0w;g18w=*/ g17w 1 2;dx2p=+- g0w g18w w;dx2=*/ dx2p -1 1;dy2=*/ hd2 -1 1;stAng1=at2 dx2 dy2;enAngp1=at2 dx2 hd2;enAng1=+- enAngp1 0 21600000;swAng1=+- enAng1 0 stAng1;[g12w g15h g0w g16h]{M r b A w hd2 cd4 cd2 A g18w dy1 stAng1 swAng1 Z}",
        "smileyFace" => "@adj=4653 a=pin -4653 adj 4653;x1=*/ w 4969 21699;x2=*/ w 6215 21600;x3=*/ w 13135 21600;x4=*/ w 16640 21600;y1=*/ h 7570 21600;y3=*/ h 16515 21600;dy2=*/ h a 100000;y2=+- y3 0 dy2;y4=+- y3 dy2 0;dy3=*/ h a 50000;y5=+- y4 dy3 0;wR=*/ w 1125 21600;hR=*/ h 1125 21600;" + Round + "{- " + Circle + "}{D M x2 y1 A wR hR cd2 21600000 M x3 y1 A wR hR cd2 21600000}{n M x1 y2 Q hc y5 x4 y2}{n " + Circle + "}",
        "irregularSeal1" => "il=*/ w 4627 21600;it=*/ h 6320 21600;ir=*/ w 16702 21600;ib=*/ h 13937 21600;[il it ir ib]{21600x21600 M 10800 5800 L 14522 0 L 14155 5325 L 18380 4457 L 16702 7315 L 21097 8137 L 17607 10475 L 21600 13290 L 16837 12942 L 18145 18095 L 14020 14457 L 13247 19737 L 10532 14935 L 8485 21600 L 7715 15627 L 4762 17617 L 5667 13937 L 135 14587 L 3722 11775 L 0 8615 L 4627 7617 L 370 2295 L 7312 6320 L 8352 2295 Z}",
        "irregularSeal2" => "il=*/ w 5372 21600;it=*/ h 6382 21600;ir=*/ w 14640 21600;ib=*/ h 15935 21600;[il it ir ib]{21600x21600 M 11462 4342 L 14790 0 L 14525 5777 L 18007 3172 L 16380 6532 L 21600 6645 L 16985 9402 L 18270 11290 L 16380 12310 L 18877 15632 L 14640 14350 L 14942 17370 L 12180 15935 L 11612 18842 L 9872 17370 L 8700 19712 L 7527 18125 L 4917 21600 L 4805 18240 L 1285 17825 L 3330 15370 L 0 12877 L 3935 11592 L 1172 8270 L 5372 7817 L 4502 3625 L 8550 6382 L 9722 1887 Z}",
        "cloud" => CloudText + "{43200x43200 " + CloudArcs + "}{n 43200x43200 " + CloudInner + "}",
        "funnel" => "d=*/ ss 1 20;rw2=+- wd2 0 d;rh2=+- hd4 0 d;t1=cos wd2 480000;t2=sin hd4 480000;da=at2 t1 t2;da2=*/ da 2 1;stAng1=+- cd2 0 da;swAng1=+- cd2 da2 0;swAng3=+- cd2 0 da2;rw3=*/ wd2 1 4;rh3=*/ hd4 1 4;ct1=cos hd4 stAng1;st1=sin wd2 stAng1;m1=mod ct1 st1 0;n1=*/ wd2 hd4 m1;dx1=cos n1 stAng1;dy1=sin n1 stAng1;x1=+- hc dx1 0;y1=+- hd4 dy1 0;ct3=cos rh3 da;st3=sin rw3 da;m3=mod ct3 st3 0;n3=*/ rw3 rh3 m3;dx3=cos n3 da;dy3=sin n3 da;x3=+- hc dx3 0;vc3=+- b 0 rh3;y3=+- vc3 dy3 0;x2=+- wd2 0 rw2;{M x1 y1 A wd2 hd4 stAng1 swAng1 L x3 y3 A rw3 rh3 da swAng3 Z M x2 hd4 A rw2 rh2 cd2 -21600000 Z}",
        "gear6" => Gear(6, 15000, 3526),
        "gear9" => Gear(9, 10000, 1763),

        // ───────────── brackets ─────────────
        "leftBracket" => "@adj=8333 maxAdj=*/ 50000 h ss;a=pin 0 adj maxAdj;y1=*/ ss a 100000;dx1=cos w 2700000;dy1=sin y1 2700000;il=+- r 0 dx1;it=+- y1 0 dy1;ib=+- b dy1 y1;[il it r ib]{- M r b A w y1 cd4 cd4 L l y1 A w y1 cd2 cd4 Z}{n M r b A w y1 cd4 cd4 L l y1 A w y1 cd2 cd4}",
        "rightBracket" => "@adj=8333 maxAdj=*/ 50000 h ss;a=pin 0 adj maxAdj;y1=*/ ss a 100000;y2=+- b 0 y1;dx1=cos w 2700000;dy1=sin y1 2700000;ir=+- l dx1 0;it=+- y1 0 dy1;ib=+- b dy1 y1;[l it ir ib]{- M l t A w y1 3cd4 cd4 L r y2 A w y1 0 cd4 Z}{n M l t A w y1 3cd4 cd4 L r y2 A w y1 0 cd4}",
        "leftBrace" => Brace("y3=*/ h a2 100000;y4=+- y3 y1 0;il=+- r 0 dx1;[il it r ib]", "M r b A wd2 y1 cd4 cd4 L hc y4 A wd2 y1 0 -5400000 A wd2 y1 cd4 -5400000 L hc y1 A wd2 y1 cd2 cd4"),
        "rightBrace" => Brace("y3=*/ h a2 100000;y2=+- y3 0 y1;y4=+- b 0 y1;ir=+- l dx1 0;[l it ir ib]", "M l t A wd2 y1 3cd4 cd4 L hc y2 A wd2 y1 cd2 -5400000 A wd2 y1 3cd4 -5400000 L hc y4 A wd2 y1 0 cd4"),
        "bracketPair" => "@adj=16667 " + Corner + "il=*/ x1 29289 100000;ir=+- r 0 il;ib=+- b 0 il;[il il ir ib]{- " + RoundedBox + "}{n M x1 b A x1 x1 cd4 cd4 L l x1 A x1 x1 cd2 cd4 M x2 t A x1 x1 3cd4 cd4 L r y2 A x1 x1 0 cd4}",
        "bracePair" => "@adj=8333 a=pin 0 adj 25000;x1=*/ ss a 100000;x2=*/ ss a 50000;x3=+- r 0 x2;x4=+- r 0 x1;y2=+- vc 0 x1;y3=+- vc x1 0;y4=+- b 0 x1;it=*/ x1 29289 100000;il=+- x1 it 0;ir=+- r 0 il;ib=+- b 0 it;[il it ir ib]{- M x2 b A x1 x1 cd4 cd4 L x1 y3 A x1 x1 0 -5400000 A x1 x1 cd4 -5400000 L x1 x1 A x1 x1 cd2 cd4 L x3 t A x1 x1 3cd4 cd4 L x4 y2 A x1 x1 cd2 -5400000 A x1 x1 3cd4 -5400000 L x4 y4 A x1 x1 0 cd4 Z}{n M x2 b A x1 x1 cd4 cd4 L x1 y3 A x1 x1 0 -5400000 A x1 x1 cd4 -5400000 L x1 x1 A x1 x1 cd2 cd4 M x3 t A x1 x1 3cd4 cd4 L x4 y2 A x1 x1 cd2 -5400000 A x1 x1 3cd4 -5400000 L x4 y4 A x1 x1 0 cd4}",

        // ───────────── arrows ─────────────
        "rightArrow" => "@adj1=50000 @adj2=50000 maxAdj2=*/ 100000 w ss;a1=pin 0 adj1 100000;a2=pin 0 adj2 maxAdj2;dx1=*/ ss a2 100000;x1=+- r 0 dx1;dy1=*/ h a1 200000;y1=+- vc 0 dy1;y2=+- vc dy1 0;dx2=*/ y1 dx1 hd2;x2=+- x1 dx2 0;[l y1 x2 y2]{M l y1 L x1 y1 L x1 t L r vc L x1 b L x1 y2 L l y2 Z}",
        "leftArrow" => "@adj1=50000 @adj2=50000 maxAdj2=*/ 100000 w ss;a1=pin 0 adj1 100000;a2=pin 0 adj2 maxAdj2;x2=*/ ss a2 100000;dy1=*/ h a1 200000;y1=+- vc 0 dy1;y2=+- vc dy1 0;dx1=*/ y1 x2 hd2;x1=+- x2 0 dx1;[x1 y1 r y2]{M l vc L x2 t L x2 y1 L r y1 L r y2 L x2 y2 L x2 b Z}",
        "upArrow" => "@adj1=50000 @adj2=50000 maxAdj2=*/ 100000 h ss;a1=pin 0 adj1 100000;a2=pin 0 adj2 maxAdj2;y2=*/ ss a2 100000;dx1=*/ w a1 200000;x1=+- hc 0 dx1;x2=+- hc dx1 0;dy1=*/ x1 y2 wd2;y1=+- y2 0 dy1;[x1 y1 x2 b]{M l y2 L hc t L r y2 L x2 y2 L x2 b L x1 b L x1 y2 Z}",
        "downArrow" => "@adj1=50000 @adj2=50000 maxAdj2=*/ 100000 h ss;a1=pin 0 adj1 100000;a2=pin 0 adj2 maxAdj2;dy1=*/ ss a2 100000;y1=+- b 0 dy1;dx1=*/ w a1 200000;x1=+- hc 0 dx1;x2=+- hc dx1 0;dy2=*/ x1 dy1 wd2;y2=+- y1 dy2 0;[x1 t x2 y2]{M l y1 L x1 y1 L x1 t L x2 t L x2 y1 L r y1 L hc b Z}",
        "stripedRightArrow" => "@adj1=50000 @adj2=50000 maxAdj2=*/ 84375 w ss;a1=pin 0 adj1 100000;a2=pin 0 adj2 maxAdj2;x4=*/ ss 5 32;dx5=*/ ss a2 100000;x5=+- r 0 dx5;dy1=*/ h a1 200000;y1=+- vc 0 dy1;y2=+- vc dy1 0;dx6=*/ dy1 dx5 hd2;x6=+- r 0 dx6;[x4 y1 x6 y2]{M l y1 L ssd32 y1 L ssd32 y2 L l y2 Z M ssd16 y1 L ssd8 y1 L ssd8 y2 L ssd16 y2 Z M x4 y1 L x5 y1 L x5 t L r vc L x5 b L x5 y2 L x4 y2 Z}",
        "notchedRightArrow" => "@adj1=50000 @adj2=50000 maxAdj2=*/ 100000 w ss;a1=pin 0 adj1 100000;a2=pin 0 adj2 maxAdj2;dx2=*/ ss a2 100000;x2=+- r 0 dx2;dy1=*/ h a1 200000;y1=+- vc 0 dy1;y2=+- vc dy1 0;x1=*/ dy1 dx2 hd2;x3=+- r 0 x1;[x1 y1 x3 y2]{M l y1 L x2 y1 L x2 t L r vc L x2 b L x2 y2 L l y2 L x1 vc Z}",
        "leftRightArrow" => "@adj1=50000 @adj2=50000 maxAdj2=*/ 50000 w ss;a1=pin 0 adj1 100000;a2=pin 0 adj2 maxAdj2;x2=*/ ss a2 100000;x3=+- r 0 x2;dy=*/ h a1 200000;y1=+- vc 0 dy;y2=+- vc dy 0;dx1=*/ y1 x2 hd2;x1=+- x2 0 dx1;x4=+- x3 dx1 0;[x1 y1 x4 y2]{M l vc L x2 t L x2 y1 L x3 y1 L x3 t L r vc L x3 b L x3 y2 L x2 y2 L x2 b Z}",
        "upDownArrow" => "@adj1=50000 @adj2=50000 maxAdj2=*/ 50000 h ss;a1=pin 0 adj1 100000;a2=pin 0 adj2 maxAdj2;y2=*/ ss a2 100000;y3=+- b 0 y2;dx1=*/ w a1 200000;x1=+- hc 0 dx1;x2=+- hc dx1 0;dy1=*/ x1 y2 wd2;y1=+- y2 0 dy1;y4=+- y3 dy1 0;[x1 y1 x2 y4]{M l y2 L hc t L r y2 L x2 y2 L x2 y3 L r y3 L hc b L l y3 L x1 y3 L x1 y2 Z}",
        "leftUpArrow" => "@adj1=25000 @adj2=25000 @adj3=25000 a2=pin 0 adj2 50000;maxAdj1=*/ a2 2 1;a1=pin 0 adj1 maxAdj1;maxAdj3=+- 100000 0 maxAdj1;a3=pin 0 adj3 maxAdj3;x1=*/ ss a3 100000;dx2=*/ ss a2 50000;x2=+- r 0 dx2;y2=+- b 0 dx2;dx4=*/ ss a2 100000;x4=+- r 0 dx4;y4=+- b 0 dx4;dx3=*/ ss a1 200000;x3=+- x4 0 dx3;x5=+- x4 dx3 0;y3=+- y4 0 dx3;y5=+- y4 dx3 0;il=*/ dx3 x1 dx4;[il y3 x4 y5]{M l y4 L x1 y2 L x1 y3 L x3 y3 L x3 x1 L x2 x1 L x4 t L r x1 L x5 x1 L x5 y5 L x1 y5 L x1 b Z}",
        "leftRightUpArrow" => "@adj1=25000 @adj2=25000 @adj3=25000 a2=pin 0 adj2 50000;maxAdj1=*/ a2 2 1;a1=pin 0 adj1 maxAdj1;q1=+- 100000 0 maxAdj1;maxAdj3=*/ q1 1 2;a3=pin 0 adj3 maxAdj3;x1=*/ ss a3 100000;dx2=*/ ss a2 100000;x2=+- hc 0 dx2;x5=+- hc dx2 0;dx3=*/ ss a1 200000;x3=+- hc 0 dx3;x4=+- hc dx3 0;x6=+- r 0 x1;dy2=*/ ss a2 50000;y2=+- b 0 dy2;y4=+- b 0 dx2;y3=+- y4 0 dx3;y5=+- y4 dx3 0;il=*/ dx3 x1 dx2;ir=+- r 0 il;[il y3 ir y5]{M l y4 L x1 y2 L x1 y3 L x3 y3 L x3 x1 L x2 x1 L hc t L x5 x1 L x4 x1 L x4 y3 L x6 y3 L x6 y2 L r y4 L x6 b L x6 y5 L x1 y5 L x1 b Z}",
        "quadArrow" => "@adj1=22500 @adj2=22500 @adj3=22500 a2=pin 0 adj2 50000;maxAdj1=*/ a2 2 1;a1=pin 0 adj1 maxAdj1;q1=+- 100000 0 maxAdj1;maxAdj3=*/ q1 1 2;a3=pin 0 adj3 maxAdj3;x1=*/ ss a3 100000;dx2=*/ ss a2 100000;x2=+- hc 0 dx2;x5=+- hc dx2 0;dx3=*/ ss a1 200000;x3=+- hc 0 dx3;x4=+- hc dx3 0;x6=+- r 0 x1;y2=+- vc 0 dx2;y5=+- vc dx2 0;y3=+- vc 0 dx3;y4=+- vc dx3 0;y6=+- b 0 x1;il=*/ dx3 x1 dx2;ir=+- r 0 il;[il y3 ir y4]{M l vc L x1 y2 L x1 y3 L x3 y3 L x3 x1 L x2 x1 L hc t L x5 x1 L x4 x1 L x4 y3 L x6 y3 L x6 y2 L r vc L x6 y5 L x6 y4 L x4 y4 L x4 y6 L x5 y6 L hc b L x2 y6 L x3 y6 L x3 y4 L x1 y4 L x1 y5 Z}",
        "bentUpArrow" => "@adj1=25000 @adj2=25000 @adj3=25000 a1=pin 0 adj1 50000;a2=pin 0 adj2 50000;a3=pin 0 adj3 50000;y1=*/ ss a3 100000;dx1=*/ ss a2 50000;x1=+- r 0 dx1;dx3=*/ ss a2 100000;x3=+- r 0 dx3;dx2=*/ ss a1 200000;x2=+- x3 0 dx2;x4=+- x3 dx2 0;dy2=*/ ss a1 100000;y2=+- b 0 dy2;[l y2 x4 b]{M l y2 L x2 y2 L x2 y1 L x1 y1 L x3 t L r y1 L x4 y1 L x4 b L l b Z}",
        "bentArrow" => "@adj1=25000 @adj2=25000 @adj3=25000 @adj4=43750 a2=pin 0 adj2 50000;maxAdj1=*/ a2 2 1;a1=pin 0 adj1 maxAdj1;a3=pin 0 adj3 50000;th=*/ ss a1 100000;aw2=*/ ss a2 100000;th2=*/ th 1 2;dh2=+- aw2 0 th2;ah=*/ ss a3 100000;bw=+- r 0 ah;bh=+- b 0 dh2;bs=min bw bh;maxAdj4=*/ 100000 bs ss;a4=pin 0 adj4 maxAdj4;bd=*/ ss a4 100000;bd3=+- bd 0 th;bd2=max bd3 0;x3=+- th bd2 0;x4=+- r 0 ah;y3=+- dh2 th 0;y4=+- y3 dh2 0;y5=+- dh2 bd 0;{M l b L l y5 A bd bd cd2 cd4 L x4 dh2 L x4 t L r aw2 L x4 y4 L x4 y3 L x3 y3 A bd2 bd2 3cd4 -5400000 L th b Z}",
        "uturnArrow" => "@adj1=25000 @adj2=25000 @adj3=25000 @adj4=43750 @adj5=75000 a2=pin 0 adj2 25000;maxAdj1=*/ a2 2 1;a1=pin 0 adj1 maxAdj1;q2=*/ a1 ss h;q3=+- 100000 0 q2;maxAdj3=*/ q3 h ss;a3=pin 0 adj3 maxAdj3;q1=+- a3 a1 0;minAdj5=*/ q1 ss h;a5=pin minAdj5 adj5 100000;th=*/ ss a1 100000;aw2=*/ ss a2 100000;th2=*/ th 1 2;dh2=+- aw2 0 th2;y5=*/ h a5 100000;ah=*/ ss a3 100000;y4=+- y5 0 ah;x9=+- r 0 dh2;bw=*/ x9 1 2;bs=min bw y4;maxAdj4=*/ bs 100000 ss;a4=pin 0 adj4 maxAdj4;bd=*/ ss a4 100000;bd3=+- bd 0 th;bd2=max bd3 0;x3=+- th bd2 0;x8=+- r 0 aw2;x6=+- x8 0 aw2;x7=+- x6 dh2 0;x4=+- x9 0 bd;{M l b L l bd A bd bd cd2 cd4 L x4 t A bd bd 3cd4 cd4 L x9 y4 L r y4 L x8 y5 L x6 y4 L x7 y4 L x7 x3 A bd2 bd2 0 -5400000 L x3 th A bd2 bd2 3cd4 -5400000 L th b Z}",
        "circularArrow" => Circular(1, "1142319", "20457681", "10800000"),
        "leftCircularArrow" => Circular(-1, "-1142319", "1142319", "10800000"),
        "leftRightCircularArrow" => Circular(0, "1142319", "20457681", "11942319"),
        "swooshArrow" => "@adj1=25000 @adj2=16667 a1=pin 1 adj1 75000;maxAdj2=*/ 70000 w ss;a2=pin 0 adj2 maxAdj2;ad1=*/ h a1 100000;ad2=*/ ss a2 100000;xB=+- r 0 ad2;yB=val ssd8;dx0=*/ ssd8 1 3;xC=+- xB 0 dx0;yF=+- yB ad1 0;xF=+- xB dx0 0;yD=+- yF ssd8 0;yE=+/ yB yF 2;xP=*/ w 1 6;yP=*/ h 1 3;{M l b Q xP yP xB yB L xC t L r yE L xF yD L xF yF Q wd4 hd2 l b Z}",
        "curvedRightArrow" => """
            @adj1=25000 @adj2=50000 @adj3=25000 maxAdj2=*/ 50000 h ss;a2=pin 0 adj2 maxAdj2;a1=pin 0 adj1 a2;th=*/ ss a1 100000;aw=*/ ss a2 100000;q1=+/ th aw 4;hR=+- hd2 0 q1;q7=*/ hR 2 1;q8=*/ q7 q7 1;q9=*/ th th 1;q10=+- q8 0 q9;q11=sqrt q10;idx=*/ q11 w q7;
            maxAdj3=*/ 100000 idx ss;a3=pin 0 adj3 maxAdj3;ah=*/ ss a3 100000;y3=+- hR th 0;q2=*/ w w 1;q3=*/ ah ah 1;q4=+- q2 0 q3;q5=sqrt q4;dy=*/ q5 hR w;y5=+- hR dy 0;y7=+- y3 dy 0;q6=+- aw 0 th;dh=*/ q6 1 2;y4=+- y5 0 dh;y8=+- y7 dh 0;aw2=*/ aw 1 2;y6=+- b 0 aw2;
            x1=+- r 0 ah;swAng=at2 ah dy;stAng=+- cd2 0 swAng;mswAng=+- 0 0 swAng;q12=*/ th 1 2;dang2=at2 idx q12;swAng2=+- dang2 0 cd4;swAng3=+- cd4 dang2 0;stAng3=+- cd2 0 dang2;
            {- M l hR A w hR cd2 mswAng L x1 y4 L r y6 L x1 y8 L x1 y7 A w hR stAng swAng Z}{-D M r th A w hR 3cd4 swAng2 A w hR stAng3 swAng3 Z}
            {n M l hR A w hR cd2 mswAng L x1 y4 L r y6 L x1 y8 L x1 y7 A w hR stAng swAng L l hR A w hR cd2 cd4 L r th A w hR 3cd4 swAng2}
            """,
        "homePlate" => "@adj=50000 maxAdj=*/ 100000 w ss;a=pin 0 adj maxAdj;dx1=*/ ss a 100000;x1=+- r 0 dx1;ir=+/ x1 r 2;[l t ir b]{M l t L x1 t L r vc L x1 b L l b Z}",
        "chevron" => "@adj=50000 maxAdj=*/ 100000 w ss;a=pin 0 adj maxAdj;x1=*/ ss a 100000;x2=+- r 0 x1;dx=+- x2 0 x1;il=?: dx x1 l;ir=?: dx x2 r;[il t ir b]{M l t L x2 t L r vc L x2 b L l b L x1 vc Z}",
        "rightArrowCallout" => SideCallout("dx3=*/ ss a3 100000;x3=+- r 0 dx3;x2=*/ w a4 100000;[l t x2 b]{M l t L x2 t L x2 y2 L x3 y2 L x3 y1 L r vc L x3 y4 L x3 y3 L x2 y3 L x2 b L l b Z}"),
        "leftArrowCallout" => SideCallout("x1=*/ ss a3 100000;dx2=*/ w a4 100000;x2=+- r 0 dx2;[x2 t r b]{M l vc L x1 y1 L x1 y2 L x2 y2 L x2 t L r t L r b L x2 b L x2 y3 L x1 y3 L x1 y4 Z}"),
        "upArrowCallout" => UprightCallout("y1=*/ ss a3 100000;dy2=*/ h a4 100000;y2=+- b 0 dy2;[l y2 r b]{M l y2 L x2 y2 L x2 y1 L x1 y1 L hc t L x4 y1 L x3 y1 L x3 y2 L r y2 L r b L l b Z}"),
        "downArrowCallout" => UprightCallout("dy3=*/ ss a3 100000;y3=+- b 0 dy3;y2=*/ h a4 100000;[l t r y2]{M l t L r t L r y2 L x3 y2 L x3 y3 L x4 y3 L hc b L x1 y3 L x2 y3 L x2 y2 L l y2 Z}"),
        "leftRightArrowCallout" => "@adj1=25000 @adj2=25000 @adj3=25000 @adj4=48123 maxAdj2=*/ 50000 h ss;a2=pin 0 adj2 maxAdj2;maxAdj1=*/ a2 2 1;a1=pin 0 adj1 maxAdj1;maxAdj3=*/ 50000 w ss;a3=pin 0 adj3 maxAdj3;q2=*/ a3 ss wd2;maxAdj4=+- 100000 0 q2;a4=pin 0 adj4 maxAdj4;dy1=*/ ss a2 100000;dy2=*/ ss a1 200000;y1=+- vc 0 dy1;y2=+- vc 0 dy2;y3=+- vc dy2 0;y4=+- vc dy1 0;x1=*/ ss a3 100000;x4=+- r 0 x1;dx2=*/ w a4 200000;x2=+- hc 0 dx2;x3=+- hc dx2 0;[x2 t x3 b]{M l vc L x1 y1 L x1 y2 L x2 y2 L x2 t L x3 t L x3 y2 L x4 y2 L x4 y1 L r vc L x4 y4 L x4 y3 L x3 y3 L x3 b L x2 b L x2 y3 L x1 y3 L x1 y4 Z}",
        "upDownArrowCallout" => "@adj1=25000 @adj2=25000 @adj3=25000 @adj4=48123 maxAdj2=*/ 50000 w ss;a2=pin 0 adj2 maxAdj2;maxAdj1=*/ a2 2 1;a1=pin 0 adj1 maxAdj1;maxAdj3=*/ 50000 h ss;a3=pin 0 adj3 maxAdj3;q2=*/ a3 ss hd2;maxAdj4=+- 100000 0 q2;a4=pin 0 adj4 maxAdj4;dx1=*/ ss a2 100000;dx2=*/ ss a1 200000;x1=+- hc 0 dx1;x2=+- hc 0 dx2;x3=+- hc dx2 0;x4=+- hc dx1 0;y1=*/ ss a3 100000;y4=+- b 0 y1;dy2=*/ h a4 200000;y2=+- vc 0 dy2;y3=+- vc dy2 0;[l y2 r y3]{M l y2 L x2 y2 L x2 y1 L x1 y1 L hc t L x4 y1 L x3 y1 L x3 y2 L r y2 L r y3 L x3 y3 L x3 y4 L x4 y4 L hc b L x1 y4 L x2 y4 L x2 y3 L l y3 Z}",
        "quadArrowCallout" => "@adj1=18515 @adj2=18515 @adj3=18515 @adj4=48123 a2=pin 0 adj2 50000;maxAdj1=*/ a2 2 1;a1=pin 0 adj1 maxAdj1;maxAdj3=+- 50000 0 a2;a3=pin 0 adj3 maxAdj3;q2=*/ a3 2 1;maxAdj4=+- 100000 0 q2;a4=pin a1 adj4 maxAdj4;dx2=*/ ss a2 100000;dx3=*/ ss a1 200000;ah=*/ ss a3 100000;dx1=*/ w a4 200000;dy1=*/ h a4 200000;x8=+- r 0 ah;x2=+- hc 0 dx1;x7=+- hc dx1 0;x3=+- hc 0 dx2;x6=+- hc dx2 0;x4=+- hc 0 dx3;x5=+- hc dx3 0;y8=+- b 0 ah;y2=+- vc 0 dy1;y7=+- vc dy1 0;y3=+- vc 0 dx2;y6=+- vc dx2 0;y4=+- vc 0 dx3;y5=+- vc dx3 0;[x2 y2 x7 y7]{M l vc L ah y3 L ah y4 L x2 y4 L x2 y2 L x4 y2 L x4 ah L x3 ah L hc t L x6 ah L x5 ah L x5 y2 L x7 y2 L x7 y4 L x8 y4 L x8 y3 L r vc L x8 y6 L x8 y5 L x7 y5 L x7 y7 L x5 y7 L x5 y8 L x6 y8 L hc b L x3 y8 L x4 y8 L x4 y7 L x2 y7 L x2 y5 L ah y5 L ah y6 Z}",

        // ───────────── stars and banners ─────────────
        "star4" => "@adj=12500 a=pin 0 adj 50000;iwd2=*/ wd2 a 50000;ihd2=*/ hd2 a 50000;sdx=cos iwd2 2700000;sdy=sin ihd2 2700000;sx1=+- hc 0 sdx;sx2=+- hc sdx 0;sy1=+- vc 0 sdy;sy2=+- vc sdy 0;[sx1 sy1 sx2 sy2]{M l vc L sx1 sy1 L hc t L sx2 sy1 L r vc L sx2 sy2 L hc b L sx1 sy2 Z}",
        "star5" => "@adj=19098 @hf=105146 @vf=110557 a=pin 0 adj 50000;swd2=*/ wd2 hf 100000;shd2=*/ hd2 vf 100000;svc=*/ vc vf 100000;dx1=cos swd2 1080000;dx2=cos swd2 18360000;dy1=sin shd2 1080000;dy2=sin shd2 18360000;x1=+- hc 0 dx1;x2=+- hc 0 dx2;x3=+- hc dx2 0;x4=+- hc dx1 0;y1=+- svc 0 dy1;y2=+- svc 0 dy2;iwd2=*/ swd2 a 50000;ihd2=*/ shd2 a 50000;sdx1=cos iwd2 20520000;sdx2=cos iwd2 3240000;sdy1=sin ihd2 3240000;sdy2=sin ihd2 20520000;sx1=+- hc 0 sdx1;sx2=+- hc 0 sdx2;sx3=+- hc sdx2 0;sx4=+- hc sdx1 0;sy1=+- svc 0 sdy1;sy2=+- svc 0 sdy2;sy3=+- svc ihd2 0;[sx1 sy1 sx4 sy3]{M x1 y1 L sx2 sy1 L hc t L sx3 sy1 L x4 y1 L sx4 sy2 L x3 y2 L hc sy3 L x2 y2 L sx1 sy2 Z}",
        "star6" => "@adj=28868 @hf=115470 a=pin 0 adj 50000;swd2=*/ wd2 hf 100000;dx1=cos swd2 1800000;x1=+- hc 0 dx1;x2=+- hc dx1 0;y2=+- vc hd4 0;iwd2=*/ swd2 a 50000;ihd2=*/ hd2 a 50000;sdx2=*/ iwd2 1 2;sx1=+- hc 0 iwd2;sx2=+- hc 0 sdx2;sx3=+- hc sdx2 0;sx4=+- hc iwd2 0;sdy1=sin ihd2 3600000;sy1=+- vc 0 sdy1;sy2=+- vc sdy1 0;[sx1 sy1 sx4 sy2]{M x1 hd4 L sx2 sy1 L hc t L sx3 sy1 L x2 hd4 L sx4 vc L x2 y2 L sx3 sy2 L hc b L sx2 sy2 L x1 y2 L sx1 vc Z}",
        "star7" => "@adj=34601 @hf=102572 @vf=105210 a=pin 0 adj 50000;swd2=*/ wd2 hf 100000;shd2=*/ hd2 vf 100000;svc=*/ vc vf 100000;dx1=*/ swd2 97493 100000;dx2=*/ swd2 78183 100000;dx3=*/ swd2 43388 100000;dy1=*/ shd2 62349 100000;dy2=*/ shd2 22252 100000;dy3=*/ shd2 90097 100000;x1=+- hc 0 dx1;x2=+- hc 0 dx2;x3=+- hc 0 dx3;x4=+- hc dx3 0;x5=+- hc dx2 0;x6=+- hc dx1 0;y1=+- svc 0 dy1;y2=+- svc dy2 0;y3=+- svc dy3 0;iwd2=*/ swd2 a 50000;ihd2=*/ shd2 a 50000;sdx1=*/ iwd2 97493 100000;sdx2=*/ iwd2 78183 100000;sdx3=*/ iwd2 43388 100000;sx1=+- hc 0 sdx1;sx2=+- hc 0 sdx2;sx3=+- hc 0 sdx3;sx4=+- hc sdx3 0;sx5=+- hc sdx2 0;sx6=+- hc sdx1 0;sdy1=*/ ihd2 90097 100000;sdy2=*/ ihd2 22252 100000;sdy3=*/ ihd2 62349 100000;sy1=+- svc 0 sdy1;sy2=+- svc 0 sdy2;sy3=+- svc sdy3 0;sy4=+- svc ihd2 0;[sx2 sy1 sx5 sy3]{M x1 y2 L sx1 sy2 L x2 y1 L sx3 sy1 L hc t L sx4 sy1 L x5 y1 L sx6 sy2 L x6 y2 L sx5 sy3 L x4 y3 L hc sy4 L x3 y3 L sx2 sy3 Z}",
        "star8" => Star(8, 37500, 100000),
        "star10" => Star(10, 42533, 105146),
        "star12" => Star(12, 37500, 100000),
        "star16" => Star(16, 37500, 100000),
        "star24" => Star(24, 37500, 100000),
        "star32" => Star(32, 37500, 100000),
        "ribbon" => "@adj1=16667 @adj2=50000 a1=pin 0 adj1 33333;a2=pin 25000 adj2 75000;x10=+- r 0 wd8;dx2=*/ w a2 200000;x2=+- hc 0 dx2;x9=+- hc dx2 0;x3=+- x2 wd32 0;x8=+- x9 0 wd32;x5=+- x2 wd8 0;x6=+- x9 0 wd8;x4=+- x5 0 wd32;x7=+- x6 wd32 0;y1=*/ h a1 200000;y2=*/ h a1 100000;y4=+- b 0 y2;y3=*/ y4 1 2;hR=*/ h a1 400000;y5=+- b 0 hR;y6=+- y2 0 hR;[x2 y2 x9 b]{- " + RibbonOutline + "}{-D M x5 hR A wd32 hR 0 cd4 L x3 y1 A wd32 hR 3cd4 -10800000 L x5 y2 Z M x6 hR A wd32 hR cd2 -5400000 L x8 y1 A wd32 hR 3cd4 cd2 L x6 y2 Z}{n " + RibbonOutline + " M x5 hR L x5 y2 M x6 y2 L x6 hR M x2 y4 L x2 y6 M x9 y6 L x9 y4}",
        "ellipseRibbon" => "@adj1=25000 @adj2=50000 @adj3=12500 a1=pin 0 adj1 100000;a2=pin 25000 adj2 75000;q10=+- 100000 0 a1;q11=*/ q10 1 2;q12=+- a1 0 q11;minAdj3=max 0 q12;a3=pin minAdj3 adj3 a1;dx2=*/ w a2 200000;x2=+- hc 0 dx2;x3=+- x2 wd8 0;x4=+- r 0 x3;x5=+- r 0 x2;x6=+- r 0 wd8;dy1=*/ h a3 100000;f1=*/ 4 dy1 w;q1=*/ x3 x3 w;q2=+- x3 0 q1;y1=*/ f1 q2 1;cx1=*/ x3 1 2;cy1=*/ f1 cx1 1;cx2=+- r 0 cx1;qq=*/ h a1 100000;dy3=+- qq 0 dy1;q3=*/ x2 x2 w;q4=+- x2 0 q3;q5=*/ f1 q4 1;y3=+- q5 dy3 0;q6=+- dy1 dy3 y3;q7=+- q6 dy1 0;cy3=+- q7 dy3 0;rh=+- b 0 qq;q8=*/ dy1 14 16;y2=+/ q8 rh 2;y5=+- q5 rh 0;y6=+- y3 rh 0;cx4=*/ x2 1 2;q9=*/ f1 cx4 1;cy4=+- q9 rh 0;cx5=+- r 0 cx4;cy6=+- cy3 rh 0;y7=+- y1 dy3 0;cy7=+- qq qq y7;[x2 qq x5 y6]{- " + EllipseRibbonOutline + "}{-D M x3 y7 L x3 y1 L x2 y3 Q hc cy3 x5 y3 L x4 y1 L x4 y7 Q hc cy7 x3 y7 Z}{n " + EllipseRibbonOutline + " M x2 y5 L x2 y3 M x5 y3 L x5 y5 M x3 y1 L x3 y7 M x4 y7 L x4 y1}",
        "leftRightRibbon" => "@adj1=50000 @adj2=50000 @adj3=16667 a3=pin 0 adj3 33333;maxAdj1=+- 100000 0 a3;a1=pin 0 adj1 maxAdj1;w1=+- wd2 0 wd32;maxAdj2=*/ 100000 w1 ss;a2=pin 0 adj2 maxAdj2;x1=*/ ss a2 100000;x4=+- r 0 x1;dy1=*/ h a1 200000;dy2=*/ h a3 -200000;ly1=+- vc dy2 dy1;ry4=+- vc dy1 dy2;ly2=+- ly1 dy1 0;ry3=+- b 0 ly2;ly4=*/ ly2 2 1;ry1=+- b 0 ly4;ly3=+- ly4 0 ly1;ry2=+- b 0 ly3;hR=*/ a3 ss 400000;x2=+- hc 0 wd32;x3=+- hc wd32 0;y1=+- ly1 hR 0;y2=+- ry2 0 hR;[x1 ly1 x4 ry4]{- " + LeftRightRibbonOutline + "}{-D M x3 y1 A wd32 hR 0 cd4 A wd32 hR 3cd4 -10800000 L x3 ry2 Z}{n " + LeftRightRibbonOutline + " M x3 y1 L x3 ry2 M x2 y2 L x2 ly3}",
        "verticalScroll" => "@adj=12500 a=pin 0 adj 25000;ch=*/ ss a 100000;ch2=*/ ch 1 2;ch4=*/ ch 1 4;x3=+- ch ch2 0;x4=+- ch ch 0;x6=+- r 0 ch;x7=+- r 0 ch2;y3=+- b 0 ch;y4=+- b 0 ch2;[ch ch x6 y4]{- M ch2 b A ch2 ch2 cd4 -5400000 L ch2 y4 A ch4 ch4 cd4 -10800000 L ch y3 L ch ch2 A ch2 ch2 cd2 cd4 L x7 t A ch2 ch2 3cd4 cd2 L x6 ch L x6 y4 A ch2 ch2 0 cd4 Z M x4 ch2 A ch2 ch2 0 cd4 A ch4 ch4 cd4 cd2 Z}{-D M x4 ch2 A ch2 ch2 0 cd4 A ch4 ch4 cd4 cd2 Z M ch y4 A ch2 ch2 0 3cd4 A ch4 ch4 3cd4 cd2 Z}{n M ch y3 L ch ch2 A ch2 ch2 cd2 cd4 L x7 t A ch2 ch2 3cd4 cd2 L x6 ch L x6 y4 A ch2 ch2 0 cd4 L ch2 b A ch2 ch2 cd4 cd2 Z M x3 t A ch2 ch2 3cd4 cd2 A ch4 ch4 cd4 cd2 L x4 ch2 M x6 ch L x3 ch M ch2 y3 A ch4 ch4 3cd4 cd2 L ch y4 M ch2 b A ch2 ch2 cd4 -5400000 L ch y3}",
        "wave" => "@adj1=12500 @adj2=0 a1=pin 0 adj1 20000;a2=pin -10000 adj2 10000;y1=*/ h a1 100000;dy2=*/ y1 10 3;y2=+- y1 0 dy2;y3=+- y1 dy2 0;y4=+- b 0 y1;y5=+- y4 0 dy2;y6=+- y4 dy2 0;of2=*/ w a2 50000;dx2=?: of2 0 of2;x2=+- l 0 dx2;dx5=?: of2 of2 0;x5=+- r 0 dx5;dx3=+/ dx2 x5 3;x3=+- x2 dx3 0;x4=+/ x3 x5 2;x6=+- l dx5 0;x10=+- r dx2 0;x7=+- x6 dx3 0;x8=+/ x7 x10 2;il=max x2 x6;ir=min x5 x10;it=*/ h a1 50000;ib=+- b 0 it;[il it ir ib]{M x2 y1 C x3 y2 x4 y3 x5 y1 L x10 y4 C x8 y6 x7 y5 x6 y4 Z}",
        "doubleWave" => "@adj1=6250 @adj2=0 a1=pin 0 adj1 12500;a2=pin -10000 adj2 10000;y1=*/ h a1 100000;dy2=*/ y1 10 3;y2=+- y1 0 dy2;y3=+- y1 dy2 0;y4=+- b 0 y1;y5=+- y4 0 dy2;y6=+- y4 dy2 0;of2=*/ w a2 50000;dx2=?: of2 0 of2;x2=+- l 0 dx2;dx8=?: of2 of2 0;x8=+- r 0 dx8;dx3=+/ dx2 x8 6;x3=+- x2 dx3 0;dx4=+/ dx2 x8 3;x4=+- x2 dx4 0;x5=+/ x2 x8 2;x6=+- x5 dx3 0;x7=+/ x6 x8 2;x9=+- l dx8 0;x15=+- r dx2 0;x10=+- x9 dx3 0;x11=+- x9 dx4 0;x12=+/ x9 x15 2;x13=+- x12 dx3 0;x14=+/ x13 x15 2;il=max x2 x9;ir=min x8 x15;it=*/ h a1 50000;ib=+- b 0 it;[il it ir ib]{M x2 y1 C x3 y2 x4 y3 x5 y1 C x6 y2 x7 y3 x8 y1 L x15 y4 C x14 y6 x13 y5 x12 y4 C x11 y6 x10 y5 x9 y4 Z}",

        // ───────────── callouts ─────────────
        "wedgeRectCallout" => "@adj1=-20833 @adj2=62500 " + Wedge + "{M l t L x1 t L xt yt L x2 t L r t L r y1 L xr yr L r y2 L r b L x2 b L xb yb L x1 b L l b L l y2 L xl yl L l y1 Z}",
        "wedgeRoundRectCallout" => "@adj1=-20833 @adj2=62500 @adj3=16667 " + Wedge + "u1=*/ ss adj3 100000;u2=+- r 0 u1;v2=+- b 0 u1;il=*/ u1 29289 100000;ir=+- r 0 il;ib=+- b 0 il;[il il ir ib]{M l u1 A u1 u1 cd2 cd4 L x1 t L xt yt L x2 t L u2 t A u1 u1 3cd4 cd4 L r y1 L xr yr L r y2 L r v2 A u1 u1 0 cd4 L x2 b L xb yb L x1 b L u1 b A u1 u1 cd4 cd4 L l y2 L xl yl L l y1 Z}",
        "wedgeEllipseCallout" => "@adj1=-20833 @adj2=62500 dxPos=*/ w adj1 100000;dyPos=*/ h adj2 100000;xPos=+- hc dxPos 0;yPos=+- vc dyPos 0;sdx=*/ dxPos h 1;sdy=*/ dyPos w 1;pang=at2 sdx sdy;stAng=+- pang 660000 0;enAng=+- pang 0 660000;dx1=cos wd2 stAng;dy1=sin hd2 stAng;x1=+- hc dx1 0;y1=+- vc dy1 0;dx2=cos wd2 enAng;dy2=sin hd2 enAng;stAng1=at2 dx1 dy1;enAng1=at2 dx2 dy2;swAng1=+- enAng1 0 stAng1;swAng2=+- swAng1 21600000 0;swAng=?: swAng1 swAng1 swAng2;" + Round + "{M xPos yPos L x1 y1 A wd2 hd2 stAng1 swAng Z}",
        "cloudCallout" => "@adj1=-20833 @adj2=62500 dxPos=*/ w adj1 100000;dyPos=*/ h adj2 100000;xPos=+- hc dxPos 0;yPos=+- vc dyPos 0;ht=cat2 hd2 dxPos dyPos;wt=sat2 wd2 dxPos dyPos;g2=cat2 wd2 ht wt;g3=sat2 hd2 ht wt;g4=+- hc g2 0;g5=+- vc g3 0;g6=+- g4 0 xPos;g7=+- g5 0 yPos;g8=mod g6 g7 0;g9=*/ ss 6600 21600;g10=+- g8 0 g9;g11=*/ g10 1 3;g12=*/ ss 1800 21600;g13=+- g11 g12 0;g14=*/ g13 g6 g8;g15=*/ g13 g7 g8;g16=+- g14 xPos 0;g17=+- g15 yPos 0;g18=*/ ss 4800 21600;g19=*/ g11 2 1;g20=+- g18 g19 0;g21=*/ g20 g6 g8;g22=*/ g20 g7 g8;g23=+- g21 xPos 0;g24=+- g22 yPos 0;g25=*/ ss 1200 21600;g26=*/ ss 600 21600;x23=+- xPos g26 0;x24=+- g16 g25 0;x25=+- g23 g12 0;" + CloudText + "{43200x43200 " + CloudArcs + "}{M x23 yPos A g26 g26 0 21600000 Z}{M x24 g17 A g25 g25 0 21600000 Z}{M x25 g24 A g12 g12 0 21600000 Z}{n 43200x43200 " + CloudInner + "}",
        "callout1" or "borderCallout1" or "accentCallout1" or "accentBorderCallout1" => LineCallout(name, 18750, -8333, 112500, -38333),
        "callout2" or "borderCallout2" or "accentCallout2" or "accentBorderCallout2" => LineCallout(name, 18750, -8333, 18750, -16667, 112500, -46667),
        "callout3" or "borderCallout3" or "accentCallout3" or "accentBorderCallout3" => LineCallout(name, 18750, -8333, 18750, -16667, 100000, -16667, 112963, -8333),

        // ───────────── flowchart ─────────────
        "flowChartInputOutput" => "ir=*/ w 4 5;[wd5 t ir b]{5x5 M 0 5 L 1 0 L 5 0 L 4 5 Z}",
        "flowChartPredefinedProcess" => "x2=*/ w 7 8;[wd8 t x2 b]{- " + Box + "}{n M wd8 t L wd8 b M x2 t L x2 b}{n " + Box + "}",
        "flowChartInternalStorage" => "[wd8 hd8 r b]{- " + Box + "}{n M wd8 t L wd8 b M l hd8 L r hd8}{n " + Box + "}",
        "flowChartDocument" => "ib=*/ h 17322 21600;[l t r ib]{21600x21600 M 0 0 L 21600 0 L 21600 17322 C 10800 17322 10800 23922 0 20172 Z}",
        "flowChartMultidocument" => "y2=*/ h 3675 21600;x5=*/ w 18595 21600;y8=*/ h 18022 21600;[l y2 x5 y8]{- 21600x21600 M 0 20782 C 9298 23542 9298 18022 18595 18022 L 18595 3675 L 0 3675 Z M 1532 3675 L 1532 1815 L 20000 1815 L 20000 16252 C 19298 16252 18595 16352 18595 16352 L 18595 3675 Z M 2972 1815 L 2972 0 L 21600 0 L 21600 14392 C 20800 14392 20000 14467 20000 14467 L 20000 1815 Z}{n 21600x21600 " + MultiDocument + "}",
        "flowChartTerminator" => "il=*/ w 1018 21600;ir=*/ w 20582 21600;it=*/ h 3163 21600;ib=*/ h 18437 21600;[il it ir ib]{21600x21600 M 3475 0 L 18125 0 A 3475 10800 3cd4 cd2 L 3475 21600 A 3475 10800 cd4 cd2 Z}",
        "flowChartPreparation" => "x2=*/ w 4 5;[wd5 t x2 b]{10x10 M 0 5 L 2 0 L 8 0 L 10 5 L 8 10 L 2 10 Z}",
        "flowChartManualInput" => "[l hd5 r b]{5x5 M 0 1 L 5 0 L 5 5 L 0 5 Z}",
        "flowChartManualOperation" => "x3=*/ w 4 5;[wd5 t x3 b]{5x5 M 0 0 L 5 0 L 4 5 L 1 5 Z}",
        "flowChartOffpageConnector" => "y1=*/ h 4 5;[l t r y1]{10x10 M 0 0 L 10 0 L 10 8 L 5 10 L 0 8 Z}",
        "flowChartPunchedCard" => "[l hd5 r b]{5x5 M 0 1 L 1 0 L 5 0 L 5 5 L 0 5 Z}",
        "flowChartPunchedTape" => "ib=*/ h 4 5;[l hd5 r ib]{20x20 M 0 2 A 5 2 cd2 -10800000 A 5 2 cd2 cd2 L 20 18 A 5 2 0 -10800000 A 5 2 0 cd2 Z}",
        "flowChartSummingJunction" => Round + "{- " + Circle + "}{n M il it L ir ib M ir it L il ib}{n " + Circle + "}",
        "flowChartOr" => Round + "{- " + Circle + "}{n M hc t L hc b M l vc L r vc}{n " + Circle + "}",
        "flowChartCollate" => "ir=*/ w 3 4;ib=*/ h 3 4;[wd4 hd4 ir ib]{2x2 M 0 0 L 2 0 L 1 1 L 2 2 L 0 2 L 1 1 Z}",
        "flowChartSort" => "ir=*/ w 3 4;ib=*/ h 3 4;[wd4 hd4 ir ib]{- 2x2 M 0 1 L 1 0 L 2 1 L 1 2 Z}{n 2x2 M 0 1 L 2 1}{n 2x2 M 0 1 L 1 0 L 2 1 L 1 2 Z}",
        "flowChartExtract" => "x2=*/ w 3 4;[wd4 vc x2 b]{2x2 M 0 2 L 1 0 L 2 2 Z}",
        "flowChartMerge" => "x2=*/ w 3 4;[wd4 t x2 vc]{2x2 M 0 0 L 2 0 L 1 2 Z}",
        "flowChartOfflineStorage" => "x4=*/ w 3 4;[wd4 t x4 vc]{- 2x2 M 0 0 L 2 0 L 1 2 Z}{n 5x5 M 2 4 L 3 4}{n 2x2 M 0 0 L 2 0 L 1 2 Z}",
        "flowChartOnlineStorage" => "x2=*/ w 5 6;[wd6 t x2 b]{6x6 M 1 0 L 6 0 A 1 3 3cd4 -10800000 L 1 6 A 1 3 cd4 cd2 Z}",
        "flowChartMagneticTape" => "ang1=at2 w h;" + Round + "{M hc b A wd2 hd2 cd4 cd4 A wd2 hd2 cd2 cd4 A wd2 hd2 3cd4 cd4 A wd2 hd2 0 ang1 L r ib L r b Z}",
        "flowChartMagneticDisk" => "y3=*/ h 5 6;[l hd3 r y3]{- 6x6 M 0 1 A 3 1 cd2 cd2 L 6 5 A 3 1 0 cd2 Z}{n 6x6 M 6 1 A 3 1 0 cd2}{n 6x6 M 0 1 A 3 1 cd2 cd2 L 6 5 A 3 1 0 cd2 Z}",
        "flowChartMagneticDrum" => "x2=*/ w 2 3;[wd6 t x2 b]{- 6x6 M 1 0 L 5 0 A 1 3 3cd4 cd2 L 1 6 A 1 3 cd4 cd2 Z}{n 6x6 M 5 6 A 1 3 cd4 cd2}{n 6x6 M 1 0 L 5 0 A 1 3 3cd4 cd2 L 1 6 A 1 3 cd4 cd2 Z}",
        "flowChartDisplay" => "x2=*/ w 5 6;[wd6 t x2 b]{6x6 M 0 3 L 1 0 L 5 0 A 1 3 3cd4 cd2 L 1 6 Z}",
        "flowChartDelay" => "idx=cos wd2 2700000;idy=sin hd2 2700000;ir=+- hc idx 0;it=+- vc 0 idy;ib=+- vc idy 0;[l it ir ib]{M l t L hc t A wd2 hd2 3cd4 cd2 L l b Z}",

        // ───────────── equation shapes ─────────────
        "mathPlus" => "@adj1=23520 a1=pin 0 adj1 73490;dx1=*/ w 73490 200000;dy1=*/ h 73490 200000;dx2=*/ ss a1 200000;x1=+- hc 0 dx1;x2=+- hc 0 dx2;x3=+- hc dx2 0;x4=+- hc dx1 0;y1=+- vc 0 dy1;y2=+- vc 0 dx2;y3=+- vc dx2 0;y4=+- vc dy1 0;[x1 y2 x4 y3]{M x1 y2 L x2 y2 L x2 y1 L x3 y1 L x3 y2 L x4 y2 L x4 y3 L x3 y3 L x3 y4 L x2 y4 L x2 y3 L x1 y3 Z}",
        "mathMinus" => "@adj1=23520 a1=pin 0 adj1 100000;dy1=*/ h a1 200000;dx1=*/ w 73490 200000;y1=+- vc 0 dy1;y2=+- vc dy1 0;x1=+- hc 0 dx1;x2=+- hc dx1 0;[x1 y1 x2 y2]{M x1 y1 L x2 y1 L x2 y2 L x1 y2 Z}",
        "mathMultiply" => "@adj1=23520 a1=pin 0 adj1 51965;th=*/ ss a1 100000;a=at2 w h;sa=sin 1 a;ca=cos 1 a;ta=tan 1 a;dl=mod w h 0;rw=*/ dl 51965 100000;lM=+- dl 0 rw;xM=*/ ca lM 2;yM=*/ sa lM 2;dxAM=*/ sa th 2;dyAM=*/ ca th 2;xA=+- xM 0 dxAM;yA=+- yM dyAM 0;xB=+- xM dxAM 0;yB=+- yM 0 dyAM;xBC=+- hc 0 xB;yBC=*/ xBC ta 1;yC=+- yBC yB 0;xD=+- r 0 xB;xE=+- r 0 xA;yFE=+- vc 0 yA;xFE=*/ yFE 1 ta;xF=+- xE 0 xFE;xL=+- xA xFE 0;yG=+- b 0 yA;yH=+- b 0 yB;yI=+- b 0 yC;[xA yB xE yH]{M xA yA L xB yB L hc yC L xD yB L xE yA L xF vc L xE yG L xD yH L hc yI L xB yH L xA yG L xL vc Z}",
        "mathDivide" => "@adj1=23520 @adj2=5880 @adj3=11760 a1=pin 1000 adj1 36745;ma1=+- 0 0 a1;ma3h=+/ 73490 ma1 4;ma3w=*/ 36745 w h;maxAdj3=min ma3h ma3w;a3=pin 1000 adj3 maxAdj3;m4a3=*/ -4 a3 1;maxAdj2=+- 73490 m4a3 a1;a2=pin 0 adj2 maxAdj2;dy1=*/ h a1 200000;yg=*/ h a2 100000;rad=*/ h a3 100000;dx1=*/ w 73490 200000;y3=+- vc 0 dy1;y4=+- vc dy1 0;a=+- yg rad 0;y2=+- y3 0 a;y1=+- y2 0 rad;y5=+- b 0 y1;x1=+- hc 0 dx1;x3=+- hc dx1 0;[x1 y3 x3 y4]{M hc y1 A rad rad 3cd4 21600000 Z M hc y5 A rad rad cd4 21600000 Z M x1 y3 L x3 y3 L x3 y4 L x1 y4 Z}",
        "mathEqual" => "@adj1=23520 @adj2=11760 a1=pin 0 adj1 36745;a12=*/ a1 2 1;mAdj2=+- 100000 0 a12;a2=pin 0 adj2 mAdj2;dy1=*/ h a1 100000;dy2=*/ h a2 200000;dx1=*/ w 73490 200000;y2=+- vc 0 dy2;y3=+- vc dy2 0;y1=+- y2 0 dy1;y4=+- y3 dy1 0;x1=+- hc 0 dx1;x2=+- hc dx1 0;[x1 y1 x2 y4]{M x1 y1 L x2 y1 L x2 y2 L x1 y2 Z M x1 y3 L x2 y3 L x2 y4 L x1 y4 Z}",
        // the slash is one outline with the two bars: a turned rectangle whose highest corner touches the top
        "mathNotEqual" => """
            @adj1=23520 @adj2=6600000 @adj3=11760 a1=pin 0 adj1 50000;crAng=pin 4200000 adj2 6600000;a12=*/ a1 2 1;maxAdj3=+- 100000 0 a12;a3=pin 0 adj3 maxAdj3;dy1=*/ h a1 100000;dy2=*/ h a3 200000;dx1=*/ w 73490 200000;x1=+- hc 0 dx1;x8=+- hc dx1 0;
            y2=+- vc 0 dy2;y3=+- vc dy2 0;y1=+- y2 0 dy1;y4=+- y3 dy1 0;c=cos 1 crAng;s=sin 1 crAng;ct=*/ c 1 s;hb=*/ dy1 1 s;hb2=*/ hb 1 2;s0=*/ hd2 ct 1;k1=+- vc 0 y1;k2=+- vc 0 y2;o1=*/ k1 ct 1;o2=*/ k2 ct 1;
            m0=+- hc 0 s0;m1=+- hc 0 o1;m2=+- hc 0 o2;m3=+- hc o2 0;m4=+- hc o1 0;l0=+- m0 0 hb2;r0=+- m0 hb2 0;l1=+- m1 0 hb2;r1=+- m1 hb2 0;l2=+- m2 0 hb2;r2=+- m2 hb2 0;l3=+- m3 0 hb2;r3=+- m3 hb2 0;l4=+- m4 0 hb2;r4=+- m4 hb2 0;
            bs=*/ dy1 s 1;bc=*/ dy1 c 1;mbc=+- 0 0 bc;alx=+- r0 0 bs;arx=+- l0 bs 0;tlx=?: c alx l0;tly=?: c bc t;trx=?: c r0 arx;try=?: c t mbc;brx=+- r 0 tlx;bry=+- b 0 tly;blx=+- r 0 trx;bly=+- b 0 try;[x1 y1 x8 y4]
            {M x1 y1 L l1 y1 L tlx tly L trx try L r1 y1 L x8 y1 L x8 y2 L r2 y2 L r3 y3 L x8 y3 L x8 y4 L r4 y4 L brx bry L blx bly L l4 y4 L x1 y4 L x1 y3 L l3 y3 L l2 y2 L x1 y2 Z}
            """,

        // ───────────── buttons and marks ─────────────
        "actionButtonForwardNext" => "dx2=*/ ss 3 8;g9=+- vc 0 dx2;g10=+- vc dx2 0;g11=+- hc 0 dx2;g12=+- hc dx2 0;{- " + Box + " M g12 vc L g11 g10 L g11 g9 Z}{-d M g12 vc L g11 g9 L g11 g10 Z}{n M g12 vc L g11 g10 L g11 g9 Z}{n " + Box + "}",
        "actionButtonHome" => Button("D", "M 4 16 L 28 16 L 28 32 L 4 32 Z", "d", "M 16 0 L 32 16 L 0 16 Z M 22 2 L 26 2 L 26 10 L 22 6 Z M 14 24 L 18 24 L 18 32 L 14 32 Z"),
        "actionButtonHelp" => Button("d", "M 7 9 A 9 9 cd2 cd2 C 25 15 19 15 19 23 L 13 23 C 13 14 20 13 20 9 A 4 4 0 -10800000 Z M 13 28.5 A 3 3 cd2 21600000 Z"),
        "actionButtonInformation" => Button("d", "M 0 16 A 16 16 cd2 21600000 Z", "l", "M 13 6 A 3 3 cd2 21600000 Z M 10 11 L 19 11 L 19 25 L 22 25 L 22 27 L 10 27 L 10 25 L 13 25 L 13 13 L 10 13 Z"),
        "actionButtonReturn" => Button("d", "M 24 0 L 32 8 L 28 8 L 28 20 A 12 12 0 cd4 L 12 32 A 12 12 cd4 cd4 L 0 8 L 8 8 L 8 20 A 4 4 cd2 -5400000 L 16 24 A 4 4 cd4 -5400000 L 20 8 L 16 8 Z"),
        "actionButtonDocument" => Button("D", "M 4 0 L 20 0 L 28 8 L 28 32 L 4 32 Z", "d", "M 20 0 L 20 8 L 28 8 Z"),
        "actionButtonSound" => Button("d", "M 0 10 L 10 10 L 20 0 L 20 32 L 10 22 L 0 22 Z", "n", "M 24 10 L 32 4 M 24 16 L 32 16 M 24 22 L 32 28"),
        "actionButtonMovie" => Button("d", "M 0 8 L 3 8 L 3.5 9 L 24 9 L 25 10 L 25 13 L 28 13 L 29 11 L 32 11 L 32 21 L 29 21 L 28 19 L 25 19 L 25 23 L 3.5 23 L 3.5 15 L 3 14 L 0 14 Z"),
        "actionButtonEnd" => "dx2=*/ ss 3 8;g9=+- vc 0 dx2;g10=+- vc dx2 0;g11=+- hc 0 dx2;g12=+- hc dx2 0;g13=*/ ss 3 4;g14=*/ g13 3 4;g15=*/ g13 7 8;g16=+- g11 g14 0;g17=+- g11 g15 0;{- " + Box + "}{d M g16 vc L g11 g9 L g11 g10 Z M g17 g9 L g12 g9 L g12 g10 L g17 g10 Z}{n " + Box + "}",
        "cornerTabs" => "md=mod w h 0;dx=*/ 1 md 20;y1=+- b 0 dx;x1=+- r 0 dx;[dx dx x1 y1]{M l t L dx t L l dx Z M l y1 L dx b L l b Z M x1 t L r t L r dx Z M r y1 L r b L x1 b Z}",
        "squareTabs" => "md=mod w h 0;dx=*/ 1 md 20;y1=+- b 0 dx;x1=+- r 0 dx;[dx dx x1 y1]{M l t L dx t L dx dx L l dx Z M l y1 L dx y1 L dx b L l b Z M x1 t L r t L r dx L x1 dx Z M x1 y1 L r y1 L r b L x1 b Z}",
        "plaqueTabs" => "md=mod w h 0;dx=*/ 1 md 20;y1=+- b 0 dx;x1=+- r 0 dx;[dx dx x1 y1]{M l t L dx t A dx dx 0 cd4 Z M l y1 A dx dx 3cd4 cd4 L l b Z M r t L r dx A dx dx cd4 cd4 Z M x1 b A dx dx cd2 cd4 L r b Z}",
        "chartX" => "{- " + Box + "}{n M l t L r b M l b L r t}",
        "chartStar" => "{- " + Box + "}{n M l t L r b M l b L r t M hc t L hc b}",
        "chartPlus" => "{- " + Box + "}{n M hc t L hc b M l vc L r vc}",
        _ => null,
    };

    private static string Brace(string own, string path) =>
        "@adj1=8333 @adj2=50000 a2=pin 0 adj2 100000;q1=+- 100000 0 a2;q2=min q1 a2;q3=*/ q2 1 2;maxAdj1=*/ q3 h ss;a1=pin 0 adj1 maxAdj1;y1=*/ ss a1 100000;dx1=cos wd2 2700000;dy1=sin y1 2700000;it=+- y1 0 dy1;ib=+- b dy1 y1;"
        + own + "{- " + path + " Z}{n " + path + "}";

    private static string SideCallout(string rest) =>
        "@adj1=25000 @adj2=25000 @adj3=25000 @adj4=64977 maxAdj2=*/ 50000 h ss;a2=pin 0 adj2 maxAdj2;maxAdj1=*/ a2 2 1;a1=pin 0 adj1 maxAdj1;maxAdj3=*/ 100000 w ss;a3=pin 0 adj3 maxAdj3;q2=*/ a3 ss w;maxAdj4=+- 100000 0 q2;a4=pin 0 adj4 maxAdj4;dy1=*/ ss a2 100000;dy2=*/ ss a1 200000;y1=+- vc 0 dy1;y2=+- vc 0 dy2;y3=+- vc dy2 0;y4=+- vc dy1 0;" + rest;

    private static string UprightCallout(string rest) =>
        "@adj1=25000 @adj2=25000 @adj3=25000 @adj4=64977 maxAdj2=*/ 50000 w ss;a2=pin 0 adj2 maxAdj2;maxAdj1=*/ a2 2 1;a1=pin 0 adj1 maxAdj1;maxAdj3=*/ 100000 h ss;a3=pin 0 adj3 maxAdj3;q2=*/ a3 ss h;maxAdj4=+- 100000 0 q2;a4=pin 0 adj4 maxAdj4;dx1=*/ ss a2 100000;dx2=*/ ss a1 200000;x1=+- hc 0 dx1;x2=+- hc 0 dx2;x3=+- hc dx2 0;x4=+- hc dx1 0;" + rest;

    /// <summary>A box with a line of one to three bends; "accent" adds the bar the line starts at, "border" the outline of the box.</summary>
    private static string LineCallout(string name, params ReadOnlySpan<int> points)
    {
        var sb = new StringBuilder();
        for (var i = 0; i < points.Length; i++) sb.Append(CultureInfo.InvariantCulture, $"@adj{i + 1}={points[i]} ");
        for (var i = 0; i < points.Length; i += 2) sb.Append(CultureInfo.InvariantCulture, $"y{i / 2 + 1}=*/ h adj{i + 1} 100000;x{i / 2 + 1}=*/ w adj{i + 2} 100000;");
        sb.Append(name.Contains("order", StringComparison.Ordinal) ? "{" : "{- ").Append(Box).Append('}');
        if (name.StartsWith("accent", StringComparison.Ordinal)) sb.Append("{n M x1 t L x1 b}");
        sb.Append("{n M x1 y1");
        for (var i = 2; i < points.Length; i += 2) sb.Append(CultureInfo.InvariantCulture, $" L x{i / 2 + 1} y{i / 2 + 1}");
        return sb.Append('}').ToString();
    }

    /// <summary>A star with evenly spaced points, the first one on top; <paramref name="hf"/> widens it so that its points reach the sides.</summary>
    private static string Star(int points, int adj, int hf)
    {
        var sb = new StringBuilder();
        sb.Append(CultureInfo.InvariantCulture, $"@adj={adj} @hf={hf} a=pin 0 adj 50000;swd2=*/ wd2 hf 100000;iwd2=*/ swd2 a 50000;ihd2=*/ hd2 a 50000;");
        var path = new StringBuilder("{M");
        for (var i = 0; i < 2 * points; i++)
        {
            var angle = (long)Math.Round(16200000 + 21600000.0 * i / (2 * points));
            var inner = i % 2 == 1;
            sb.Append(CultureInfo.InvariantCulture, $"c{i}=cos {(inner ? "iwd2" : "swd2")} {angle};s{i}=sin {(inner ? "ihd2" : "hd2")} {angle};x{i}=+- hc c{i} 0;y{i}=+- vc s{i} 0;");
            path.Append(CultureInfo.InvariantCulture, $"{(i == 0 ? "" : " L")} x{i} y{i}");
        }
        return sb.Append("dx=cos iwd2 2700000;dy=sin ihd2 2700000;il=+- hc 0 dx;ir=+- hc dx 0;it=+- vc 0 dy;ib=+- vc dy 0;[il it ir ib]").Append(path).Append(" Z}").ToString();
    }

    /// <summary>A gear, simplified: straight teeth on a round body.</summary>
    private static string Gear(int teeth, int depth, int flank)
    {
        var sb = new StringBuilder();
        sb.Append(CultureInfo.InvariantCulture, $"@adj1={depth} @adj2={flank} a1=pin 0 adj1 20000;th=*/ ss a1 100000;rw=+- wd2 0 th;rh=+- hd2 0 th;");
        var path = new StringBuilder();
        // half the width of a tooth at its foot and at its tip, in degrees
        double foot = 360.0 / teeth * (teeth == 6 ? 0.255 : 0.215), tip = 360.0 / teeth * (teeth == 6 ? 0.137 : 0.132), space = 360.0 / teeth - 2 * foot;
        for (var i = 0; i < teeth; i++)
        {
            var mid = -90 + 360.0 / teeth * i;
            // a tooth and the round body up to the next one
            (double Angle, bool Outer)[] corners = [(mid - foot, false), (mid - tip, true), (mid + tip, true), (mid + foot, false), (mid + foot + space * 0.25, false), (mid + foot + space * 0.5, false), (mid + foot + space * 0.75, false)];
            for (var k = 0; k < corners.Length; k++)
            {
                var a = (long)Math.Round(corners[k].Angle * 60000);
                var outer = corners[k].Outer;
                sb.Append(CultureInfo.InvariantCulture, $"c{i}_{k}=cos {(outer ? "wd2" : "rw")} {a};s{i}_{k}=sin {(outer ? "hd2" : "rh")} {a};x{i}_{k}=+- hc c{i}_{k} 0;y{i}_{k}=+- vc s{i}_{k} 0;");
                path.Append(CultureInfo.InvariantCulture, $"{(i == 0 && k == 0 ? "M" : " L")} x{i}_{k} y{i}_{k}");
            }
        }
        return sb.Append("dx=cos rw 2700000;dy=sin rh 2700000;il=+- hc 0 dx;ir=+- hc dx 0;it=+- vc 0 dy;ib=+- vc dy 0;[il it ir ib]{").Append(path).Append(" Z}").ToString();
    }

    /// <summary>A button with a picture in the middle; the picture's coordinates are 32nds of a square.</summary>
    private static string Button(params ReadOnlySpan<string> parts)
    {
        var guides = new StringBuilder("u=*/ ss 3 128;ox=+- hc 0 ssd8;ox=+- ox 0 ssd4;oy=+- vc 0 ssd8;oy=+- oy 0 ssd4;");
        var paths = new StringBuilder();
        var known = new HashSet<string>();
        for (var i = 0; i + 1 < parts.Length; i += 2)
        {
            paths.Append('{').Append(parts[i]);
            var t = parts[i + 1].Split(' ');
            for (var k = 0; k < t.Length;)
            {
                var kind = t[k++];
                paths.Append(' ').Append(kind);
                for (var n = 0; n < kind switch { "M" or "L" => 2, "A" => 4, "C" => 6, _ => 0 }; n++, k++)
                {
                    if (kind == "A" && n > 1) { paths.Append(' ').Append(t[k]); continue; }
                    var name = (kind == "A" ? "r" : n % 2 == 0 ? "px" : "py") + t[k];
                    if (known.Add(name)) guides.Append(name).Append(kind == "A" ? $"=*/ u {t[k]} 1;" : $"=*/ u {t[k]} 1;{name}=+- {(n % 2 == 0 ? "ox" : "oy")} {name} 0;");
                    paths.Append(' ').Append(name);
                }
            }
            paths.Append('}');
        }
        return $"{guides}{{- {Box}}}{paths}{{n {Box}}}";
    }

    /// <summary>
    /// An arrow along a circle, clockwise (1), counter-clockwise (-1) or with a head on both ends (0). The heads stand across the ring in
    /// the direction of their tip's angle.
    /// </summary>
    private static string Circular(int way, string adj2, string adj3, string adj4)
    {
        // a point of the middle of the ring at an angle, and the four corners of the head there
        static string Head(string n, string at, string tip) => $"""
            wt{n}=sin rw3 {at};ht{n}=cos rh3 {at};hx{n}=cat2 rw3 ht{n} wt{n};hy{n}=sat2 rh3 ht{n} wt{n};gx{n}=cos thh {tip};gy{n}=sin thh {tip};tx{n}=cos th2 {tip};ty{n}=sin th2 {tip};
            ox{n}=+- hx{n} tx{n} 0;oy{n}=+- hy{n} ty{n} 0;ix{n}=+- hx{n} 0 tx{n};iy{n}=+- hy{n} 0 ty{n};ao{n}=at2 ox{n} oy{n};ai{n}=at2 ix{n} iy{n};
            bx{n}=+- hx{n} gx{n} hc;by{n}=+- hy{n} gy{n} vc;cx{n}=+- hx{n} 0 gx{n};cy{n}=+- hy{n} 0 gy{n};px{n}=+- hc ox{n} 0;py{n}=+- vc oy{n} 0;qx{n}=+- hc ix{n} 0;qy{n}=+- vc iy{n} 0;
            ux{n}=+- hc hx{n} 0;ux{n}=+- ux{n} gx{n} 0;uy{n}=+- vc hy{n} 0;uy{n}=+- uy{n} gy{n} 0;vx{n}=+- hc cx{n} 0;vy{n}=+- vc cy{n} 0;wx{n}=sin rw3 {tip};wy{n}=cos rh3 {tip};sx{n}=cat2 rw3 wy{n} wx{n};sy{n}=sat2 rh3 wy{n} wx{n};sx{n}=+- hc sx{n} 0;sy{n}=+- vc sy{n} 0;
            """;
        static string Turn(string name, string from, string to, int way) => way >= 0 ? $"{name}1=+- {to} 0 {from};{name}2=+- {name}1 21600000 0;{name}=?: {name}1 {name}1 {name}2;" : $"{name}1=+- {to} 0 {from};{name}2=+- {name}1 0 21600000;{name}=?: {name}1 {name}2 {name}1;";

        var start = way == 0 ? Head("S", "stAng", "tpS") : "wtS=sin rw1 stAng;htS=cos rh1 stAng;pxS=cat2 rw1 htS wtS;pyS=sat2 rh1 htS wtS;pxS=+- hc pxS 0;pyS=+- vc pyS 0;wuS=sin rw2 stAng;huS=cos rh2 stAng;qxS=cat2 rw2 huS wuS;qyS=sat2 rh2 huS wuS;qxS=+- hc qxS 0;qyS=+- vc qyS 0;aoS=val stAng;aiS=val stAng;";
        return $"@adj1=12500 @adj2={adj2} @adj3={adj3} @adj4={adj4} @adj5=12500 a5=pin 0 adj5 25000;maxAdj1=*/ a5 2 1;a1=pin 0 adj1 maxAdj1;enAng=pin 1 adj3 21599999;stAng=pin 0 adj4 21599999;th=*/ ss a1 100000;thh=*/ ss a5 100000;th2=*/ th 1 2;"
            + "rw1=+- wd2 th2 thh;rh1=+- hd2 th2 thh;rw2=+- rw1 0 th;rh2=+- rh1 0 th;rw3=+- rw2 th2 0;rh3=+- rh2 th2 0;tpE=+- enAng adj2 0;tpS=+- stAng 0 adj2;" + start + Head("E", "enAng", "tpE")
            + Turn("so", "aoS", "aoE", way) + Turn("si", "aiE", "aiS", way > 0 || way == 0 ? -1 : 1)
            + "{M pxS pyS A rw1 rh1 aoS so L pxE pyE L uxE uyE L sxE syE L vxE vyE L qxE qyE A rw2 rh2 aiE si L qxS qyS" + (way == 0 ? " L vxS vyS L sxS syS L uxS uyS" : "") + " Z}";
    }
}
