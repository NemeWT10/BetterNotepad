using System.Collections.Concurrent;

namespace BetterNotepad.Office.Drawing;

/// <summary>
/// The forms text can be bent into (a:prstTxWarp), in the short form of <see cref="PresetShapes"/>. Two paths are the upper and lower edge the
/// letters fill the space between; where <see cref="FollowsPath"/> says so, each path is a line that letters stand on.
/// </summary>
public static class TextWarps
{
    private static readonly ConcurrentDictionary<string, ShapeGeometry?> Parsed = new(StringComparer.Ordinal);

    /// <summary>The paths of a form, null for an unknown name and for "textNoShape".</summary>
    public static ShapeGeometry? Get(string name) => Parsed.GetOrAdd(name, static n => Definition(n) is { } text ? ShapeGeometry.Parse(text) : null);

    /// <summary>Letters keep their size and stand along the path.</summary>
    public static bool FollowsPath(string name) => name is "textArchUp" or "textArchDown" or "textCircle" or "textButton";

    private const string Thirds = "x1=+- l wd3 0;x2=+- r 0 wd3;";

    /// <summary>From an angle over the top to the same height on the other side.</summary>
    private const string Over = "e1=+- 10800000 0 st;e2=+- 32400000 0 st;en=?: e1 e1 e2;s1=+- en 0 st;s2=+- s1 21600000 0;sw=?: s1 s1 s2;";

    /// <summary>From an angle all the way round to the same place on the other side of the level line through the middle.</summary>
    private const string Round = "e1=+- 21600000 0 st;s1=+- e1 0 st;s2=+- s1 21600000 0;sw=?: s1 s1 s2;";

    /// <summary>The place on an ellipse at an angle seen from the middle.</summary>
    private static string At(string n, string angle, string rx, string ry) => $"w{n}=sin {rx} {angle};h{n}=cos {ry} {angle};dx{n}=cat2 {rx} h{n} w{n};dy{n}=sat2 {ry} h{n} w{n};x{n}=+- hc dx{n} 0;y{n}=+- vc dy{n} 0;";

    private static string? Definition(string name) => name switch
    {
        "textPlain" => "@adj=50000 a=pin 30000 adj 70000;mid=*/ a w 100000;md=+- mid 0 hc;dl=+- mid 0 l;dr=+- r 0 mid;dl2=*/ dl 2 1;dr2=*/ dr 2 1;dx=?: md dr2 dl2;xr=+- l dx 0;xl=+- r 0 dx;tlx=?: md l xl;trx=?: md xr r;blx=?: md xl l;brx=?: md r xr;{n M tlx t L trx t}{n M blx b L brx b}",
        "textStop" => "@adj=25000 a=pin 14286 adj 50000;dy=*/ h a 100000;y2=+- b 0 dy;" + Thirds + "{n M l dy L x1 t L x2 t L r dy}{n M l y2 L x1 b L x2 b L r y2}",
        "textTriangle" => "@adj=50000 a=pin 0 adj 100000;y=*/ h a 100000;{n M l y L hc t L r y}{n M l b L hc b L r b}",
        "textTriangleInverted" => "@adj=50000 a=pin 0 adj 100000;y=*/ h a 100000;{n M l t L hc t L r t}{n M l y L hc b L r y}",
        "textChevron" => "@adj=25000 a=pin 0 adj 50000;y=*/ h a 100000;y1=+- b 0 y;{n M l y L hc t L r y}{n M l b L hc y1 L r b}",
        "textChevronInverted" => "@adj=75000 a=pin 50000 adj 100000;y=*/ h a 100000;y1=+- b 0 y;{n M l t L hc y1 L r t}{n M l y L hc b L r y}",
        "textRingInside" => "@adj=60000 a=pin 50000 adj 99000;dy=*/ h a 100000;q=*/ dy 1 2;y2=+- b 0 q;{n M l q A wd2 q cd2 21599999}{n M l y2 A wd2 q cd2 21599999}",
        "textRingOutside" => "@adj=60000 a=pin 50000 adj 99000;dy=*/ h a 100000;q=*/ dy 1 2;y2=+- b 0 q;{n M l q A wd2 q cd2 -21599999}{n M l y2 A wd2 q cd2 -21599999}",
        "textArchUp" => "@adj=10800000 st=pin 0 adj 21599999;" + Over + At("s", "st", "wd2", "hd2") + "{n M xs ys A wd2 hd2 st sw}",
        "textArchDown" => "@adj=0 a=pin 0 adj 21599999;" + UnderFrom + At("s", "st", "wd2", "hd2") + "{n M xs ys A wd2 hd2 st sw}",
        "textCircle" => "@adj=10819483 st=pin 0 adj 21599999;" + Round + At("s", "st", "wd2", "hd2") + "{n M xs ys A wd2 hd2 st sw}",
        "textButton" => "@adj=10800000 st=pin 0 adj 21599999;" + Over + At("s", "st", "wd2", "hd2") + "ms=+- 0 0 sw;" + At("e", "en", "wd2", "hd2") + "bst=+- 0 0 st;bm=+- 21600000 bst 0;" + At("t", "bm", "wd2", "hd2") + "{n M xs ys A wd2 hd2 st sw}{n M xs vc L xe vc}{n M xt yt A wd2 hd2 bm ms}",
        "textArchUpPour" => "@adj1=10800000 @adj2=50000 st=pin 0 adj1 21599999;b2=pin 0 adj2 99000;iw=*/ wd2 b2 100000;ih=*/ hd2 b2 100000;" + Over + At("s", "st", "wd2", "hd2") + At("i", "st", "iw", "ih") + "{n M xs ys A wd2 hd2 st sw}{n M xi yi A iw ih st sw}",
        "textArchDownPour" => "@adj1=0 @adj2=50000 a=pin 0 adj1 21599999;b2=pin 0 adj2 99000;iw=*/ wd2 b2 100000;ih=*/ hd2 b2 100000;" + UnderFrom + At("s", "st", "wd2", "hd2") + At("i", "st", "iw", "ih") + "{n M xi yi A iw ih st sw}{n M xs ys A wd2 hd2 st sw}",
        "textCirclePour" or "textButtonPour" => "@adj1=10800000 @adj2=50000 st=pin 0 adj1 21599999;b2=pin 0 adj2 99000;iw=*/ wd2 b2 100000;ih=*/ hd2 b2 100000;" + At("s", "st", "wd2", "hd2") + At("i", "st", "iw", "ih") + "{n M xs ys A wd2 hd2 st 21599999}{n M xi yi A iw ih st 21599999}",
        "textCurveUp" => "@adj=45977 a=pin 0 adj 56338;dy=*/ h a 100000;g1=*/ dy 3 4;g2=*/ dy 5 4;g3=*/ dy 3 8;g4=*/ dy 1 8;y5=+- b 0 g3;y6=+- b g4 0;" + Thirds + "{n M l dy C x1 g2 x2 g1 r t}{n M l y5 C x1 y6 x2 y6 r y5}",
        "textCurveDown" => "@adj=45977 a=pin 0 adj 56338;dy=*/ h a 100000;g1=*/ dy 3 4;g2=*/ dy 5 4;g3=*/ dy 3 8;g4=*/ dy 1 8;y5=+- b 0 g3;y6=+- b g4 0;" + Thirds + "{n M l t C x1 g1 x2 g2 r dy}{n M l y5 C x1 y6 x2 y6 r y5}",
        "textCanUp" => "@adj=85714 a=pin 66667 adj 100000;dy=*/ h a 100000;q=+- h 0 dy;{n M l q A wd2 q cd2 cd2}{n M l b A wd2 q cd2 cd2}",
        "textCanDown" => "@adj=14286 a=pin 0 adj 33333;q=*/ h a 100000;y2=+- b 0 q;{n M l t A wd2 q cd2 -10800000}{n M l y2 A wd2 q cd2 -10800000}",
        "textWave1" => "@adj1=12500 @adj2=0 " + Wave + "{n M x2 y1 C x3 y2 x4 y3 x5 y1}{n M x6 y4 C x7 y5 x8 y6 x10 y4}",
        "textWave2" => "@adj1=12500 @adj2=0 " + Wave + "{n M x2 y1 C x3 y3 x4 y2 x5 y1}{n M x6 y4 C x7 y6 x8 y5 x10 y4}",
        "textDoubleWave1" => "@adj1=6250 @adj2=0 " + Wave + "h1=+/ x2 x5 2;h2=+/ x6 x10 2;a1x=+- 0 0 0;p1=+/ x2 h1 2;p2=+/ h1 x5 2;q1=+/ x6 h2 2;q2=+/ h2 x10 2;{n M x2 y1 C p1 y2 p1 y3 h1 y1 C p2 y2 p2 y3 x5 y1}{n M x6 y4 C q1 y5 q1 y6 h2 y4 C q2 y5 q2 y6 x10 y4}",
        "textWave4" => "@adj1=6250 @adj2=0 " + Wave + "h1=+/ x2 x5 2;h2=+/ x6 x10 2;p1=+/ x2 h1 2;p2=+/ h1 x5 2;q1=+/ x6 h2 2;q2=+/ h2 x10 2;{n M x2 y1 C p1 y3 p1 y2 h1 y1 C p2 y3 p2 y2 x5 y1}{n M x6 y4 C q1 y6 q1 y5 h2 y4 C q2 y6 q2 y5 x10 y4}",
        "textInflate" => "@adj=18750 a=pin 0 adj 20000;dy=*/ h a 100000;g=*/ dy -1 3;g1=+- b 0 g;y2=+- b 0 dy;" + Thirds + "{n M l dy C x1 g x2 g r dy}{n M l y2 C x1 g1 x2 g1 r y2}",
        "textDeflate" => "@adj=18750 a=pin 0 adj 37500;dy=*/ h a 100000;g=*/ dy 4 3;g1=+- b 0 g;" + Thirds + "{n M l t C x1 g x2 g r t}{n M l b C x1 g1 x2 g1 r b}",
        "textInflateBottom" => "@adj=60000 a=pin 60000 adj 100000;dy=*/ h a 100000;ty=+- b 0 dy;g=*/ ty 1 3;g1=+- b g 0;" + Thirds + "{n M l t C x1 t x2 t r t}{n M l dy C x1 g1 x2 g1 r dy}",
        "textInflateTop" => "@adj=40000 a=pin 0 adj 50000;dy=*/ h a 100000;g=*/ dy -1 3;" + Thirds + "{n M l dy C x1 g x2 g r dy}{n M l b C x1 b x2 b r b}",
        "textDeflateBottom" => "@adj=50000 a=pin 6250 adj 100000;dy=*/ h a 100000;ty=+- b 0 dy;g=*/ ty 4 3;g1=+- b 0 g;" + Thirds + "{n M l t C x1 t x2 t r t}{n M l b C x1 g1 x2 g1 r b}",
        "textDeflateTop" => "@adj=50000 a=pin 0 adj 93750;dy=*/ h a 100000;g=*/ dy 4 3;" + Thirds + "{n M l t C x1 g x2 g r t}{n M l b C x1 b x2 b r b}",
        "textFadeRight" => "@adj=33333 a=pin 0 adj 49999;dy=*/ h a 100000;y2=+- b 0 dy;{n M l t L r dy}{n M l b L r y2}",
        "textFadeLeft" => "@adj=33333 a=pin 0 adj 49999;dy=*/ h a 100000;y2=+- b 0 dy;{n M l dy L r t}{n M l y2 L r b}",
        "textFadeUp" => "@adj=33333 a=pin 0 adj 49999;dx=*/ w a 100000;x2=+- r 0 dx;{n M dx t L x2 t}{n M l b L r b}",
        "textFadeDown" => "@adj=33333 a=pin 0 adj 49999;dx=*/ w a 100000;x2=+- r 0 dx;{n M l t L r t}{n M dx b L x2 b}",
        "textSlantUp" => "@adj=55556 a=pin 0 adj 100000;y1=*/ h a 100000;y2=+- b 0 y1;{n M l y1 L r t}{n M l b L r y2}",
        "textSlantDown" => "@adj=44444 a=pin 0 adj 100000;y1=*/ h a 100000;y2=+- b 0 y1;{n M l t L r y2}{n M l y1 L r b}",
        "textCascadeUp" => "@adj=44444 a=pin 28570 adj 100000;dy=*/ h a 100000;e=+- h 0 dy;y2=*/ e 1 4;{n M l y2 L r t}{n M l b L r dy}",
        "textCascadeDown" => "@adj=44444 a=pin 28570 adj 100000;dy=*/ h a 100000;e=+- h 0 dy;y2=*/ e 1 4;y3=+- b 0 dy;{n M l t L r y2}{n M l dy L r b}",
        // two lines with a bent border between them: near enough as a plain stretch
        "textDeflateInflate" or "textDeflateInflateDeflate" => "{n M l t L r t}{n M l b L r b}",
        _ => null,
    };

    /// <summary>From the left below the middle to the right.</summary>
    private const string UnderFrom = "st=+- 10800000 0 a;f1=+- a 0 st;f2=+- f1 0 21600000;sw=?: f1 f2 f1;";

    /// <summary>The corner points of a waving flag.</summary>
    private const string Wave = "a1=pin 0 adj1 20000;a2=pin -10000 adj2 10000;y1=*/ h a1 100000;d=*/ y1 10 3;y2=+- y1 0 d;y3=+- y1 d 0;y4=+- b 0 y1;y5=+- y4 0 d;y6=+- y4 d 0;of2=*/ w a2 50000;dx2=?: of2 0 of2;x2=+- l 0 dx2;dx5=?: of2 of2 0;x5=+- r 0 dx5;dx3=+/ dx2 x5 3;x3=+- x2 dx3 0;x4=+/ x3 x5 2;x6=+- l dx5 0;x10=+- r dx2 0;x7=+- x6 dx3 0;x8=+/ x7 x10 2;";
}
