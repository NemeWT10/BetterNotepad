using System.Globalization;
using System.IO;
using System.Text;
using BetterNotepad.Slides.Writing;

namespace SlidesShowCheck;

/// <summary>
/// The second presentation for a film: what plain black and white slides cannot tell. Red and blue slides with lines and numbers take
/// turns, so every pixel says whether it is the old slide, the new one, nothing (black) or a flash (white), and which part of the slide it is.
/// </summary>
internal static partial class Clip
{
    private static readonly (string Name, string Element, int? Length)[] Patterns =
    [
        ("box out", "<p:zoom/>", 1000), ("box in", "<p:zoom dir=\"in\"/>", 1000),
        ("flash", "<p14:flash/>", 800), ("flash, long", "<p14:flash/>", 2000), ("flash, no length", "<p14:flash/>", null),
        ("blinds upright", "<p:blinds dir=\"vert\"/>", 1600), ("blinds across", "<p:blinds/>", 1600),
        ("checkerboard across", "<p:checker/>", 1600), ("checkerboard down", "<p:checker dir=\"vert\"/>", 1600),
        ("comb upright", "<p:comb dir=\"vert\"/>", 1000), ("comb across", "<p:comb/>", 1000),
        ("wedge", "<p:wedge/>", 1000), ("wheel 4", "<p:wheel spokes=\"4\"/>", 1000), ("wheel back", "<p14:wheelReverse spokes=\"1\"/>", 1000),
        ("split in, upright", "<p:split orient=\"vert\" dir=\"in\"/>", 1000), ("split in, across", "<p:split dir=\"in\"/>", 1000), ("split out, across", "<p:split/>", 1000),
        ("diamond", "<p:diamond/>", 1000), ("plus", "<p:plus/>", 1000), ("bars upright", "<p:randomBar dir=\"vert\"/>", 1000),
        ("fade through black", "<p:fade thruBlk=\"1\"/>", 1000), ("cut through black", "<p:cut thruBlk=\"1\"/>", 600), ("newsflash", "<p:newsflash/>", 1000),
        ("reveal, right", "<p14:reveal dir=\"r\"/>", 1600), ("reveal through black", "<p14:reveal thruBlk=\"1\"/>", 1600),
        ("zoom out", "<p14:warp dir=\"out\"/>", 1000), ("fly through in", "<p14:flythrough/>", 1000), ("fly through out", "<p14:flythrough dir=\"out\"/>", 1000), ("fly through, bounce", "<p14:flythrough hasBounce=\"1\"/>", 1000),
        ("pan", "<p14:pan dir=\"u\"/>", 1000), ("cover to a corner", "<p:cover dir=\"rd\"/>", 1000), ("uncover to a corner", "<p:pull dir=\"ru\"/>", 1000), ("push right", "<p:push dir=\"r\"/>", 1000), ("dissolve, long", "<p:dissolve/>", 1600),
    ];

    public static void WritePatterns(string folder)
    {
        const int still = 400;
        Directory.CreateDirectory(folder);
        using var p = NewPresentation.Create("en-US", "Test Author");
        var slides = new List<string> { Pattern(false, "", 0) };
        var list = new StringBuilder("# Second film: patterns\n\n| slide | what | length |\n|---|---|---|\n");
        foreach (var (name, element, length) in Patterns)
        {
            slides.Add(Pattern(slides.Count % 2 == 1, $"<p:transition spd=\"med\"{(length is { } ms ? $" p14:dur=\"{ms}\"" : "")} advTm=\"{still}\">{element}</p:transition>", slides.Count));
            list.Append(CultureInfo.InvariantCulture, $"| {slides.Count} | {name} | {length} |\n");
        }
        const string cut = "<p:transition spd=\"fast\" p14:dur=\"10\" advTm=\"{0}\"><p:cut/></p:transition>";
        slides.Add(Page(true, false, More(out var timing, 200, 2000), cut.Replace("{0}", "2500"), 0, timing));
        list.Append(CultureInfo.InvariantCulture, $"| {slides.Count} | filters, 2000 ms after 200 ms | |\n");
        slides.Add(Page(true, false, Chain(out timing), cut.Replace("{0}", "500"), 0, timing));
        list.Append(CultureInfo.InvariantCulture, $"| {slides.Count} | letters and what comes after them | |\n");
        Put(p, slides);
        File.WriteAllBytes(Path.Combine(folder, "show-moments.pptx"), p.ToBytes());
        File.WriteAllText(Path.Combine(folder, "show-moments.md"), list.ToString());
        Console.WriteLine($"{slides.Count} slides");
    }

    private static string Pattern(bool blue, string transition, int number)
    {
        var tree = new StringBuilder();
        for (var i = 0; i < 10; i++)
        {
            if (i > 0)
            {
                tree.Append(Box(300 + i, "v" + i, i * 96 - 1, 0, 2, 540, blue ? "9090FF" : "FF9090"));
                tree.Append(Box(320 + i, "h" + i, 0, i * 54 - 1, 960, 2, blue ? "9090FF" : "FF9090"));
            }
            tree.Append(Box(340 + i, "a" + i, i * 96 + 18, 58, 60, 46, blue ? "2020C0" : "C02020", text: i.ToString(CultureInfo.InvariantCulture)));
            tree.Append(Box(360 + i, "b" + i, 210, i * 54 + 4, 60, 46, blue ? "2020C0" : "C02020", text: ((char)('A' + i)).ToString()));
        }
        return Page(false, false, tree.ToString(), transition, number, ground: blue ? "2020C0" : "C02020");
    }

    /// <summary>The filters the first film does not have, two of them on a large shape, and some that take a shape away.</summary>
    private static string More(out string timing, int delay, int ms)
    {
        (string Filter, bool Leaves)[] all =
        [
            ("box(in)", false), ("box(out)", false), ("plus(out)", false), ("diamond(out)", false), ("barn(outVertical)", false), ("barn(inHorizontal)", false),
            ("wheel(4)", false), ("wheel(8)", false), ("blinds(vertical)", false), ("checkerboard(down)", false), ("randombar(vertical)", false), ("strips(upRight)", false),
            ("wipe(left)", true), ("circle(in)", true), ("circle(out)", true), ("box(in)", true), ("wheel(1)", true), ("dissolve", true), ("dissolve", false), ("randombar(horizontal)", false),
        ];
        var shapes = new StringBuilder();
        for (var i = 0; i < all.Length; i++) shapes.Append(i < 18 ? Box(i + 2, all[i].Filter, 20 + i % 6 * 156, 14 + i / 6 * 104, 140, 80, "000000") : Box(i + 2, all[i].Filter, 20 + (i - 18) * 468, 326, 452, 200, "000000"));
        timing = Timing(all.Select((e, i) =>
        {
            var hidden = Shown(i + 2).Replace("val=\"visible\"", "val=\"hidden\"").Replace("delay=\"0\"", $"delay=\"{ms - 1}\"");
            return (i + 2, 22, e.Leaves ? "exit" : "entr", 1, e.Leaves ? Filter(i + 2, e.Filter, ms).Replace("transition=\"in\"", "transition=\"out\"") + hidden : Shown(i + 2) + Filter(i + 2, e.Filter, ms), false);
        }), delay);
        return shapes.ToString();
    }

    /// <summary>
    /// Effects by letter and by word one after the other, on boxes with and without a body, coming and going. Small marks come "with" and
    /// "after" them, so the film tells what the next effect waits for.
    /// </summary>
    private static string Chain(out string timing)
    {
        const string words = "AB CD EF";
        string Gone(int s, int ms) => Filter(s, "fade", ms).Replace("transition=\"in\"", "transition=\"out\"") + Shown(s).Replace("val=\"visible\"", "val=\"hidden\"").Replace("delay=\"0\"", $"delay=\"{ms - 1}\"");
        string Mark(int s) => Shown(s);
        string By(string kind, int share, bool back = false) => $"<p:iterate type=\"{kind}\"{(back ? " backwards=\"1\"" : "")}><p:tmPct val=\"{share}\"/></p:iterate>";
        // shape, class, how it starts, delay, by what, behaviors, its body takes part
        (int Shape, string Class, string Start, int Delay, string Iterate, string Do, bool Body)[] effects =
        [
            (2, "entr", "withEffect", 300, By("lt", 50000), Shown(2) + Filter(2, "fade", 400), true), (20, "entr", "withEffect", 0, "", Mark(20), true), (21, "entr", "afterEffect", 0, "", Mark(21), true),
            (3, "entr", "afterEffect", 300, By("wd", 50000), Shown(3) + Filter(3, "fade", 400), true), (22, "entr", "withEffect", 0, "", Mark(22), true), (23, "entr", "afterEffect", 0, "", Mark(23), true),
            (4, "entr", "afterEffect", 300, By("lt", 50000), Shown(4) + Filter(4, "fade", 400), false), (24, "entr", "withEffect", 0, "", Mark(24), true), (25, "entr", "afterEffect", 0, "", Mark(25), true),
            (5, "exit", "afterEffect", 300, By("lt", 50000), Gone(5, 400), true), (26, "entr", "withEffect", 0, "", Mark(26), true), (27, "entr", "afterEffect", 0, "", Mark(27), true),
            (6, "entr", "afterEffect", 300, By("lt", 50000, true), Shown(6) + Filter(6, "fade", 400), true), (28, "entr", "withEffect", 0, "", Mark(28), true), (29, "entr", "afterEffect", 0, "", Mark(29), true),
            // a box without fill and line whose body is said to take part
            (7, "entr", "afterEffect", 300, By("lt", 50000), Shown(7) + Filter(7, "fade", 400), true), (30, "entr", "withEffect", 0, "", Mark(30), true), (31, "entr", "afterEffect", 0, "", Mark(31), true),
        ];
        var groups = new List<string>();
        var bodies = new StringBuilder();
        var now = new StringBuilder();
        foreach (var e in effects)
        {
            if (e.Start == "afterEffect")
            {
                groups.Add(now.ToString());
                now.Clear();
            }
            now.Append($"<p:par><p:cTn id=\"#\" presetID=\"{(e.Iterate.Length > 0 ? 10 : 1)}\" presetClass=\"{e.Class}\" presetSubtype=\"0\" fill=\"hold\" grpId=\"0\" nodeType=\"{e.Start}\"><p:stCondLst><p:cond delay=\"{e.Delay}\"/></p:stCondLst>{e.Iterate}<p:childTnLst>{e.Do}</p:childTnLst></p:cTn></p:par>");
            bodies.Append($"<p:bldP spid=\"{e.Shape}\" grpId=\"0\"{(e.Body ? " animBg=\"1\"" : "")}/>");
        }
        groups.Add(now.ToString());
        // when a group begins is worked out anew by who plays the file; here it only has to rise
        var inner = string.Concat(groups.Select(static (g, i) => $"<p:par><p:cTn id=\"#\" fill=\"hold\"><p:stCondLst><p:cond delay=\"{i * 1200}\"/></p:stCondLst><p:childTnLst>{g}</p:childTnLst></p:cTn></p:par>"));
        timing = Frame(inner, bodies.ToString());
        var shapes = new StringBuilder();
        for (var i = 0; i < 6; i++)
        {
            double x = 30 + i % 2 * 470, y = 30 + i / 2 * 170;
            var box = Box(i + 2, "text " + i, x, y, 300, 110, i == 5 ? "FFFFFF" : "1F4E9E", text: words);
            shapes.Append(i == 5 ? box.Replace("<a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill><a:ln>", "<a:noFill/><a:ln>").Replace("val=\"FFFFFF\"", "val=\"000000\"") : box);
            for (var k = 0; k < 2; k++) shapes.Append(Box(20 + i * 2 + k, "mark", x + 320 + k * 50, y + 35, 40, 40, k == 0 ? "00A000" : "E07000"));
        }
        return shapes.ToString();
    }
}
