using System.Globalization;
using System.IO;
using System.Text;
using System.Text.Json;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Writing;

namespace SlidesShowCheck;

/// <summary>
/// A presentation of less than half a minute for one purpose: a film PowerPoint makes of it shows what no file says - how soft edges are,
/// how movements get faster and slower, which way "Grow &amp; Turn" turns. Next to it a list of the moments worth looking at.
/// Black and white slides take turns, so an edge can be measured along a line of pixels; slides that move have a line at every tenth.
/// </summary>
internal static partial class Clip
{
    private const string Names = "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\"";

    /// <param name="Element">What stands inside of p:transition.</param>
    /// <param name="Length">Of the transition, in milliseconds.</param>
    /// <param name="Lines">The slide has lines at every tenth of its width and height.</param>
    private sealed record Change(string Name, string Element, int Length, bool Lines, string Question);

    private const int Still = 150;

    private static readonly double[] Edges = [0.25, 0.5, 0.75], Way = [0.1, 0.25, 0.5, 0.75, 0.9];

    /// <summary>The order matters: every second one leads to a white slide. A shadow is only seen on white (what is covered, what is uncovered), a white flash only on black.</summary>
    private static readonly Change[] Changes =
    [
        new("fade", "<p:fade/>", 700, false, "Is the fade even? Brightness at each moment."),
        new("wipe", "<p:wipe/>", 900, false, "Width of the soft edge; is the movement even?"),
        new("split", "<p:split orient=\"vert\"/>", 900, false, "Width of the soft edges; is the movement even?"),
        new("circle", "<p:circle/>", 900, false, "Soft or sharp edge; is it a circle or an ellipse?"),
        new("corner", "<p:strips dir=\"rd\"/>", 900, false, "Soft edge or steps; which angle?"),
        new("clock", "<p:wheel spokes=\"1\"/>", 900, false, "Soft or sharp edge; is the movement even?"),
        new("box", "<p:zoom/>", 700, false, "Soft or sharp edge?"),
        new("push", "<p:push dir=\"u\"/>", 1000, true, "Where does the slide stand at each moment (easing)?"),
        new("reveal", "<p14:reveal/>", 2000, true, "How far do both slides glide, when does each fade?"),
        new("cover", "<p:cover/>", 1000, true, "Easing; how wide and dark is the shadow?"),
        new("uncover", "<p:pull/>", 1000, true, "Easing; how wide and dark is the shadow?"),
        new("flash", "<p14:flash/>", 800, true, "When is it white, how does the white go?"),
        new("zoom", "<p14:warp dir=\"in\"/>", 1000, true, "Sizes and opacity of both slides at each moment."),
        new("blinds", "<p:blinds dir=\"vert\"/>", 600, false, "How many slats?"),
        new("checkerboard", "<p:checker/>", 600, false, "How many fields, how do they grow?"),
        new("random bars", "<p:randomBar/>", 600, false, "How thin are the bars?"),
        new("dissolve", "<p:dissolve/>", 600, false, "How large are the fields?"),
        new("comb", "<p:comb/>", 700, true, "How many stripes, easing?"),
    ];

    private sealed record Moment(double Seconds, int Frame, int Slide, string What, double Share, string Question);

    public static void Write(string folder)
    {
        Directory.CreateDirectory(folder);
        using var p = NewPresentation.Create("en-US", "Test Author");
        var slides = new List<string> { Page(false, false, "", "", 0) };
        var moments = new List<Moment>();
        double now = 0;

        // the first slide only stands there, so that the film has a quiet beginning
        now += 300;
        for (var i = 0; i < Changes.Length; i++)
        {
            var c = Changes[i];
            slides.Add(Page(i % 2 == 0, c.Lines, "", $"<p:transition spd=\"med\" p14:dur=\"{c.Length}\" advTm=\"{Still}\">{c.Element}</p:transition>", i + 1));
            foreach (var share in c.Lines || c.Name is "fade" ? Way : Edges) Add(now + c.Length * share, slides.Count, c.Name, share, c.Question);
            now += c.Length + Still;
        }

        // effects on objects, all at the same time
        // letters come after their box, each time after the delay: 200 + 1000 + 200 + 1800 + 200 + 1000 + 200 + 2000
        const int before = 200, shapes = 2000, letters = 6600;
        slides.Add(Page(true, false, Shapes(out var timing, before, shapes), "<p:transition spd=\"fast\" p14:dur=\"10\" advTm=\"2300\"><p:cut/></p:transition>", 0, timing));
        foreach (var share in new[] { 0.1, 0.2, 0.3, 0.4, 0.5, 0.6, 0.75, 0.9 }) Add(now + 10 + before + shapes * share, slides.Count, "objects", share, "Turning direction of Grow & Turn (the arrow), soft or sharp edges, circle or ellipse, numbers of slats, bars and fields, mirrored Swivel, even movement of Fly In.");
        now += 10 + 2300;
        slides.Add(Page(true, false, Texts(out timing, before), "<p:transition spd=\"fast\" p14:dur=\"10\" advTm=\"2900\"><p:cut/></p:transition>", 0, timing));
        for (var t = 100; t < letters - before; t += 200) Add(now + 10 + before + t, slides.Count, "letters", Math.Round((double)t / letters, 3), "When does the box behind the letters come and does it wave along; do spaces count as letters; how bold is bold; how do letters grow.");
        // longer than its advance time says: a slide does not go before its effects are over
        now += 10 + letters;

        Put(p, slides);
        File.WriteAllBytes(Path.Combine(folder, "show-moments.pptx"), p.ToBytes());
        File.WriteAllText(Path.Combine(folder, "show-moments.json"), JsonSerializer.Serialize(new { seconds = now / 1000, framesPerSecond = 30, slides = slides.Count, moments }, new JsonSerializerOptions { WriteIndented = true }));
        File.WriteAllText(Path.Combine(folder, "show-moments.md"), Describe(now / 1000, slides.Count, moments));
        Console.WriteLine($"{slides.Count} slides, {now / 1000:0.0} s, {moments.Count} moments");

        void Add(double ms, int slide, string what, double share, string question) => moments.Add(new Moment(Math.Round(ms / 1000, 3), (int)Math.Round(ms / 1000 * 30), slide, what, share, question));
    }

    private static string Describe(double seconds, int slides, List<Moment> moments)
    {
        var b = new StringBuilder($"""
            # Film of show-moments.pptx: what is needed

            {slides} slides, {seconds.ToString("0.0", CultureInfo.InvariantCulture)} s. Export: 30 pictures per second, 1280 x 720 or larger, times of the file used (UseTimingsAndNarrations), no sound.
            The times below count the transition of a slide first and its waiting time after it. Should PowerPoint count the waiting time from the beginning of the transition, the film is about
            {(Changes.Length * Still / 1000.0).ToString("0.0", CultureInfo.InvariantCulture)} s shorter and every slide begins {Still / 1000.0:0.00} s earlier than the one before did. Black and white take turns, so every beginning can be found in the film. Best is to keep all pictures of it.

            | s | picture | slide | what | share | question |
            |---|---|---|---|---|---|

            """.Replace("\r\n", "\n"));
        var last = "";
        foreach (var m in moments)
        {
            b.Append(CultureInfo.InvariantCulture, $"| {m.Seconds:0.000} | {m.Frame} | {m.Slide} | {m.What} | {m.Share:0.##} | {(m.What == last ? "" : m.Question)} |\n");
            last = m.What;
        }
        return b.ToString();
    }

    // ───────────── slides ─────────────

    private static string Emu(double points) => ((long)Math.Round(points * 12700)).ToString(CultureInfo.InvariantCulture);

    private static string Page(bool white, bool lines, string shapes, string transition, int number, string timing = "", string? ground = null)
    {
        var tree = new StringBuilder();
        if (lines)
        {
            // every tenth, the one in the middle thicker
            var id = 100;
            for (var i = 1; i < 10; i++)
            {
                tree.Append(Box(id++, "v" + i, i * 96 - (i == 5 ? 2 : 0.5), 0, i == 5 ? 4 : 1, 540, "808080"));
                tree.Append(Box(id++, "h" + i, 0, i * 54 - (i == 5 ? 2 : 0.5), 960, i == 5 ? 4 : 1, "808080"));
            }
        }
        tree.Append(shapes);
        var change = transition.Length == 0 ? $"<p:transition advTm=\"300\"/>"
            : $"<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice xmlns:p14=\"http://schemas.microsoft.com/office/powerpoint/2010/main\" Requires=\"p14\">{transition}</mc:Choice><mc:Fallback><p:transition spd=\"med\"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>";
        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<p:sld {Names}><p:cSld name=\"{number}\"><p:bg><p:bgPr><a:solidFill><a:srgbClr val=\"{ground ?? (white ? "FFFFFF" : "000000")}\"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>"
            + $"<p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"0\" cy=\"0\"/></a:xfrm></p:grpSpPr>{tree}</p:spTree></p:cSld>"
            + $"<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>{change}{timing}</p:sld>";
    }

    private static string Box(int id, string name, double x, double y, double w, double h, string color, string preset = "rect", string? text = null) =>
        $"<p:sp><p:nvSpPr><p:cNvPr id=\"{id}\" name=\"{name}\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"{Emu(x)}\" y=\"{Emu(y)}\"/><a:ext cx=\"{Emu(w)}\" cy=\"{Emu(h)}\"/></a:xfrm><a:prstGeom prst=\"{preset}\"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr>"
        + $"<p:txBody><a:bodyPr wrap=\"none\" lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\" anchor=\"ctr\"/><a:lstStyle/><a:p><a:pPr algn=\"ctr\"/>{(text is null ? "<a:endParaRPr lang=\"en-US\" sz=\"1200\"/>" : $"<a:r><a:rPr lang=\"en-US\" sz=\"3600\"><a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill><a:latin typeface=\"Arial\"/></a:rPr><a:t>{text}</a:t></a:r>")}</a:p></p:txBody></p:sp>";

    private static void Put(OfficePackage p, List<string> slides)
    {
        const string main = "ppt/presentation.xml", type = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml";
        var ids = new StringBuilder();
        for (var i = 0; i < slides.Count; i++)
        {
            var part = $"ppt/slides/slide{i + 1}.xml";
            p.SetText(part, slides[i], type);
            if (i == 0)
            {
                // it exists already, with the layout of a title slide; the picture of the layout is empty
                ids.Append($"<p:sldId id=\"256\" r:id=\"{p.RelsOf(main).First(static r => r.Kind == "slide").Id}\"/>");
                continue;
            }
            p.AddRel(part, "slideLayout", "ppt/slideLayouts/slideLayout7.xml");
            ids.Append($"<p:sldId id=\"{256 + i}\" r:id=\"{p.AddRel(main, "slide", part)}\"/>");
        }
        var xml = p.ReadText(main);
        int from = xml.IndexOf("<p:sldIdLst>", StringComparison.Ordinal), to = xml.IndexOf("</p:sldIdLst>", StringComparison.Ordinal);
        p.SetText(main, xml[..from] + "<p:sldIdLst>" + ids + xml[to..]);
        var app = p.ReadText("docProps/app.xml");
        p.SetText("docProps/app.xml", app.Replace("<Slides>1</Slides>", $"<Slides>{slides.Count}</Slides>"));
    }

    // ───────────── effects ─────────────

    private static string Target(int shape) => $"<p:tgtEl><p:spTgt spid=\"{shape}\"/></p:tgtEl>";

    private static string Shown(int shape) => $"<p:set><p:cBhvr><p:cTn id=\"#\" dur=\"1\" fill=\"hold\"><p:stCondLst><p:cond delay=\"0\"/></p:stCondLst></p:cTn>{Target(shape)}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val=\"visible\"/></p:to></p:set>";

    private static string Filter(int shape, string filter, int ms) => $"<p:animEffect transition=\"in\" filter=\"{filter}\"><p:cBhvr><p:cTn id=\"#\" dur=\"{ms}\"/>{Target(shape)}</p:cBhvr></p:animEffect>";

    private static string Keys(int shape, string attribute, int ms, string from, string to, string? formula = null) =>
        $"<p:anim calcmode=\"lin\" valueType=\"num\"><p:cBhvr><p:cTn id=\"#\" dur=\"{ms}\" fill=\"hold\"/>{Target(shape)}<p:attrNameLst><p:attrName>{attribute}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm=\"0\"{(formula is null ? "" : $" fmla=\"{formula}\"")}><p:val>{Value(from)}</p:val></p:tav><p:tav tm=\"100000\"><p:val>{Value(to)}</p:val></p:tav></p:tavLst></p:anim>";

    private static string Value(string v) => double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out _) ? $"<p:fltVal val=\"{v}\"/>" : $"<p:strVal val=\"{v}\"/>";

    /// <summary>All effects together, starting with the slide, as PowerPoint writes it.</summary>
    private static string Timing(IEnumerable<(int Shape, int Preset, string Class, int Subtype, string Behaviors, bool ByLetters)> effects, int delay)
    {
        var list = effects.ToList();
        var inner = string.Concat(list.Select(e => $"<p:par><p:cTn id=\"#\" presetID=\"{e.Preset}\" presetClass=\"{e.Class}\" presetSubtype=\"{e.Subtype}\" fill=\"hold\" grpId=\"0\" nodeType=\"withEffect\"><p:stCondLst><p:cond delay=\"{delay}\"/></p:stCondLst>{(e.ByLetters ? "<p:iterate type=\"lt\"><p:tmPct val=\"10000\"/></p:iterate>" : "")}<p:childTnLst>{e.Behaviors}</p:childTnLst></p:cTn></p:par>"));
        return Frame("<p:par><p:cTn id=\"#\" fill=\"hold\"><p:stCondLst><p:cond delay=\"0\"/></p:stCondLst><p:childTnLst>" + inner + "</p:childTnLst></p:cTn></p:par>", string.Concat(list.Select(static e => $"<p:bldP spid=\"{e.Shape}\" grpId=\"0\" animBg=\"1\"/>")));
    }

    /// <summary>What stands around the groups of a step that starts with the slide, and the numbers.</summary>
    private static string Frame(string groups, string builds)
    {
        var xml = "<p:timing><p:tnLst><p:par><p:cTn id=\"#\" dur=\"indefinite\" restart=\"never\" nodeType=\"tmRoot\"><p:childTnLst><p:seq concurrent=\"1\" nextAc=\"seek\"><p:cTn id=\"#\" dur=\"indefinite\" nodeType=\"mainSeq\"><p:childTnLst>"
            + "<p:par><p:cTn id=\"#\" fill=\"hold\"><p:stCondLst><p:cond delay=\"indefinite\"/><p:cond evt=\"onBegin\" delay=\"0\"><p:tn val=\"2\"/></p:cond></p:stCondLst><p:childTnLst>"
            + groups + "</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:prevCondLst><p:cond evt=\"onPrev\" delay=\"0\"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt=\"onNext\" delay=\"0\"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>"
            + $"<p:bldLst>{builds}</p:bldLst></p:timing>";
        var id = 1;
        var parts = xml.Split("id=\"#\"");
        return string.Concat(parts.Select((s, i) => i == 0 ? s : $"id=\"{id++}\"" + s));
    }

    private static string Shapes(out string timing, int delay, int ms)
    {
        (string Name, int Preset, int Subtype, Func<int, string> Do)[] all =
        [
            ("grow and turn", 31, 0, s => Keys(s, "ppt_w", ms, "0", "#ppt_w") + Keys(s, "ppt_h", ms, "0", "#ppt_h") + Keys(s, "style.rotation", ms, "90", "0") + Filter(s, "fade", ms)),
            ("swivel", 19, 10, s => Keys(s, "ppt_w", ms, "0", "1", "#ppt_w*sin(2.5*pi*$)") + Keys(s, "ppt_h", ms, "#ppt_h", "#ppt_h")),
            ("fade", 10, 0, s => Filter(s, "fade", ms)), ("wipe left", 22, 8, s => Filter(s, "wipe(left)", ms)), ("wipe up", 22, 1, s => Filter(s, "wipe(up)", ms)),
            ("circle in", 6, 16, s => Filter(s, "circle(in)", ms)), ("circle out", 6, 32, s => Filter(s, "circle(out)", ms)), ("diamond", 8, 16, s => Filter(s, "diamond(in)", ms)), ("plus", 13, 16, s => Filter(s, "plus(in)", ms)),
            ("split", 16, 21, s => Filter(s, "barn(inVertical)", ms)), ("wheel", 21, 1, s => Filter(s, "wheel(1)", ms)), ("wedge", 20, 0, s => Filter(s, "wedge", ms)), ("blinds", 3, 10, s => Filter(s, "blinds(horizontal)", ms)),
            ("checkerboard", 5, 10, s => Filter(s, "checkerboard(across)", ms)), ("random bars", 14, 10, s => Filter(s, "randombar(horizontal)", ms)), ("strips", 18, 12, s => Filter(s, "strips(downLeft)", ms)), ("dissolve", 9, 0, s => Filter(s, "dissolve", ms)),
            // in the last row, so that it does not fly over the others
            ("fly in", 2, 4, s => Keys(s, "ppt_x", ms, "#ppt_x", "#ppt_x") + Keys(s, "ppt_y", ms, "1+#ppt_h/2", "#ppt_y")),
        ];
        var shapes = new StringBuilder();
        for (var i = 0; i < all.Length; i++) shapes.Append(Box(i + 2, all[i].Name, 20 + i % 6 * 156, 30 + i / 6 * 170, 140, 80, "000000", i < 2 ? "rightArrow" : "rect"));
        timing = Timing(all.Select((e, i) => (i + 2, e.Preset, "entr", e.Subtype, Shown(i + 2) + e.Do(i + 2), false)), delay);
        return shapes.ToString();
    }

    /// <summary>Nine letters and a space in four boxes.</summary>
    private static string Texts(out string timing, int delay)
    {
        const string words = "ABCDE FGHI";
        string Turn(int s, int by, int after) => $"<p:animRot by=\"{by}\"><p:cBhvr><p:cTn id=\"#\" dur=\"125\" fill=\"hold\"><p:stCondLst><p:cond delay=\"{after}\"/></p:stCondLst></p:cTn>{Target(s)}<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>";
        string Set(int s, string attribute, string value) => $"<p:set><p:cBhvr override=\"childStyle\"><p:cTn id=\"#\" dur=\"1000\" fill=\"hold\"/>{Target(s)}<p:attrNameLst><p:attrName>{attribute}</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val=\"{value}\"/></p:to></p:set>";
        (int, int, string, int, string, bool)[] effects =
        [
            (2, 10, "entr", 0, Shown(2) + Filter(2, "fade", 1000), true),
            (3, 34, "emph", 0, $"<p:animMotion origin=\"layout\" path=\"M 0.0 0.0 L 0.0 -0.07213\" pathEditMode=\"relative\" ptsTypes=\"\"><p:cBhvr><p:cTn id=\"#\" dur=\"250\" accel=\"50000\" decel=\"50000\" autoRev=\"1\" fill=\"hold\"><p:stCondLst><p:cond delay=\"0\"/></p:stCondLst></p:cTn>{Target(3)}<p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr></p:animMotion>" + Turn(3, 1500000, 0) + Turn(3, -1500000, 125) + Turn(3, -1500000, 250) + Turn(3, 1500000, 375), true),
            (4, 15, "emph", 0, Set(4, "style.fontWeight", "bold"), true),
            (5, 4, "emph", 2, $"<p:anim to=\"1.5\" calcmode=\"lin\" valueType=\"num\"><p:cBhvr override=\"childStyle\"><p:cTn id=\"#\" dur=\"2000\" fill=\"hold\"/>{Target(5)}<p:attrNameLst><p:attrName>style.fontSize</p:attrName></p:attrNameLst></p:cBhvr></p:anim>", false),
        ];
        timing = Timing(effects, delay);
        return Box(2, "fade by letter", 40, 60, 400, 120, "1F4E9E", text: words) + Box(3, "wave", 520, 60, 400, 120, "1F4E9E", text: words) + Box(4, "bold", 40, 330, 400, 120, "1F4E9E", text: words) + Box(5, "font size", 520, 330, 400, 120, "1F4E9E", text: words);
    }
}
