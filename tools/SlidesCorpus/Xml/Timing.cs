using System.Text;

namespace SlidesCorpus.Xml;

/// <summary>Transitions as PowerPoint writes them: old ones plain, newer ones as a choice with a fallback.</summary>
public static class Transitions
{
    /// <summary>One of the first transitions: "fade", "push dir=\"u\"", "wheel spokes=\"4\"". <paramref name="advance"/> = seconds until the next slide.</summary>
    public static string Old(string inner, string speed = "med", double? advance = null, bool click = true, string sound = "") =>
        $"<p:transition{(speed == "fast" ? "" : $" spd=\"{speed}\"")}{(click ? "" : " advClick=\"0\"")}{(advance is { } a ? $" advTm=\"{(int)(a * 1000)}\"" : "")}>{(inner.Length == 0 ? "" : $"<p:{inner}/>")}{sound}</p:transition>";

    /// <summary>The same with an exact length, which only newer versions know.</summary>
    public static string Timed(string inner, int milliseconds, double? advance = null)
    {
        var tail = advance is { } a ? $" advTm=\"{(int)(a * 1000)}\"" : "";
        return $"<mc:AlternateContent xmlns:mc=\"{Ns.Mc}\"><mc:Choice xmlns:p14=\"{Ns.P14}\" Requires=\"p14\"><p:transition spd=\"slow\" p14:dur=\"{milliseconds}\"{tail}><p:{inner}/></p:transition></mc:Choice><mc:Fallback><p:transition spd=\"slow\"{tail}><p:{inner}/></p:transition></mc:Fallback></mc:AlternateContent>";
    }

    /// <summary>A transition of 2010 ("vortex dir=\"r\"") or 2013 ("prstTrans prst=\"fallOver\""); older versions fade.</summary>
    public static string New(string prefix, string inner, int milliseconds) => prefix == "p14"
        ? $"<mc:AlternateContent xmlns:mc=\"{Ns.Mc}\"><mc:Choice xmlns:p14=\"{Ns.P14}\" Requires=\"p14\"><p:transition spd=\"slow\" p14:dur=\"{milliseconds}\"><p14:{inner}/></p:transition></mc:Choice><mc:Fallback><p:transition spd=\"slow\"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>"
        : $"<mc:AlternateContent xmlns:mc=\"{Ns.Mc}\"><mc:Choice xmlns:p15=\"{Ns.P15}\" Requires=\"p15\"><p:transition spd=\"slow\" xmlns:p14=\"{Ns.P14}\" p14:dur=\"{milliseconds}\"><p15:{inner}/></p:transition></mc:Choice><mc:Fallback><p:transition spd=\"slow\"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>";

    public static string Morph(int milliseconds) => $"<mc:AlternateContent xmlns:mc=\"{Ns.Mc}\"><mc:Choice xmlns:p159=\"http://schemas.microsoft.com/office/powerpoint/2015/09/main\" Requires=\"p159\"><p:transition spd=\"slow\" xmlns:p14=\"{Ns.P14}\" p14:dur=\"{milliseconds}\"><p159:morph option=\"byObject\"/></p:transition></mc:Choice><mc:Fallback><p:transition spd=\"slow\"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>";
}

/// <summary>When an effect starts.</summary>
public enum Start { Click, With, After }

/// <summary>Builds p:timing: a sequence of clicks, each with effects one after another or together.</summary>
public sealed class Timing
{
    private sealed record Effect(int Preset, string Class, int Sub, Start Start, int Shape, string Behaviors, int Length, int Delay, string Extra);

    private readonly List<Effect> _effects = [];
    private readonly List<string> _builds = [];
    private readonly HashSet<int> _whole = [];
    private readonly StringBuilder _media = new();
    private (int Trigger, List<Effect> Effects)? _interactive;
    private bool _toTrigger;

    /// <summary>Following effects run when <paramref name="shape"/> is clicked, not in the main sequence.</summary>
    public void Trigger(int shape)
    {
        _interactive = (shape, []);
        _toTrigger = true;
    }

    private static string Target(int shape, string inner = "") => $"<p:tgtEl><p:spTgt spid=\"{shape}\"{(inner.Length == 0 ? "/>" : $">{inner}</p:spTgt>")}</p:tgtEl>";

    /// <summary>
    /// Adds an effect. Entrances and exits: appear, fade, fly, wipe, split, zoom, wheel, shape, blinds, random. Emphasis: grow, spin, color, transparency, teeter.
    /// Motion: a path like "M 0 0 L 0.25 0 E". <paramref name="paragraph"/> = one paragraph of the text (-1 = the whole shape).
    /// </summary>
    public void Add(int shape, string what, Start start = Start.Click, string kind = "entr", int length = 500, int delay = 0, int paragraph = -1, string? dir = null, string extra = "", string? target = null)
    {
        var tgt = Target(shape, target ?? (paragraph < 0 ? "" : $"<p:txEl><p:pRg st=\"{paragraph}\" end=\"{paragraph}\"/></p:txEl>"));
        var exit = kind == "exit";
        string Set(int at) => $"<p:set><p:cBhvr><p:cTn id=\"@\" dur=\"1\" fill=\"hold\"><p:stCondLst><p:cond delay=\"{at}\"/></p:stCondLst></p:cTn>{tgt}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val=\"{(exit ? "hidden" : "visible")}\"/></p:to></p:set>";
        string Filter(string f) => $"<p:animEffect transition=\"{(exit ? "out" : "in")}\" filter=\"{f}\"><p:cBhvr><p:cTn id=\"@\" dur=\"{length}\"/>{tgt}</p:cBhvr></p:animEffect>";
        string Move(string attr, string from, string to) => $"<p:anim calcmode=\"lin\" valueType=\"num\"><p:cBhvr additive=\"base\"><p:cTn id=\"@\" dur=\"{length}\"{(exit ? "" : " fill=\"hold\"")}/>{tgt}<p:attrNameLst><p:attrName>{attr}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm=\"0\"><p:val>{Value(exit ? to : from)}</p:val></p:tav><p:tav tm=\"100000\"><p:val>{Value(exit ? from : to)}</p:val></p:tav></p:tavLst></p:anim>";
        static string Value(string v) => v == "0" ? "<p:fltVal val=\"0\"/>" : $"<p:strVal val=\"{v}\"/>";
        string Both(string body) => exit ? body + Set(length - 1) : Set(0) + body;

        var (preset, sub, behaviors) = (kind, what) switch
        {
            (_, "appear") => (1, 0, Set(0)),
            (_, "fly") => (2, dir switch { "l" => 8, "r" => 2, "t" => 1, _ => 4 }, Both(Move("ppt_x", dir switch { "l" => "0-#ppt_w/2", "r" => "1+#ppt_w/2", _ => "#ppt_x" }, "#ppt_x") + Move("ppt_y", dir switch { "t" => "0-#ppt_h/2", "l" or "r" => "#ppt_y", _ => "1+#ppt_h/2" }, "#ppt_y"))),
            (_, "blinds") => (3, 10, Both(Filter("blinds(horizontal)"))),
            (_, "shape") => (6, 16, Both(Filter("circle(in)"))),
            (_, "fade") => (10, 0, Both(Filter("fade"))),
            (_, "random") => (14, 10, Both(Filter("randombar(horizontal)"))),
            (_, "split") => (16, 21, Both(Filter("barn(inVertical)"))),
            (_, "wheel") => (21, 1, Both(Filter("wheel(1)"))),
            (_, "wipe") => (22, dir switch { "l" => 8, "r" => 2, "t" => 1, _ => 4 }, Both(Filter($"wipe({dir switch { "l" => "left", "r" => "right", "t" => "up", _ => "down" }})"))),
            (_, "zoom") => (53, exit ? 32 : 16, Both(Move("ppt_w", "0", "#ppt_w") + Move("ppt_h", "0", "#ppt_h") + Filter("fade"))),
            ("emph", "grow") => (6, 0, $"<p:animScale><p:cBhvr><p:cTn id=\"@\" dur=\"{length}\" fill=\"hold\"/>{tgt}</p:cBhvr><p:by x=\"150000\" y=\"150000\"/></p:animScale>"),
            ("emph", "spin") => (8, 0, $"<p:animRot by=\"21600000\"><p:cBhvr><p:cTn id=\"@\" dur=\"{length}\" fill=\"hold\"/>{tgt}<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>"),
            ("emph", "color") => (1, 2, $"<p:animClr clrSpc=\"rgb\" dir=\"cw\"><p:cBhvr><p:cTn id=\"@\" dur=\"{length}\" fill=\"hold\"/>{tgt}<p:attrNameLst><p:attrName>fillcolor</p:attrName></p:attrNameLst></p:cBhvr><p:to>{Dml.Clr(dir ?? "accent2")}</p:to></p:animClr><p:set><p:cBhvr><p:cTn id=\"@\" dur=\"{length}\" fill=\"hold\"/>{tgt}<p:attrNameLst><p:attrName>fill.type</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val=\"solid\"/></p:to></p:set><p:set><p:cBhvr><p:cTn id=\"@\" dur=\"{length}\" fill=\"hold\"/>{tgt}<p:attrNameLst><p:attrName>fill.on</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val=\"true\"/></p:to></p:set>"),
            ("emph", "transparency") => (9, 0, $"<p:set><p:cBhvr rctx=\"PPT\"><p:cTn id=\"@\" dur=\"indefinite\"/>{tgt}<p:attrNameLst><p:attrName>style.opacity</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val=\"0.5\"/></p:to></p:set><p:animEffect filter=\"image\" prLst=\"opacity: 0.5\"><p:cBhvr rctx=\"IE\"><p:cTn id=\"@\" dur=\"indefinite\"/>{tgt}</p:cBhvr></p:animEffect>"),
            ("emph", "teeter") => (32, 0, string.Concat(new[] { (120000, 0.1), (-240000, 0.2), (240000, 0.4), (-240000, 0.6), (120000, 0.8) }.Select(t => $"<p:animRot by=\"{t.Item1}\"><p:cBhvr><p:cTn id=\"@\" dur=\"{length / 5}\" fill=\"hold\"><p:stCondLst><p:cond delay=\"{(t.Item2 < 0.15 ? 0 : (int)(length * t.Item2))}\"/></p:stCondLst></p:cTn>{tgt}<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>"))),
            ("path", _) => (0, 0, $"<p:animMotion origin=\"layout\" path=\"{what}\" pathEditMode=\"relative\" rAng=\"0\" ptsTypes=\"{new string('A', what.Count(c => c is 'M' or 'L' or 'C'))}\"><p:cBhvr><p:cTn id=\"@\" dur=\"{length}\" fill=\"hold\"/>{tgt}<p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr></p:animMotion>"),
            _ => throw new InvalidOperationException($"Unknown effect {kind} {what}."),
        };
        // Exits measure from where the shape is, written without the "#".
        if (exit) behaviors = behaviors.Replace("#ppt_", "ppt_", StringComparison.Ordinal);
        var effect = new Effect(preset, kind, sub, start, shape, behaviors, what == "appear" ? 1 : length, delay, extra);
        if (_toTrigger) _interactive!.Value.Effects.Add(effect);
        else _effects.Add(effect);
    }

    /// <summary>Says how a text shape builds: by paragraph of the first level, or "whole" with everything it has. Every effect of a whole shape is a group of its own.</summary>
    public void Build(int shape, string how = "p")
    {
        if (how == "whole") _whole.Add(shape);
        else _builds.Add($"<p:bldP spid=\"{shape}\" grpId=\"0\" build=\"{how}\"/>");
    }

    private IEnumerable<Effect> All => _interactive is { } t ? _effects.Concat(t.Effects) : _effects;

    private string Group(Effect e)
    {
        if (e.Class == "mediacall") return "";
        if (_whole.Contains(e.Shape)) return $" grpId=\"{All.Where(o => o.Shape == e.Shape).TakeWhile(o => !ReferenceEquals(o, e)).Count()}\"";
        return _builds.Any(b => b.Contains($"spid=\"{e.Shape}\"", StringComparison.Ordinal)) ? " grpId=\"0\"" : "";
    }

    public void BuildGraphic(int shape, string? chart = null) => _builds.Add($"<p:bldGraphic spid=\"{shape}\" grpId=\"0\">{(chart is null ? "<p:bldAsOne/>" : $"<p:bldSub><a:bldChart bld=\"{chart}\"/></p:bldSub>")}</p:bldGraphic>");

    /// <summary>Plays a sound or film.</summary>
    public void Play(int shape, bool video, int length, Start start = Start.Click)
    {
        _effects.Add(new Effect(1, "mediacall", 0, start, shape, $"<p:cmd type=\"call\" cmd=\"playFrom(0.0)\"><p:cBhvr><p:cTn id=\"@\" dur=\"{length}\" fill=\"hold\"/>{Target(shape)}</p:cBhvr></p:cmd>", length, 0, ""));
        var tag = video ? "video" : "audio";
        _media.Append($"<p:{tag}><p:cMediaNode vol=\"80000\"><p:cTn id=\"@\" fill=\"hold\" display=\"0\"><p:stCondLst><p:cond delay=\"indefinite\"/></p:stCondLst>{(video ? "" : "<p:endCondLst><p:cond evt=\"onStopAudio\" delay=\"0\"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:endCondLst>")}</p:cTn>{Target(shape)}</p:cMediaNode></p:{tag}>");
    }

    private string Sequence(List<Effect> effects)
    {
        var sb = new StringBuilder();
        for (var i = 0; i < effects.Count;)
        {
            // One click: until the next effect that waits for one.
            var end = i + 1;
            while (end < effects.Count && effects[end].Start != Start.Click) end++;
            var first = effects[i].Start == Start.Click ? "" : "<p:cond evt=\"onBegin\" delay=\"0\"><p:tn val=\"2\"/></p:cond>";
            sb.Append($"<p:par><p:cTn id=\"@\" fill=\"hold\"><p:stCondLst><p:cond delay=\"indefinite\"/>{first}</p:stCondLst><p:childTnLst>");
            var time = 0;
            while (i < end)
            {
                var stop = i + 1;
                while (stop < end && effects[stop].Start != Start.After) stop++;
                sb.Append($"<p:par><p:cTn id=\"@\" fill=\"hold\"><p:stCondLst><p:cond delay=\"{time}\"/></p:stCondLst><p:childTnLst>");
                time += Enumerable.Range(i, stop - i).Max(k => effects[k].Length + effects[k].Delay);
                for (; i < stop; i++)
                {
                    var e = effects[i];
                    sb.Append($"<p:par><p:cTn id=\"@\" presetID=\"{e.Preset}\" presetClass=\"{e.Class}\" presetSubtype=\"{e.Sub}\"{(e.Extra.Length > 0 ? " " + e.Extra : "")} fill=\"hold\"{Group(e)} nodeType=\"{e.Start switch { Start.Click => "clickEffect", Start.With => "withEffect", _ => "afterEffect" }}\"><p:stCondLst><p:cond delay=\"{e.Delay}\"/></p:stCondLst><p:childTnLst>{e.Behaviors}</p:childTnLst></p:cTn></p:par>");
                }
                sb.Append("</p:childTnLst></p:cTn></p:par>");
            }
            sb.Append("</p:childTnLst></p:cTn></p:par>");
        }
        return sb.ToString();
    }

    public override string ToString()
    {
        var main = _effects.Count == 0 ? "" : $"<p:seq concurrent=\"1\" nextAc=\"seek\"><p:cTn id=\"@\" dur=\"indefinite\" nodeType=\"mainSeq\"><p:childTnLst>{Sequence(_effects)}</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt=\"onPrev\" delay=\"0\"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt=\"onNext\" delay=\"0\"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>";
        var extra = _interactive is not { } t ? "" : $"<p:seq concurrent=\"1\" nextAc=\"seek\"><p:cTn id=\"@\" restart=\"whenNotActive\" fill=\"hold\" evtFilter=\"cancelBubble\" nodeType=\"interactiveSeq\"><p:stCondLst><p:cond evt=\"onClick\" delay=\"0\">{Target(t.Trigger)}</p:cond></p:stCondLst><p:endSync evt=\"end\" delay=\"0\"><p:rtn val=\"all\"/></p:endSync><p:childTnLst>{Sequence(t.Effects).Replace("<p:cond delay=\"indefinite\"/>", "<p:cond delay=\"0\"/>")}</p:childTnLst></p:cTn><p:nextCondLst><p:cond evt=\"onClick\" delay=\"0\">{Target(t.Trigger)}</p:cond></p:nextCondLst></p:seq>";
        var builds = _builds.Concat(_whole.SelectMany(w => Enumerable.Range(0, All.Count(e => e.Shape == w)).Select(g => $"<p:bldP spid=\"{w}\" grpId=\"{g}\" animBg=\"1\"/>"))).ToArray();
        var all = $"<p:timing><p:tnLst><p:par><p:cTn id=\"@\" dur=\"indefinite\" restart=\"never\" nodeType=\"tmRoot\"><p:childTnLst>{main}{extra}{_media}</p:childTnLst></p:cTn></p:par></p:tnLst>{(builds.Length == 0 ? "" : $"<p:bldLst>{string.Concat(builds)}</p:bldLst>")}</p:timing>";
        // Time nodes are numbered in reading order.
        var sb = new StringBuilder(all.Length);
        var (at, id) = (0, 1);
        for (int next; (next = all.IndexOf("id=\"@\"", at, StringComparison.Ordinal)) >= 0; at = next + 6) sb.Append(all, at, next - at).Append($"id=\"{id++}\"");
        return sb.Append(all, at, all.Length - at).ToString();
    }
}
