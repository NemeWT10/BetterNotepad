using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Slides.Timing;

namespace BetterNotepad.OpenDocument.Slides;

/// <summary>Transitions and animations of a slide on their way out: p:transition and p:timing → smil: and anim:, node by node.</summary>
/// <param name="ids">The id of a shape, or of one of its paragraphs (−1 = the shape).</param>
/// <param name="sound">Stores a sound of a part and gives its address.</param>
/// <param name="part">The slide.</param>
internal sealed partial class DeckTimingWriter(OdfLosses losses, Func<int, int, string> ids, Func<string, string, string?> sound, string part, Func<string, Rgba?> themeColor)
{
    private int _lost;

    private static string Seconds(double ms) => double.IsInfinity(ms) ? "indefinite" : (Math.Round(ms) / 1000).ToString("0.###", CultureInfo.InvariantCulture) + "s";

    private static double Milliseconds(string? s, double missing) => s == "indefinite" ? double.PositiveInfinity : double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : missing;

    // ───────────── the change of slides ─────────────

    /// <summary>Attributes of style:drawing-page-properties, a child of it (the sound), and the filter that tells the exact time.</summary>
    public (string Attributes, string Inside, string Filter) Transition(Transition? t)
    {
        if (t is null) return ("", "", "");
        var sb = new StringBuilder();
        var filter = "";
        var name = t.Element is { } e ? e[(e.IndexOf(':') + 1)..] : t.Kind == TransitionKind.Cut ? "" : t.Kind.ToString().ToLowerInvariant();
        if (name.Length > 0 && !(name == "cut" && !t.ThroughBlack))
        {
            var smil = t.Element is null || t.Element.StartsWith("p:", StringComparison.Ordinal) ? DeckFilters.Smil(name, t.Direction, t.Vertical, t.Spokes, t.ThroughBlack) : null;
            if (smil is null)
            {
                losses.Add(LossKind.Transitions);
                smil = ("fade", "crossfade", false);
            }
            var (type, subtype, reverse) = smil.Value;
            var how = $" smil:type=\"{type}\"{(subtype.Length == 0 ? "" : $" smil:subtype=\"{subtype}\"")}{(reverse ? " smil:direction=\"reverse\"" : "")}{(t.ThroughBlack ? " smil:fadeColor=\"#000000\"" : "")}";
            sb.Append($" presentation:transition-speed=\"{(t.Duration <= 500 ? "fast" : t.Duration < 1000 ? "medium" : "slow")}\"{how}");
            filter = $"<anim:transitionFilter smil:dur=\"{Seconds(t.Duration)}\"{how}/>";
        }
        if (t.After is { } after) sb.Append($" presentation:transition-type=\"automatic\" presentation:duration=\"PT{(after / 1000).ToString("0.###", CultureInfo.InvariantCulture)}S\"");
        var inside = t.SoundRelId is { } id && sound(part, id) is { } href ? $"<presentation:sound xlink:href=\"{XmlText.Attr(href)}\" xlink:type=\"simple\" xlink:show=\"new\" xlink:actuate=\"onRequest\"/>" : "";
        return (sb.ToString(), inside, filter);
    }

    // ───────────── animations ─────────────

    /// <param name="filter">What <see cref="Transition"/> gave.</param>
    /// <param name="page">The id of the slide.</param>
    public string Write(SlideTiming timing, string filter, string page)
    {
        var sb = new StringBuilder();
        if (filter.Length > 0) sb.Append($"<anim:par smil:begin=\"{page}.begin\">{filter}</anim:par>");
        foreach (var node in timing.Element?.Path("p:tnLst", "p:par", "p:cTn", "p:childTnLst")?.Children ?? [])
        {
            // films and sounds are kept with their frames
            if (node.Name is "p:audio" or "p:video") continue;
            if (node.Name == "p:seq" && node.Child("p:cTn") is { } tn) sb.Append(Sequence(node, tn));
            else _lost++;
        }
        if (_lost > 0) losses.Add(LossKind.Animations, _lost);
        return sb.Length == 0 ? "" : $"<anim:par presentation:node-type=\"timing-root\">{sb}</anim:par>";
    }

    private string Sequence(XElem seq, XElem tn)
    {
        var main = tn["nodeType"] == "mainSeq";
        var begin = "";
        if (!main)
        {
            if (seq.Descendants().FirstOrDefault(static d => d.Name == "p:cond" && d["evt"] == "onClick")?.Descendant("p:spTgt")?.Int("spid") is not { } trigger) return Lost();
            // a click on a film holds or plays it: programs do that by themselves
            if (tn.Descendants().Where(static d => d.Name == "p:cBhvr").Count() == 1 && tn.Descendant("p:cmd")?["cmd"] == "togglePause") return "";
            begin = $" smil:begin=\"{ids(trigger, -1)}.click\"";
        }
        var inside = string.Concat((tn.Child("p:childTnLst")?.Children ?? []).Select(c => Node(c, 0)));
        return inside.Length == 0 ? "" : $"<anim:seq presentation:node-type=\"{(main ? "main-sequence" : "interactive-sequence")}\"{begin}{(main ? " smil:dur=\"indefinite\"" : "")}>{inside}</anim:seq>";
    }

    private string Lost()
    {
        _lost++;
        return "";
    }

    private static readonly Dictionary<int, string> Entrances = Reverse(DeckTimingReader.Entrances), Emphases = Reverse(DeckTimingReader.Emphases);

    private static Dictionary<int, string> Reverse(Dictionary<string, int> d) => d.GroupBy(static p => p.Value).ToDictionary(static g => g.Key, static g => g.First().Key);

    private static string Preset(int preset, string kind) => kind switch
    {
        "emph" when Emphases.TryGetValue(preset, out var e) => "ooo-emphasis-" + e,
        "exit" when Entrances.TryGetValue(preset, out var x) => "ooo-exit-" + x switch
        {
            "appear" => "disappear", "fly-in" => "fly-out", "fly-in-slow" => "crawl-out", "dissolve-in" => "dissolve", "fade-in" => "fade-out", "peek-in" => "peek-out", "spiral-in" => "spiral-out", "expand" => "contract", "compress" => "collapse", "fade-in-and-zoom" => "fade-out-and-zoom", "ease-in" => "ease-out", _ => x,
        },
        "entr" when Entrances.TryGetValue(preset, out var i) => "ooo-entrance-" + i,
        _ => preset.ToString(CultureInfo.InvariantCulture),
    };

    private static string Subtype(int preset, int subtype) => preset switch
    {
        21 => subtype.ToString(CultureInfo.InvariantCulture),
        16 => subtype switch { 26 => "horizontal-in", 42 => "horizontal-out", 21 => "vertical-in", 37 => "vertical-out", _ => subtype.ToString(CultureInfo.InvariantCulture) },
        3 or 5 or 14 => subtype == 5 ? preset == 5 ? "downward" : "vertical" : preset == 5 ? "across" : "horizontal",
        18 => subtype switch { 12 => "left-to-bottom", 9 => "left-to-top", 6 => "right-to-bottom", _ => "right-to-top" },
        _ => subtype switch { 8 => "from-left", 1 => "from-top", 2 => "from-right", 4 => "from-bottom", 12 => "from-bottom-left", 6 => "from-bottom-right", 9 => "from-top-left", 3 => "from-top-right", 16 => "in", 32 => "out", _ => subtype.ToString(CultureInfo.InvariantCulture) },
    };

    /// <summary>One node with all below it.</summary>
    private string Node(XElem e, int depth)
    {
        if (depth > 60) return "";
        if (e.Name is not ("p:par" or "p:seq" or "p:excl")) return Behave(e);
        if (e.Child("p:cTn") is not { } tn) return "";
        var a = new StringBuilder();
        var iterate = tn.Child("p:iterate") is { } i && i["type"] is "lt" or "wd" ? i : null;
        if (tn["presetClass"] is { } kind)
        {
            var preset = tn.Int("presetID") ?? 0;
            a.Append($" presentation:node-type=\"{tn["nodeType"] switch { "withEffect" => "with-previous", "afterEffect" => "after-previous", _ => "on-click" }}\" presentation:preset-id=\"{Preset(preset, kind)}\"")
                .Append($" presentation:preset-class=\"{kind switch { "exit" => "exit", "emph" => "emphasis", "path" => "motion-path", "mediacall" => "media-call", "verb" => "ole-action", _ => "entrance" }}\"");
            if (tn.Int("presetSubtype") is > 0 and var subtype) a.Append($" presentation:preset-sub-type=\"{Subtype(preset, subtype)}\"");
            if (tn["grpId"] is { } group) a.Append($" presentation:group-id=\"{XmlText.Attr(group)}\"");
        }
        a.Append($" smil:begin=\"{Begin(tn)}\"").Append(Common(tn));
        var inside = new StringBuilder(string.Concat((tn.Child("p:childTnLst")?.Children ?? []).Select(c => Node(c, depth + 1))));
        foreach (var after in tn.Child("p:subTnLst")?.Children ?? [])
            if (after.Name == "p:audio" && after.Descendant("p:sndTgt")?["r:embed"] is { } id && sound(part, id) is { } href) inside.Append($"<anim:audio xlink:href=\"{XmlText.Attr(href)}\"/>");
            else _lost++;
        if (inside.Length == 0) return "";
        if (iterate is null) return $"<anim:par{a}>{inside}</anim:par>";
        // letters or words one after the other
        var length = tn.Descendants().Where(static d => d.Name == "p:cTn").Select(static d => Milliseconds(d["dur"], 0)).Where(double.IsFinite).DefaultIfEmpty(0).Max();
        var step = iterate.Child("p:tmAbs")?.Double("val") ?? length * (iterate.Child("p:tmPct")?.Double("val") ?? 0) / 100000;
        var target = tn.Descendant("p:spTgt") is { } t ? Target(t) : null;
        return $"<anim:iterate{a}{(target is null ? "" : $" smil:targetElement=\"{target}\"")} anim:iterate-type=\"{(iterate["type"] == "wd" ? "by-word" : "by-letter")}\" anim:iterate-interval=\"{Seconds(step)}\">{inside}</anim:iterate>";
    }

    private static string Begin(XElem tn)
    {
        var delay = Milliseconds(tn.Path("p:stCondLst", "p:cond")?["delay"], 0);
        // the step of a click: "next"
        return double.IsInfinity(delay) ? "next" : Seconds(delay);
    }

    private static string Common(XElem tn)
    {
        var sb = new StringBuilder();
        if (tn["dur"] is { } dur) sb.Append($" smil:dur=\"{Seconds(Milliseconds(dur, 0))}\"");
        if (tn["fill"] is "hold" or "freeze" or "remove" or "transition") sb.Append($" smil:fill=\"{tn["fill"]}\"");
        if (tn["repeatCount"] is { } count) sb.Append($" smil:repeatCount=\"{(count == "indefinite" ? count : OdfUnits.N(Milliseconds(count, 1000) / 1000))}\"");
        if (tn["repeatDur"] is { } limit) sb.Append($" smil:repeatDur=\"{Seconds(Milliseconds(limit, 0))}\"");
        foreach (var (name, attribute) in new[] { ("accel", "accelerate"), ("decel", "decelerate") })
            if (tn.Double(name) is > 0 and var share) sb.Append($" smil:{attribute}=\"{OdfUnits.N(share / 100000)}\"");
        if (tn.Bool("autoRev") == true) sb.Append(" smil:autoReverse=\"true\"");
        return sb.ToString();
    }

    private string Target(XElem sp) => ids(sp.Int("spid") ?? 0, sp.Path("p:txEl", "p:pRg")?.Int("st") ?? -1);

    [GeneratedRegex(@"#?ppt_([xywh])")]
    private static partial Regex Names();

    /// <summary>"1+#ppt_h/2" → "1+height/2".</summary>
    private static string Formula(string s) => Names().Replace(s, static m => m.Groups[1].Value switch { "w" => "width", "h" => "height", var n => n });

    private string? Color(XElem? holder) => holder is not { Children.Count: > 0 } ? null : holder.Children[0] is { Name: "p:clrVal", Children.Count: > 0 } v ? Color(v)
        : holder.Children[0] is { Name: "a:schemeClr" } scheme ? themeColor(scheme["val"] ?? "") is { } c ? OdfUnits.Color(ColorMath.Transform(c, scheme.Children)) : null
        : holder.Children[0]["val"] is { Length: 6 } hex && Rgba.Parse(hex) is { } rgb ? OdfUnits.Color(rgb) : null;

    private string Behave(XElem e)
    {
        if (e.Child("p:cBhvr") is not { } common || common.Child("p:cTn") is not { } tn || common.Path("p:tgtEl", "p:spTgt") is not { } sp) return Lost();
        // what only browsers do
        if (common["rctx"] == "IE") return "";
        var range = sp.Path("p:txEl", "p:pRg");
        var result = new StringBuilder();
        // several paragraphs at once: each for itself
        for (var p = range?.Int("st") ?? -1; p <= (range?.Int("end") ?? -1) && result.Length < 1_000_000; p++)
        {
            var target = $" smil:targetElement=\"{ids(sp.Int("spid") ?? 0, p)}\"{(sp.Child("p:bg") is not null ? " anim:sub-item=\"background\"" : "")}";
            if (One(e, common, tn, target) is not { } xml) return Lost();
            result.Append(xml);
        }
        return result.ToString();
    }

    private string? One(XElem e, XElem common, XElem tn, string target)
    {
        var name = common.Path("p:attrNameLst", "p:attrName")?.Text ?? "";
        var attribute = DeckTimingReader.AttributeOf(name);
        var begin = tn.Child("p:stCondLst") is null ? "" : $" smil:begin=\"{Begin(tn)}\"";
        var time = begin + Common(tn);
        var named = $"{target} smil:attributeName=\"{attribute}\"";
        var sum = common["additive"] == "sum" ? " smil:additive=\"sum\"" : "";
        switch (e.Name)
        {
            case "p:set" when attribute is not null:
                var to = e.Child("p:to");
                var value = Color(to) ?? to?.Children.FirstOrDefault()?["val"];
                if (value is null) return null;
                if (name == "stroke.on") value = value is "true" or "1" ? "solid" : "none";
                return $"<anim:set{time}{named} smil:to=\"{XmlText.Attr(value)}\"/>";
            case "p:animEffect" when DeckFilters.Smil(e["filter"] ?? "") is var (type, subtype, reverse):
                return $"<anim:transitionFilter{time}{target} smil:type=\"{type}\"{(subtype.Length == 0 ? "" : $" smil:subtype=\"{subtype}\"")}{(reverse ? " smil:direction=\"reverse\"" : "")}{(e["transition"] == "out" ? " smil:mode=\"out\"" : "")}/>";
            case "p:animRot" when e.Double("by") is { } turn: return $"<anim:animateTransform{time}{target} smil:by=\"{OdfUnits.N(turn / 60000)}\" svg:type=\"rotate\"/>";
            case "p:animScale":
                var sizes = string.Concat(new[] { "by", "from", "to" }.Select(n => e.Child("p:" + n) is { } s ? $" smil:{n}=\"{OdfUnits.N((s.Double("x") ?? 100000) / 100000)},{OdfUnits.N((s.Double("y") ?? 100000) / 100000)}\"" : ""));
                return $"<anim:animateTransform{time}{target}{sizes} svg:type=\"scale\"/>";
            case "p:animMotion": return $"<anim:animateMotion{time}{target} svg:path=\"{XmlText.Attr(e["path"] ?? "")}\" svg:origin=\"layout\"/>";
            case "p:animClr" when attribute is not null:
                // a change counted in hue and brightness has no plain colors
                if (e.Child("p:by")?.Children.FirstOrDefault()?.Name is "p:hsl" or "p:rgb") return null;
                var colors = string.Concat(new[] { "from", "to", "by" }.Select(n => Color(e.Child("p:" + n)) is { } c ? $" smil:{n}=\"{c}\"" : ""));
                return colors.Length == 0 ? null : $"<anim:animateColor{time}{named}{colors} anim:color-interpolation=\"{(e["clrSpc"] == "hsl" ? "hsl" : "rgb")}\" anim:color-interpolation-direction=\"{(e["dir"] == "ccw" ? "counter-clockwise" : "clockwise")}\"/>";
            case "p:anim" when attribute is not null:
                var points = e.Child("p:tavLst")?.ChildrenNamed("p:tav").ToList() ?? [];
                var values = "";
                if (points.Count > 0)
                {
                    var formula = points.Select(static p => p["fmla"]).FirstOrDefault(static f => f is { Length: > 0 });
                    values = $" smil:values=\"{XmlText.Attr(string.Join(';', points.Select(p => Color(p.Child("p:val")) ?? Formula(p.Child("p:val")?.Children.FirstOrDefault()?["val"] ?? "0"))))}\" smil:keyTimes=\"{string.Join(';', points.Select(static p => OdfUnits.N((p.Double("tm") ?? 0) / 100000)))}\"{(formula is null ? "" : $" anim:formula=\"{XmlText.Attr(Formula(formula))}\"")}";
                }
                var ends = string.Concat(new[] { "from", "to", "by" }.Select(n => e[n] is { } v ? $" smil:{n}=\"{XmlText.Attr(Formula(v))}\"" : ""));
                return values.Length + ends.Length == 0 ? null : $"<anim:animate{time}{named}{ends}{values}{(e["calcmode"] == "discrete" ? " smil:calcMode=\"discrete\"" : "")}{sum}/>";
            case "p:cmd":
                var order = e["cmd"] is { } cmd ? cmd.StartsWith("playFrom", StringComparison.Ordinal) ? "play" : cmd switch { "togglePause" => "toggle-pause", "stop" => "stop", _ => null } : null;
                return order is null ? null : $"<anim:command{begin}{target} anim:command=\"{order}\"/>";
            default: return null;
        }
    }
}
