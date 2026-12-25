using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Slides.Timing;

namespace BetterNotepad.OpenDocument.Slides;

/// <summary>How a slide comes in and what moves on it: smil: and anim: → p:transition and p:timing. Both trees are built alike, node by node.</summary>
/// <param name="find">The shape an id names, and its paragraph (−1 = the whole shape); null when it is not on the slide.</param>
/// <param name="hasText">Shapes with text have an entry in the build list.</param>
/// <param name="sound">Stores a sound and gives its relationship and name.</param>
internal sealed partial class DeckTimingReader(OdfStyles styles, OdfLosses losses, Func<string, (int Shape, int Paragraph)?> find, Func<int, bool> hasText, Func<string, (string Id, string Name)?> sound)
{
    private const int MaxNodes = 50_000;

    private int _id, _lost;
    private readonly HashSet<int> _played = [];
    private readonly SortedDictionary<(int Shape, int Group), bool> _builds = [];

    /// <summary>Seconds, milliseconds or minutes as milliseconds; infinity for "indefinite", null for anything else.</summary>
    internal static double? Milliseconds(string? s)
    {
        s = s?.Trim();
        if (string.IsNullOrEmpty(s)) return null;
        if (s is "indefinite" or "media") return double.PositiveInfinity;
        if (s[0] == 'P') return OdfUnits.Duration(s)?.TotalMilliseconds;
        var (unit, factor) = s.EndsWith("ms", StringComparison.Ordinal) ? (2, 1.0) : s.EndsWith("min", StringComparison.Ordinal) ? (3, 60000.0) : s.EndsWith('h') ? (1, 3600000.0) : s.EndsWith('s') ? (1, 1000.0) : (0, 1000.0);
        return OdfUnits.Number(s[..^unit]) * factor;
    }

    private static string Time(double ms) => double.IsInfinity(ms) ? "indefinite" : Math.Round(Math.Clamp(ms, 0, 1e9)).ToString(CultureInfo.InvariantCulture);

    // ───────────── transitions ─────────────

    public string Transition(OdfStyle? style, XElem page)
    {
        string? Prop(string name) => styles.Get(style, "style:drawing-page-properties", name, false);
        string? type = Prop("smil:type"), old = Prop("presentation:transition-style");
        var effect = type is not null ? DeckFilters.Transition(type, Prop("smil:subtype"), Prop("smil:direction") == "reverse", Prop("smil:fadeColor") is not null) : old is not null ? DeckFilters.OldTransition(old) : null;
        if (type is not (null or "none") && effect is null)
        {
            losses.Add(LossKind.Transitions);
            effect = "<p:fade/>";
        }
        var after = Prop("presentation:transition-type") is "automatic" or "semi-automatic" ? Milliseconds(Prop("presentation:duration")) : null;
        var speed = Prop("presentation:transition-speed") switch { "slow" => " spd=\"slow\"", "medium" => " spd=\"med\"", _ => "" };
        // the exact time stands beside the effect in the animations of the page
        var exact = page.Descendants().FirstOrDefault(static e => e.Name == "anim:transitionFilter" && e["smil:targetElement"] is null)?["smil:dur"] is { } dur && Milliseconds(dur) is > 0 and < 60000 and var ms ? ms : (double?)null;
        var noise = styles.GetChild(style, "style:drawing-page-properties", "presentation:sound", false) is { } s && s["xlink:href"] is { } href && sound(href) is { } link
            ? $"<p:sndAc><p:stSnd><p:snd r:embed=\"{link.Id}\" name=\"{XmlText.Attr(link.Name)}\"/></p:stSnd></p:sndAc>" : "";
        if (effect is null && noise.Length == 0 && after is null) return "";
        var times = after is { } a and < 1e9 ? $" advTm=\"{Time(a)}\"" : "";
        var inside = effect + noise;
        var plain = $"<p:transition{speed}{times}{(inside.Length == 0 ? "/>" : $">{inside}</p:transition>")}";
        if (exact is not { } e || effect is null || e == speed switch { "" => 500, " spd=\"med\"" => 750, _ => 1000 }) return plain;
        return $"<mc:AlternateContent xmlns:mc=\"{Namespaces.Mc}\"><mc:Choice xmlns:p14=\"{Namespaces.UriOf("p14")}\" Requires=\"p14\"><p:transition{speed} p14:dur=\"{Time(e)}\"{times}>{inside}</p:transition></mc:Choice><mc:Fallback>{plain}</mc:Fallback></mc:AlternateContent>";
    }

    // ───────────── animations ─────────────

    /// <param name="films">Films and sounds on the slide.</param>
    public string Read(XElem page, IReadOnlyList<(int Shape, bool Video, XElem Plugin)> films)
    {
        var sequences = new StringBuilder();
        foreach (var root in page.Children.Where(static c => c.Prefix == "anim"))
            foreach (var seq in root["presentation:node-type"] == "timing-root" ? root.Children : [root])
                if (seq.Name == "anim:seq" || seq["presentation:node-type"] is "main-sequence" or "interactive-sequence") sequences.Append(Sequence(seq));
                // a filter without a target is the change of the slide itself
                else if (seq.Descendants().Any(static d => d["smil:targetElement"] is not null)) _lost++;
        // effects of the first version of OpenDocument
        _lost += page.Children.Where(static c => c.Name == "presentation:animations").SelectMany(static a => a.Descendants()).Count(static d => d["draw:shape-id"] is not null);
        var beside = new StringBuilder();
        foreach (var (shape, video, plugin) in films)
        {
            var node = TimingWriter.MediaNode(shape, video);
            string? Param(string name) => plugin.ChildrenNamed("draw:param").FirstOrDefault(p => p["draw:name"] == name)?["draw:value"];
            if (Param("Mute") == "true") node = node.Replace("vol=\"80000\"", "vol=\"80000\" mute=\"1\"", StringComparison.Ordinal);
            if (Param("Loop") == "true") node = node.Replace("fill=\"hold\" display", "repeatCount=\"indefinite\" fill=\"hold\" display", StringComparison.Ordinal);
            // nothing starts it: a click on it does
            if (!_played.Contains(shape)) beside.Append(TimingWriter.PlayOnClick(shape));
            beside.Append(node);
        }
        if (_lost > 0) losses.Add(LossKind.Animations, _lost);
        if (sequences.Length + beside.Length == 0) return "";
        var builds = string.Concat(_builds.Select(static b => $"<p:bldP spid=\"{b.Key.Shape}\" grpId=\"{b.Key.Group}\"{(b.Value ? " build=\"p\"" : " animBg=\"1\"")}/>"));
        return TimingWriter.Renumbered($"<p:timing><p:tnLst><p:par><p:cTn id=\"{++_id}\" dur=\"indefinite\" restart=\"never\" nodeType=\"tmRoot\"><p:childTnLst>{sequences}{beside}</p:childTnLst></p:cTn></p:par></p:tnLst>{(builds.Length == 0 ? "" : $"<p:bldLst>{builds}</p:bldLst>")}</p:timing>");
    }

    private string Target(int shape, int paragraph = -1, string part = "") =>
        $"<p:tgtEl><p:spTgt spid=\"{shape}\"{(paragraph >= 0 ? $"><p:txEl><p:pRg st=\"{paragraph}\" end=\"{paragraph}\"/></p:txEl></p:spTgt>" : part.Length > 0 ? $">{part}</p:spTgt>" : "/>")}</p:tgtEl>";

    private string Sequence(XElem seq)
    {
        var main = seq["presentation:node-type"] != "interactive-sequence";
        var number = ++_id;
        var clicks = new StringBuilder();
        foreach (var click in seq.Children)
        {
            if (click.Name != "anim:par") continue;
            var groups = new StringBuilder();
            var automatic = false;
            var first = true;
            foreach (var group in click.Children)
            {
                if (group.Name != "anim:par") continue;
                var effects = new StringBuilder();
                foreach (var e in group.Children)
                {
                    if (first && e["presentation:node-type"] is "with-previous" or "after-previous") automatic = true;
                    if (Effect(e) is not { Length: > 0 } xml) continue;
                    effects.Append(xml);
                    first = false;
                }
                if (effects.Length > 0) groups.Append($"<p:par><p:cTn id=\"{++_id}\" fill=\"hold\"><p:stCondLst><p:cond delay=\"{Time(Milliseconds(group["smil:begin"]) ?? 0)}\"/></p:stCondLst><p:childTnLst>{effects}</p:childTnLst></p:cTn></p:par>");
            }
            if (groups.Length > 0) clicks.Append($"<p:par><p:cTn id=\"{++_id}\" fill=\"hold\"><p:stCondLst><p:cond delay=\"{(main ? "indefinite" : "0")}\"/>{(main && automatic ? $"<p:cond evt=\"onBegin\" delay=\"0\"><p:tn val=\"{number}\"/></p:cond>" : "")}</p:stCondLst><p:childTnLst>{groups}</p:childTnLst></p:cTn></p:par>");
        }
        if (clicks.Length == 0) return "";
        if (main) return $"<p:seq concurrent=\"1\" nextAc=\"seek\"><p:cTn id=\"{number}\" dur=\"indefinite\" nodeType=\"mainSeq\"><p:childTnLst>{clicks}</p:childTnLst></p:cTn>{TimingWriter.Ends}</p:seq>";
        // "id12.click"
        var begin = seq["smil:begin"] ?? seq.Children.FirstOrDefault()?["smil:begin"] ?? "";
        if (begin.LastIndexOf('.') is not (> 0 and var dot) || find(begin[..dot]) is not { } trigger)
        {
            _lost++;
            return "";
        }
        var on = $"<p:cond evt=\"onClick\" delay=\"0\">{Target(trigger.Shape)}</p:cond>";
        return $"<p:seq concurrent=\"1\" nextAc=\"seek\"><p:cTn id=\"{number}\" restart=\"whenNotActive\" fill=\"hold\" evtFilter=\"cancelBubble\" nodeType=\"interactiveSeq\"><p:stCondLst>{on}</p:stCondLst><p:endSync evt=\"end\" delay=\"0\"><p:rtn val=\"all\"/></p:endSync><p:childTnLst>{clicks}</p:childTnLst></p:cTn><p:nextCondLst>{on}</p:nextCondLst></p:seq>";
    }

    internal static readonly Dictionary<string, int> Entrances = new(StringComparer.Ordinal)
    {
        ["appear"] = 1, ["fly-in"] = 2, ["venetian-blinds"] = 3, ["box"] = 4, ["checkerboard"] = 5, ["circle"] = 6, ["fly-in-slow"] = 7, ["diamond"] = 8, ["dissolve-in"] = 9, ["fade-in"] = 10, ["flash-once"] = 11, ["peek-in"] = 12, ["plus"] = 13, ["random-bars"] = 14,
        ["spiral-in"] = 15, ["split"] = 16, ["stretchy"] = 17, ["diagonal-squares"] = 18, ["swivel"] = 19, ["wedge"] = 20, ["wheel"] = 21, ["wipe"] = 22, ["zoom"] = 23, ["random"] = 24, ["boomerang"] = 25, ["bounce"] = 26, ["colored-lettering"] = 27,
        ["movie-credits"] = 28, ["ease-in"] = 29, ["float"] = 30, ["turn-and-grow"] = 31, ["breaks"] = 34, ["pinwheel"] = 35, ["rise-up"] = 37, ["falling-in"] = 38, ["thread"] = 39, ["unfold"] = 40, ["whip"] = 41, ["ascend"] = 42, ["center-revolve"] = 43,
        ["fade-in-and-swivel"] = 45, ["descend"] = 47, ["sling"] = 48, ["spin-in"] = 49, ["compress"] = 50, ["magnify"] = 51, ["curve-up"] = 52, ["fade-in-and-zoom"] = 53, ["glide"] = 54, ["expand"] = 55, ["flip"] = 56, ["fold"] = 58,
    };

    internal static readonly Dictionary<string, int> Emphases = new(StringComparer.Ordinal)
    {
        ["fill-color"] = 1, ["font"] = 2, ["font-color"] = 3, ["font-size"] = 4, ["font-style"] = 5, ["grow-and-shrink"] = 6, ["line-color"] = 7, ["spin"] = 8, ["transparency"] = 9, ["bold-flash"] = 10, ["blast"] = 14, ["bold-reveal"] = 15, ["color-over-by-word"] = 16,
        ["reveal-underline"] = 18, ["color-blend"] = 19, ["color-over-by-letter"] = 20, ["complementary-color"] = 21, ["complementary-color-2"] = 22, ["contrasting-color"] = 23, ["darken"] = 24, ["desaturate"] = 25, ["flash-bulb"] = 26, ["flicker"] = 27,
        ["grow-with-color"] = 28, ["lighten"] = 30, ["style-emphasis"] = 31, ["teeter"] = 32, ["vertical-highlight"] = 33, ["wave"] = 34, ["blink"] = 35, ["shimmer"] = 36,
    };

    private static int Preset(string? id, string kind)
    {
        if (id is null) return 0;
        if (int.TryParse(id, NumberStyles.None, CultureInfo.InvariantCulture, out var n)) return n;
        // "ooo-entrance-fade-in"
        foreach (var (start, map) in new[] { ("ooo-entrance-", Entrances), ("ooo-exit-", Entrances), ("ooo-emphasis-", Emphases) })
        {
            if (!id.StartsWith(start, StringComparison.Ordinal)) continue;
            var name = id[start.Length..];
            // ways out have names of their own
            name = kind != "exit" ? name : name switch { "disappear" => "appear", "fly-out" => "fly-in", "crawl-out" => "fly-in-slow", "dissolve" => "dissolve-in", "fade-out" => "fade-in", "peek-out" => "peek-in", "spiral-out" => "spiral-in", "collapse" => "compress", "contract" => "expand", "fade-out-and-zoom" => "fade-in-and-zoom", "ease-out" => "ease-in", _ => name };
            return map.GetValueOrDefault(name);
        }
        return 0;
    }

    private static int Subtype(string? s) => s switch
    {
        null => 0, "from-left" => 8, "from-top" => 1, "from-right" => 2, "from-bottom" => 4, "from-bottom-left" => 12, "from-bottom-right" => 6, "from-top-left" => 9, "from-top-right" => 3, "horizontal" or "across" => 10, "vertical" or "downward" => 5, "in" => 16, "out" => 32,
        "horizontal-in" => 26, "horizontal-out" => 42, "vertical-in" => 21, "vertical-out" => 37, "left-to-bottom" => 12, "left-to-top" => 9, "right-to-bottom" => 6, "right-to-top" => 3, _ => int.TryParse(s, NumberStyles.None, CultureInfo.InvariantCulture, out var n) ? n : 0,
    };

    private string? Effect(XElem e)
    {
        if (e.Name is not ("anim:par" or "anim:iterate") || _id > MaxNodes) return null;
        var kind = e["presentation:preset-class"] switch { "exit" => "exit", "emphasis" => "emph", "motion-path" => "path", "media-call" => "mediacall", "ole-action" => "verb", _ => "entr" };
        var preset = Preset(e["presentation:preset-id"], kind);
        var group = e.Int("presentation:group-id") ?? 0;
        var id = ++_id;
        var inherited = e["smil:targetElement"];
        var inside = new StringBuilder();
        var after = new StringBuilder();
        var targets = new HashSet<(int Shape, int Paragraph)>();
        foreach (var b in e.Children)
        {
            if (b.Name == "anim:audio")
            {
                if (b["xlink:href"] is { } href && sound(href) is { } link)
                    after.Append($"<p:audio><p:cMediaNode><p:cTn id=\"{++_id}\" display=\"0\" masterRel=\"sameClick\"><p:stCondLst><p:cond evt=\"begin\" delay=\"0\"><p:tn val=\"{id}\"/></p:cond></p:stCondLst><p:endCondLst><p:cond evt=\"onStopAudio\" delay=\"0\"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:endCondLst></p:cTn><p:tgtEl><p:sndTgt r:embed=\"{link.Id}\" name=\"{XmlText.Attr(link.Name)}\"/></p:tgtEl></p:cMediaNode></p:audio>");
                continue;
            }
            // what becomes of the shape afterwards
            if (b["presentation:master-element"] is not null)
            {
                _lost++;
                continue;
            }
            inside.Append(Behave(b, inherited, preset, kind, targets));
        }
        if (inside.Length == 0)
        {
            _lost++;
            return null;
        }
        var role = e["presentation:node-type"] switch { "with-previous" => "withEffect", "after-previous" => "afterEffect", _ => "clickEffect" };
        var builds = targets.Where(t => t.Paragraph >= 0 || hasText(t.Shape)).ToList();
        foreach (var t in builds) _builds[(t.Shape, group)] = _builds.GetValueOrDefault((t.Shape, group)) || t.Paragraph >= 0;
        var iterate = "";
        if (e.Name == "anim:iterate" && e["anim:iterate-type"] is "by-letter" or "by-word")
            iterate = $"<p:iterate type=\"{(e["anim:iterate-type"] == "by-word" ? "wd" : "lt")}\"><p:tmAbs val=\"{Time(Milliseconds(e["anim:iterate-interval"]) ?? 0)}\"/></p:iterate>";
        return $"<p:par><p:cTn id=\"{id}\" presetID=\"{preset}\" presetClass=\"{kind}\" presetSubtype=\"{(preset == 21 && Subtype(e["presentation:preset-sub-type"]) == 0 ? 1 : Subtype(e["presentation:preset-sub-type"]))}\"{Common(e, "hold")}{(builds.Count > 0 ? $" grpId=\"{group}\"" : "")} nodeType=\"{role}\">{Begin(e)}{iterate}"
            + $"<p:childTnLst>{inside}</p:childTnLst>{(after.Length == 0 ? "" : $"<p:subTnLst>{after}</p:subTnLst>")}</p:cTn></p:par>";
    }

    private static string Begin(XElem e) => $"<p:stCondLst><p:cond delay=\"{Time(Milliseconds(e["smil:begin"]) is { } b && double.IsFinite(b) ? b : 0)}\"/></p:stCondLst>";

    private static string Common(XElem e, string? fill)
    {
        var sb = new StringBuilder();
        if (e["smil:repeatCount"] is { } count) sb.Append(count == "indefinite" ? " repeatCount=\"indefinite\"" : OdfUnits.Number(count) is > 0 and var n && n != 1 ? string.Create(CultureInfo.InvariantCulture, $" repeatCount=\"{Math.Round(n * 1000)}\"") : "");
        if (Milliseconds(e["smil:repeatDur"]) is { } limit) sb.Append($" repeatDur=\"{Time(limit)}\"");
        foreach (var (name, attribute) in new[] { ("accel", "smil:accelerate"), ("decel", "smil:decelerate") })
            if (OdfUnits.Number(e[attribute]) is > 0 and var share) sb.Append(CultureInfo.InvariantCulture, $" {name}=\"{Math.Round(Math.Min(share, 1) * 100000)}\"");
        if (e["smil:autoReverse"] == "true") sb.Append(" autoRev=\"1\"");
        var how = e["smil:fill"] switch { "remove" => "remove", "freeze" => "freeze", "hold" => "hold", "transition" => "transition", _ => fill };
        if (how is not null) sb.Append($" fill=\"{how}\"");
        return sb.ToString();
    }

    private static readonly Dictionary<string, string> Attributes = new(StringComparer.Ordinal)
    {
        ["x"] = "ppt_x", ["y"] = "ppt_y", ["width"] = "ppt_w", ["height"] = "ppt_h", ["rotate"] = "r", ["skewX"] = "xshear", ["opacity"] = "style.opacity", ["visibility"] = "style.visibility", ["color"] = "style.color", ["fill-color"] = "fillcolor", ["fill"] = "fill.type",
        ["stroke-color"] = "stroke.color", ["stroke"] = "stroke.on", ["dim"] = "ppt_c", ["font-weight"] = "style.fontWeight", ["font-style"] = "style.fontStyle", ["text-underline"] = "style.textDecorationUnderline", ["font-size"] = "style.fontSize", ["font-family"] = "style.fontFamily",
    };

    /// <summary>The names of PowerPoint in reverse, for writing.</summary>
    internal static string? AttributeOf(string office) => office switch { "ppt_r" or "style.rotation" => "rotate", _ => Attributes.FirstOrDefault(a => a.Value == office).Key };

    [GeneratedRegex(@"(?<![#\w.])(x|y|width|height)(?![\w(])")]
    private static partial Regex Names();

    /// <summary>"1+height/2" → "1+#ppt_h/2".</summary>
    private static string Formula(string s) => Names().Replace(s, static m => "#" + Attributes[m.Value]);

    private string Behave(XElem b, string? inherited, int preset, string kind, HashSet<(int, int)> targets)
    {
        if (++_id > MaxNodes) return "";
        if (b.Name is "anim:par" or "anim:seq")
        {
            // parts one after the other
            var id = _id;
            var inner = string.Concat(b.Children.Select(c => Behave(c, b["smil:targetElement"] ?? inherited, preset, kind, targets)));
            return inner.Length == 0 ? "" : $"<p:par><p:cTn id=\"{id}\"{Common(b, "hold")}>{Begin(b)}<p:childTnLst>{inner}</p:childTnLst></p:cTn></p:par>";
        }
        if ((b["smil:targetElement"] ?? inherited) is not { } name || find(name) is not { } at)
        {
            _lost++;
            return "";
        }
        targets.Add(at);
        var duration = Milliseconds(b["smil:dur"]);
        var tn = $"<p:cTn id=\"{_id}\"{(duration is { } d ? $" dur=\"{(d < 1 ? "1" : Time(d))}\"" : b.Name is "anim:set" or "anim:command" ? " dur=\"1\"" : " dur=\"500\"")}{Common(b, b.Name is "anim:set" or "anim:command" ? "hold" : null)}{(b["smil:begin"] is null ? "/>" : $">{Begin(b)}</p:cTn>")}";
        var part = b["anim:sub-item"] == "background" ? "<p:bg/>" : "";
        var target = Target(at.Shape, at.Paragraph, part);
        var attribute = Attributes.GetValueOrDefault(b["smil:attributeName"] ?? "", "");
        string Core(string attributes = "", string? own = null) => $"<p:cBhvr{attributes}{(b["smil:additive"] is "sum" ? " additive=\"sum\"" : "")}>{tn}{target}{((own ?? attribute).Length == 0 ? "" : $"<p:attrNameLst><p:attrName>{own ?? attribute}</p:attrName></p:attrNameLst>")}</p:cBhvr>";
        string Color(string element, string value) => OdfUnits.Hex(value) is { } hex ? $"<p:{element}><a:srgbClr val=\"{hex}\"/></p:{element}>" : "";
        switch (b.Name)
        {
            case "anim:set" when attribute.Length > 0 && b["smil:to"] is { } to:
                var value = OdfUnits.Hex(to) is { } plain && to.StartsWith('#') ? $"<p:clrVal><a:srgbClr val=\"{plain}\"/></p:clrVal>" : $"<p:strVal val=\"{XmlText.Attr(attribute == "stroke.on" ? to == "none" ? "false" : "true" : to)}\"/>";
                return $"<p:set>{Core()}<p:to>{value}</p:to></p:set>";
            case "anim:transitionFilter":
                var filter = DeckFilters.Effect(b["smil:type"], b["smil:subtype"], b["smil:direction"] == "reverse", preset);
                if (filter is null) break;
                return $"<p:animEffect transition=\"{(b["smil:mode"] == "out" || (b["smil:mode"] is null && kind == "exit") ? "out" : "in")}\" filter=\"{filter}\">{Core()}</p:animEffect>";
            case "anim:animate" when b["smil:attributeName"] == "rotate" && OdfUnits.Number(b["smil:by"]) is { } by && b["smil:values"] is null:
                return string.Create(CultureInfo.InvariantCulture, $"<p:animRot by=\"{Math.Round(by * 60000)}\">{Core()}</p:animRot>");
            case "anim:animateTransform" when b["svg:type"] is "rotate" or null && (OdfUnits.Number(b["smil:by"]) ?? OdfUnits.Number(b["smil:to"])) is { } turn:
                return string.Create(CultureInfo.InvariantCulture, $"<p:animRot by=\"{Math.Round(turn * 60000)}\">{Core(own: "r")}</p:animRot>");
            case "anim:animateTransform" when b["svg:type"] == "scale":
            {
                string Pair(string element) => b["smil:" + element]?.Split(',') is { } v && OdfUnits.Number(v[0]) is { } x ? string.Create(CultureInfo.InvariantCulture, $"<p:{element} x=\"{Math.Round(x * 100000)}\" y=\"{Math.Round((v.Length > 1 ? OdfUnits.Number(v[1]) ?? x : x) * 100000)}\"/>") : "";
                var sizes = Pair("by") + Pair("from") + Pair("to");
                if (sizes.Length == 0) break;
                return $"<p:animScale>{Core()}{sizes}</p:animScale>";
            }
            case "anim:animateMotion" when b["svg:path"] is { Length: > 0 } path:
                return $"<p:animMotion origin=\"layout\" path=\"{XmlText.Attr(path)}\" pathEditMode=\"relative\"><p:cBhvr>{tn}{target}<p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr></p:animMotion>";
            case "anim:animateColor" when attribute.Length > 0:
            {
                var hsl = b["anim:color-interpolation"] == "hsl";
                var colors = (b["smil:by"] is { } change && Color("by", change) is { Length: > 0 } c ? c : "") + (b["smil:from"] is { } f ? Color("from", f) : "") + (b["smil:to"] is { } t ? Color("to", t) : "");
                if (colors.Length == 0) break;
                return $"<p:animClr clrSpc=\"{(hsl ? "hsl" : "rgb")}\" dir=\"{(b["anim:color-interpolation-direction"] == "counter-clockwise" ? "ccw" : "cw")}\">{Core()}{colors}</p:animClr>";
            }
            case "anim:animate" when attribute.Length > 0:
            {
                var mode = b["smil:calcMode"] == "discrete" ? "discrete" : "lin";
                var points = new StringBuilder();
                if (b["smil:values"] is { } values)
                {
                    var list = values.Split(';');
                    var keys = (b["smil:keyTimes"] ?? "").Split(';').Select(OdfUnits.Number).ToList();
                    for (var i = 0; i < list.Length; i++)
                    {
                        var when = i < keys.Count && keys[i] is { } k ? k : list.Length == 1 ? 0 : i / (double)(list.Length - 1);
                        var formula = b["anim:formula"] is { } how && i == 0 ? $" fmla=\"{XmlText.Attr(Formula(how))}\"" : "";
                        points.Append(CultureInfo.InvariantCulture, $"<p:tav tm=\"{Math.Round(Math.Clamp(when, 0, 1) * 100000)}\"{formula}><p:val>{(OdfUnits.Number(list[i]) is { } number && formula.Length > 0 ? $"<p:fltVal val=\"{OdfUnits.N(number)}\"/>" : $"<p:strVal val=\"{XmlText.Attr(Formula(list[i].Trim()))}\"/>")}</p:val></p:tav>");
                    }
                }
                var ends = string.Concat(new[] { "by", "from", "to" }.Select(n => b["smil:" + n] is { } v ? $" {n}=\"{XmlText.Attr(Formula(v))}\"" : ""));
                if (points.Length + ends.Length == 0) break;
                return $"<p:anim calcmode=\"{mode}\" valueType=\"num\"{ends}>{Core(" additive=\"base\"")}{(points.Length == 0 ? "" : $"<p:tavLst>{points}</p:tavLst>")}</p:anim>";
            }
            case "anim:command":
            {
                var order = b["anim:command"] switch { "play" => "playFrom(0.0)", "toggle-pause" => "togglePause", "stop" => "stop", _ => null };
                if (order is null) break;
                _played.Add(at.Shape);
                return $"<p:cmd type=\"call\" cmd=\"{order}\">{Core(own: "")}</p:cmd>";
            }
        }
        _lost++;
        return "";
    }
}
