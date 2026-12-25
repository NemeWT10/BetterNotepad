using System.Collections.Immutable;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Timing;

/// <summary>
/// Builds p:timing from a list of effects the way PowerPoint nests it: clicks, in them groups that follow each other, in those the effects.
/// Effects nobody changed go in word for word; films, triggers and everything else beside the main sequence stay as they are.
/// </summary>
internal static class TimingWriter
{
    internal const string Ends = "<p:prevCondLst><p:cond evt=\"onPrev\" delay=\"0\"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt=\"onNext\" delay=\"0\"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>";

    private static readonly Regex Nodes = new("(<p:cTn [^>]*?\\bid=\")(\\d+)(?=\")|(<p:tn val=\")(\\d+)(?=\")", RegexOptions.CultureInvariant);

    public static string Wrap(string node) => "<p:par>" + node + "</p:par>";

    private static string Number(double d) => Math.Round(d).ToString(CultureInfo.InvariantCulture);

    // ───────────── one effect ─────────────

    /// <param name="group">Which entry of the build list it belongs to; null for what has none (pictures, lines, groups, tables).</param>
    public static AnimationEffect New(EffectGallery.Template template, EffectTarget target, EffectStart start, int? group, double delay = 0)
    {
        var at = $"<p:spTgt spid=\"{target.Shape.ToString(CultureInfo.InvariantCulture)}\"" + (target.IsText ? string.Create(CultureInfo.InvariantCulture, $"><p:txEl><p:pRg st=\"{target.FirstParagraph}\" end=\"{target.LastParagraph}\"/></p:txEl></p:spTgt>") : target.ShapeOnly ? "><p:bg/></p:spTgt>" : "/>");
        var made = Fragment.Parse(Wrap(template.Xml.Replace("@", at, StringComparison.Ordinal)));
        return SlideTiming.ReadEffect(Patched(made, (e, par) =>
        {
            var tn = par.Child("p:cTn")!;
            if (group is { } g) e.SetAttribute(tn, "grpId", g.ToString(CultureInfo.InvariantCulture));
            e.SetAttribute(tn, "nodeType", NodeType(start));
            if (delay > 0) e.SetAttribute(tn.Path("p:stCondLst", "p:cond")!, "delay", Number(delay));
        }))! with { TextOnly = template.ForText };
    }

    private static string Patched(Fragment of, Action<XmlEdit, XElem> change)
    {
        var e = new XmlEdit(of);
        change(e, of.Element);
        return e.Apply();
    }

    /// <summary>A film or sound that plays from its beginning.</summary>
    public static AnimationEffect Play(int shape, EffectStart start, double length) => SlideTiming.ReadEffect(Wrap(string.Create(CultureInfo.InvariantCulture,
        $"<p:cTn id=\"1\" presetID=\"1\" presetClass=\"mediacall\" presetSubtype=\"0\" fill=\"hold\" nodeType=\"{NodeType(start)}\"><p:stCondLst><p:cond delay=\"0\"/></p:stCondLst><p:childTnLst><p:cmd type=\"call\" cmd=\"playFrom(0.0)\"><p:cBhvr><p:cTn id=\"2\" dur=\"{Number(Math.Max(length, 1))}\" fill=\"hold\"/><p:tgtEl><p:spTgt spid=\"{shape}\"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn>")))!;

    /// <summary>The settings of a film or sound beside the sequences; a sound ends when another one starts.</summary>
    public static string MediaNode(int shape, bool video) => string.Create(CultureInfo.InvariantCulture,
        $"<p:{(video ? "video" : "audio")}><p:cMediaNode vol=\"80000\"><p:cTn id=\"1\" fill=\"hold\" display=\"0\"><p:stCondLst><p:cond delay=\"indefinite\"/></p:stCondLst>{(video ? "" : "<p:endCondLst><p:cond evt=\"onStopAudio\" delay=\"0\"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:endCondLst>")}</p:cTn><p:tgtEl><p:spTgt spid=\"{shape}\"/></p:tgtEl></p:cMediaNode></p:{(video ? "video" : "audio")}>");

    /// <summary>A click on the film or sound itself plays it, the next one holds it.</summary>
    public static string PlayOnClick(int shape)
    {
        var target = string.Create(CultureInfo.InvariantCulture, $"<p:tgtEl><p:spTgt spid=\"{shape}\"/></p:tgtEl>");
        var click = $"<p:cond evt=\"onClick\" delay=\"0\">{target}</p:cond>";
        const string now = "<p:stCondLst><p:cond delay=\"0\"/></p:stCondLst><p:childTnLst>";
        return $"<p:seq concurrent=\"1\" nextAc=\"seek\"><p:cTn id=\"1\" restart=\"whenNotActive\" fill=\"hold\" evtFilter=\"cancelBubble\" nodeType=\"interactiveSeq\"><p:stCondLst>{click}</p:stCondLst><p:endSync evt=\"end\" delay=\"0\"><p:rtn val=\"all\"/></p:endSync><p:childTnLst>"
            + $"<p:par><p:cTn id=\"2\" fill=\"hold\">{now}<p:par><p:cTn id=\"3\" fill=\"hold\">{now}<p:par><p:cTn id=\"4\" presetID=\"2\" presetClass=\"mediacall\" presetSubtype=\"0\" fill=\"hold\" nodeType=\"clickEffect\">{now}"
            + $"<p:cmd type=\"call\" cmd=\"togglePause\"><p:cBhvr><p:cTn id=\"5\" dur=\"1\" fill=\"hold\"/>{target}</p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:nextCondLst>{click}</p:nextCondLst></p:seq>";
    }

    /// <summary>Where something that starts with the slide goes: behind all that starts by itself, so that nothing waits for it.</summary>
    public static int AtOnce(IReadOnlyList<AnimationEffect> effects)
    {
        var at = 0;
        while (at < effects.Count && effects[at].Start != EffectStart.OnClick) at++;
        return at;
    }

    private static string NodeType(EffectStart start) => start switch { EffectStart.WithPrevious => "withEffect", EffectStart.AfterPrevious => "afterEffect", _ => "clickEffect" };

    public static AnimationEffect Change(AnimationEffect effect, EffectChange change)
    {
        if (change.Subtype is { } subtype && subtype != effect.Subtype && EffectGallery.Of(effect.Class, effect.Preset, subtype) is { } other && other.Subtype == subtype) effect = WithSubtype(effect, other);
        var was = effect.Duration;
        var source = Fragment.Parse(effect.Xml);
        var next = Patched(source, (e, par) =>
        {
            var tn = par.Child("p:cTn")!;
            if (change.Start is { } start) e.SetAttribute(tn, "nodeType", NodeType(start));
            if (change.Delay is { } delay)
                if (tn.Path("p:stCondLst", "p:cond") is { } cond) e.SetAttribute(cond, "delay", Number(Math.Max(delay, 0)));
                else e.InsertBefore(tn.Children[0], $"<p:stCondLst><p:cond delay=\"{Number(Math.Max(delay, 0))}\"/></p:stCondLst>");
            if (change.Repeat is { } repeat) e.SetAttribute(tn, "repeatCount", double.IsPositiveInfinity(repeat) ? "indefinite" : repeat <= 0 || repeat == 1 ? null : Number(repeat * 1000));
            if (change.Duration is { } duration && duration > 0 && was > 1 && double.IsFinite(was) && Math.Abs(duration - was) > 0.5)
            {
                if (tn.Double("dur") is not null) e.SetAttribute(tn, "dur", Number(duration));
                foreach (var inner in tn.Child("p:childTnLst")?.Descendants().Where(static d => d.Name == "p:cTn") ?? [])
                {
                    if (inner.Double("dur") is { } d && d > 1) e.SetAttribute(inner, "dur", Number(d * duration / was));
                    // what happens at the very end stays there: a shape that goes out is hidden one millisecond before
                    if (inner.Path("p:stCondLst", "p:cond") is { } cond && cond.Double("delay") is { } after && after > 0) e.SetAttribute(cond, "delay", Number(after == was - 1 ? duration - 1 : after * duration / was));
                }
            }
            if (change.Amount is { } amount) SetAmount(e, tn, amount);
            if (change.Color is { } color)
                foreach (var b in tn.Child("p:childTnLst")?.Descendants() ?? [])
                    if (b.Name == "p:animClr" && b.Child("p:to") is { Children: [var to, ..] }) e.Replace(to, SpecXml.Color(color));
        });
        return next == source.Xml ? effect : SlideTiming.ReadEffect(next)! with { TextOnly = effect.TextOnly };
    }

    /// <summary>Percent of a new size or of transparency, degrees of a turn.</summary>
    private static void SetAmount(XmlEdit e, XElem tn, double amount)
    {
        foreach (var b in tn.Child("p:childTnLst")?.Descendants() ?? [])
            if (b.Name == "p:animRot" && b["by"] is not null) e.SetAttribute(b, "by", Number(amount * 60000));
            else if (b.Name == "p:animScale")
                foreach (var size in b.Children.Where(static c => c.Name is "p:by" or "p:to"))
                {
                    e.SetAttribute(size, "x", Number(amount * 1000));
                    e.SetAttribute(size, "y", Number(amount * 1000));
                }
            else if (b.Name == "p:set" && b.Path("p:cBhvr", "p:attrNameLst", "p:attrName")?.Text == "style.opacity" && b.Path("p:to", "p:strVal") is { } value) e.SetAttribute(value, "val", (1 - Math.Clamp(amount, 0, 100) / 100).ToString("0.##", CultureInfo.InvariantCulture));
    }

    /// <summary>Another direction; times, repeats and what follows the effect stay.</summary>
    private static AnimationEffect WithSubtype(AnimationEffect old, EffectGallery.Template template)
    {
        var from = Fragment.Parse(old.Xml);
        var had = from.Element.Child("p:cTn")!;
        var made = New(template, old.Target, old.Start, had["grpId"] is null ? null : old.Group, old.Delay);
        if (old.Duration > 1) made = Change(made, new EffectChange { Duration = old.Duration });
        return SlideTiming.ReadEffect(Patched(Fragment.Parse(made.Xml), (e, par) =>
        {
            var tn = par.Child("p:cTn")!;
            foreach (var name in new[] { "repeatCount", "repeatDur", "autoRev", "accel", "decel", "fill" })
                if (had[name] != tn[name]) e.SetAttribute(tn, name, had[name]);
            var children = tn.Child("p:childTnLst")!;
            foreach (var name in new[] { "p:endCondLst", "p:endSync", "p:iterate" })
                if (had.Child(name) is { } x) e.InsertBefore(children, from.Slice(x));
            if (had.Child("p:subTnLst") is { } after) e.InsertAfter(children, from.Slice(after));
        }))! with { TextOnly = old.TextOnly };
    }

    // ───────────── the whole ─────────────

    /// <summary>p:timing with this main sequence; null when nothing is left of it.</summary>
    /// <param name="builds">New entries of the build list.</param>
    /// <param name="besides">A new node beside the sequences.</param>
    public static string? Write(Fragment page, SlideTiming now, IReadOnlyList<AnimationEffect> effects, IReadOnlyList<(int Shape, string Xml)> builds, string besides = "")
    {
        var timing = now.Element;
        var root = timing?.Path("p:tnLst", "p:par", "p:cTn");
        var beside = root?.Child("p:childTnLst")?.Children ?? [];
        var main = beside.FirstOrDefault(static n => n.Name == "p:seq" && n.Child("p:cTn")?["nodeType"] == "mainSeq");
        if (effects.Count == 0 && besides.Length == 0 && beside.All(n => ReferenceEquals(n, main))) return null;

        var sb = new StringBuilder("<p:timing><p:tnLst><p:par>");
        // new nodes get numbers no old one has; all are counted anew at the end
        var free = (timing?.Descendants() ?? []).Where(static d => d.Name == "p:cTn").Select(static d => d.Int("id") ?? 0).DefaultIfEmpty(0).Max() + 1;
        if (root is null) sb.Append(CultureInfo.InvariantCulture, $"<p:cTn id=\"{free++}\" dur=\"indefinite\" restart=\"never\" nodeType=\"tmRoot\"><p:childTnLst>");
        else sb.Append(page.Source, root.Start, root.Child("p:childTnLst")!.Children[0].Start - root.Start);
        if (effects.Count > 0)
        {
            var id = main?.Child("p:cTn")!.Int("id") ?? free++;
            if (main?.Path("p:cTn", "p:childTnLst") is { } list) sb.Append(page.Source, main.Start, list.Start - main.Start);
            else sb.Append(CultureInfo.InvariantCulture, $"<p:seq concurrent=\"1\" nextAc=\"seek\"><p:cTn id=\"{id}\" dur=\"indefinite\" nodeType=\"mainSeq\">");
            sb.Append("<p:childTnLst>");
            Sequence(sb, effects, id, ref free, KnownStarts(page, main));
            sb.Append("</p:childTnLst>");
            if (main?.Path("p:cTn", "p:childTnLst") is { } old) sb.Append(page.Source, old.End, main.End - old.End);
            else sb.Append("</p:cTn>").Append(Ends).Append("</p:seq>");
        }
        foreach (var n in beside)
            if (!ReferenceEquals(n, main)) sb.Append(page.Slice(n));
        sb.Append(besides).Append("</p:childTnLst></p:cTn></p:par></p:tnLst>");

        var used = effects.Concat(now.Triggered.SelectMany(static t => t.Effects)).Select(static e => (e.Target.Shape, e.Group)).ToHashSet();
        var kept = (timing?.Child("p:bldLst")?.Children ?? []).Where(b => b.Int("spid") is not { } shape || used.Contains((shape, b.Int("grpId") ?? 0))).Select(b => (Shape: b.Int("spid") ?? 0, Xml: page.Slice(b))).ToList();
        // in the order of the shapes, one shape's entries together
        foreach (var b in builds)
        {
            var after = kept.FindLastIndex(k => k.Shape <= b.Shape);
            kept.Insert(after + 1, b);
        }
        if (kept.Count > 0) sb.Append("<p:bldLst>").Append(string.Concat(kept.Select(static k => k.Xml))).Append("</p:bldLst>");
        if (timing?.Child("p:extLst") is { } more) sb.Append(page.Slice(more));
        return Renumbered(sb.Append("</p:timing>").ToString());
    }

    private static void Sequence(StringBuilder sb, IReadOnlyList<AnimationEffect> effects, int main, ref int free, Dictionary<string, string> known)
    {
        const string group = "\" fill=\"hold\"><p:stCondLst><p:cond delay=\"";
        double from = 0, end = 0;
        var before = "";
        for (var i = 0; i < effects.Count; i++)
        {
            var e = effects[i];
            if (i == 0 || e.Start == EffectStart.OnClick)
            {
                if (i > 0) sb.Append("</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>");
                sb.Append("<p:par><p:cTn id=\"").Append(free++).Append(group).Append("indefinite\"/>");
                // a first effect that does not wait for a click starts with the slide
                if (e.Start != EffectStart.OnClick) sb.Append("<p:cond evt=\"onBegin\" delay=\"0\"><p:tn val=\"").Append(main).Append("\"/></p:cond>");
                sb.Append("</p:stCondLst><p:childTnLst><p:par><p:cTn id=\"").Append(free++).Append(group).Append("0\"/></p:stCondLst><p:childTnLst>");
                from = end = 0;
                before = "";
            }
            else if (e.Start == EffectStart.AfterPrevious)
            {
                from = end;
                // how long letters one after the other take PowerPoint knows better: its number stays while nothing before has changed
                sb.Append("</p:childTnLst></p:cTn></p:par><p:par><p:cTn id=\"").Append(free++).Append(group).Append(known.GetValueOrDefault(before) ?? Number(from)).Append("\"/></p:stCondLst><p:childTnLst>");
            }
            sb.Append(e.Xml);
            before += e.Xml;
            end = Math.Max(end, from + e.Delay + e.Length);
        }
        sb.Append("</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>");
    }

    /// <summary>When groups of the present sequence begin, by all that comes before them in their click.</summary>
    private static Dictionary<string, string> KnownStarts(Fragment page, XElem? main)
    {
        var known = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var click in main?.Path("p:cTn", "p:childTnLst")?.Children ?? [])
        {
            var before = "";
            foreach (var group in click.Path("p:cTn", "p:childTnLst")?.Children ?? [])
            {
                if (before.Length > 0 && group.Path("p:cTn", "p:stCondLst", "p:cond")?["delay"] is { } delay) known.TryAdd(before, delay);
                foreach (var e in group.Path("p:cTn", "p:childTnLst")?.Children ?? []) before += page.Slice(e);
            }
        }
        return known;
    }

    /// <summary>Time nodes counted from 1 in the order they stand in, as PowerPoint has them; what refers to one follows. Nodes of new effects may have the same old number as others, so each effect is looked at for itself.</summary>
    internal static string Renumbered(string timing)
    {
        var next = 0;
        var map = new Dictionary<string, string>(StringComparer.Ordinal);
        return Nodes.Replace(timing, m =>
        {
            if (m.Groups[3].Success) return m.Groups[3].Value + map.GetValueOrDefault(m.Groups[4].Value, m.Groups[4].Value);
            var id = (++next).ToString(CultureInfo.InvariantCulture);
            // a node is only referred to from inside itself or after it: the last one with a number is meant
            map[m.Groups[2].Value] = id;
            return m.Groups[1].Value + id;
        });
    }
}
