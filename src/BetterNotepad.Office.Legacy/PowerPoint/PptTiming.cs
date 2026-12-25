using System.Buffers.Binary;
using System.Text;
using BetterNotepad.Office.Legacy.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.PowerPoint;

/// <summary>Animations of a slide: the tree of 2002 and later, node by node, or one made from the simple effects of before.</summary>
internal sealed class PptTiming(PptPage page)
{
    private const int TimeNode = 0xF127, Condition = 0xF128, Modifier = 0xF129, Behavior = 0xF12A, Animate = 0xF12B, Color = 0xF12C, Effect = 0xF12D, Motion = 0xF12E, Rotation = 0xF12F, Scale = 0xF130, Set = 0xF131,
        Command = 0xF132, BehaviorAtom = 0xF133, AnimateAtom = 0xF134, ColorAtom = 0xF135, EffectAtom = 0xF136, MotionAtom = 0xF137, RotationAtom = 0xF138, ScaleAtom = 0xF139, CommandAtom = 0xF13B, Visual = 0xF13C,
        Properties = 0xF13D, Names = 0xF13E, Values = 0xF13F, Iterate = 0xF140, Sequence = 0xF141, Variant = 0xF142, Value = 0xF143, Conditions = 0xF125, Node = 0xF144, SubNode = 0xF145,
        ParaBuild = 11016, BuildAtom = 11011, ParaBuildAtom = 11017;

    private const int MaxNodes = 50_000;

    private int _id;

    public string Write(EscherRecord slide)
    {
        var added = slide.Added("___PPT10");
        if (added.Find(static r => r.Type == Node) is not { } root) return Simple(slide);
        var tree = Branch(root);
        if (tree.Length == 0) return "";
        return $"<p:timing><p:tnLst>{tree}</p:tnLst>{Builds(added.Find(static r => r.Type == Ppt.BuildList))}</p:timing>";
    }

    // ───────────── the tree ─────────────

    private string Branch(EscherRecord node)
    {
        if (node.Child(TimeNode) is not { } atom || ++_id > MaxNodes) return "";
        int kind = atom.Int(8), flags = atom.Int(28);
        var properties = node.Child(Properties);
        var a = new StringBuilder($" id=\"{_id.S()}\"");
        int? Number(int id) => properties?.All(Variant).FirstOrDefault(v => v.Instance == id) is { } v && v.Byte(0) == 1 ? v.Int(1) : null;
        var kindOf = Number(11) switch { 1 => "entr", 2 => "exit", 3 => "emph", 4 => "path", 5 => "verb", 6 => "mediacall", _ => null };
        if (kindOf is not null) a.Append($" presetID=\"{(Number(9) ?? 0).S()}\" presetClass=\"{kindOf}\" presetSubtype=\"{(Number(10) ?? 0).S()}\"");
        if ((flags & 0x10) != 0) a.Append(atom.Int(24) is < 0 ? " dur=\"indefinite\"" : $" dur=\"{atom.Int(24).S()}\"");
        foreach (var m in node.All(Modifier))
        {
            var v = m.Float(4);
            a.Append(m.Int(0) switch
            {
                0 => $" repeatCount=\"{(v is <= 0 or > 1e6f or float.NaN ? "indefinite" : ((long)(v * 1000)).S())}\"", 1 => $" repeatDur=\"{(v is <= 0 or > 1e9f or float.NaN ? "indefinite" : ((long)v).S())}\"", 2 => $" spd=\"{Percent(v)}\"",
                3 => $" accel=\"{Percent(v)}\"", 4 => $" decel=\"{Percent(v)}\"", 5 when v != 0 => " autoRev=\"1\"", _ => "",
            });
        }
        if ((flags & 2) != 0) a.Append(atom.Int(4) switch { 1 => " restart=\"always\"", 2 => " restart=\"whenNotActive\"", 3 => " restart=\"never\"", _ => "" });
        if ((flags & 1) != 0) a.Append(atom.Int(12) switch { 1 => " fill=\"remove\"", 2 => " fill=\"freeze\"", 3 => " fill=\"hold\"", 4 => " fill=\"transition\"", _ => "" });
        if (properties?.All(Variant).FirstOrDefault(static v => v.Instance == 17) is { } filter && filter.Byte(0) == 3) a.Append($" evtFilter=\"{XmlText.Attr(Letters(filter))}\"");
        if (Number(13) is not null and not 0) a.Append(" afterEffect=\"1\"");
        if (Number(19) is { } group && kindOf is not null) a.Append($" grpId=\"{group.S()}\"");
        var role = Number(20) switch { 1 => "clickEffect", 2 => "withEffect", 3 => "afterEffect", 4 => "mainSeq", 5 => "interactiveSeq", 6 => "clickPar", 7 => "withGroup", 8 => "afterGroup", 9 => "tmRoot", _ => null };
        if (role is not null) a.Append($" nodeType=\"{role}\"");

        var inside = new StringBuilder();
        foreach (var (instance, name) in new[] { (1, "stCondLst"), (2, "endCondLst") })
            if (string.Concat(node.All(Conditions).Where(c => c.Instance == instance).Select(static c => c).Select(c => When(c, "cond"))) is { Length: > 0 } list) inside.Append($"<p:{name}>{list}</p:{name}>");
        if (node.All(Conditions).FirstOrDefault(static c => c.Instance == 5) is { } sync) inside.Append(When(sync, "endSync"));
        if (node.Child(Iterate) is { } each)
        {
            var (type, back) = (each.Int(4) switch { 1 => "wd", 2 => "lt", _ => "el" }, each.Int(8) == 0 && (each.Int(16) & 1) != 0 ? " backwards=\"1\"" : "");
            inside.Append($"<p:iterate type=\"{type}\"{back}>{(each.Int(12) == 1 ? $"<p:tmPct val=\"{((long)Math.Clamp(each.Float(0) * 1000, 0, 1e9)).S()}\"/>" : $"<p:tmAbs val=\"{((long)Math.Clamp(each.Float(0), 0, 1e9)).S()}\"/>")}</p:iterate>");
        }
        var children = string.Concat(node.All(Node).Select(Branch));
        var under = string.Concat(node.All(SubNode).Select(Branch));
        if (children.Length > 0) inside.Append($"<p:childTnLst>{children}</p:childTnLst>");
        if (under.Length > 0) inside.Append($"<p:subTnLst>{under}</p:subTnLst>");
        var time = $"<p:cTn{a}{(inside.Length == 0 ? "/>" : $">{inside}</p:cTn>")}";
        switch (kind)
        {
            case 0: return children.Length == 0 ? "" : $"<p:par>{time}</p:par>";
            case 1:
                if (children.Length == 0) return "";
                var order = node.Child(Sequence);
                string Turn(int instance, string name) => string.Concat(node.All(Conditions).Where(c => c.Instance == instance).Select(c => When(c, "cond"))) is { Length: > 0 } list ? $"<p:{name}>{list}</p:{name}>" : "";
                return $"<p:seq{(order is not null && order.Int(0) != 0 ? " concurrent=\"1\"" : "")}{(order is not null && order.Int(4) != 0 ? " nextAc=\"seek\"" : "")}>{time}{Turn(4, "prevCondLst")}{Turn(3, "nextCondLst")}</p:seq>";
            case 4 when node.Child(Visual) is { } target && Target(target) is { } media:
                var film = page.Deck.Media.IsFilm(ShapeOf(target));
                return $"<p:{(film ? "video" : "audio")}><p:cMediaNode>{time}{media}</p:cMediaNode></p:{(film ? "video" : "audio")}>";
            case 3: return Behave(node, time);
            default: return "";
        }
    }

    private static string Percent(float v) => ((long)(float.IsFinite(v) ? Math.Clamp(v, 0, 1000) * 100000 : 0)).S();

    private static string Letters(EscherRecord variant) => variant.Data.Length < 3 ? "" : Encoding.Unicode.GetString(variant.Data.Span[1..(1 + (variant.Data.Length - 1) / 2 * 2)]).Split('\0')[0];

    private string When(EscherRecord list, string element)
    {
        if (list.Child(Condition) is not { } c) return "";
        var on = c.Int(4) switch { 1 => "onBegin", 2 => "onEnd", 3 => "begin", 4 => "end", 5 => "onClick", 6 => "onDblClick", 7 => "onMouseOver", 8 => "onMouseOut", 9 => "onNext", 10 => "onPrev", 11 => "onStopAudio", _ => null };
        var target = c.Int(0) switch
        {
            1 => list.Child(Visual) is { } v ? Target(v) : null,
            2 => c.Int(8) is > 0 and var other ? $"<p:tn val=\"{other.S()}\"/>" : "",
            3 => $"<p:rtn val=\"{(c.Int(8) switch { 0 => "first", 1 => "last", _ => "all" })}\"/>",
            _ => "",
        };
        if (target is null) return "";
        return $"<p:{element}{(on is null ? "" : $" evt=\"{on}\"")} delay=\"{(c.Int(12) < 0 ? "indefinite" : c.Int(12).S())}\"{(target.Length == 0 ? "/>" : $">{target}</p:{element}>")}";
    }

    private static int ShapeOf(EscherRecord visual) => visual.Child(Ppt.VisualShape)?.Int(8) ?? 0;

    /// <summary>What an effect belongs to; null when it is not on the slide.</summary>
    private string? Target(EscherRecord visual)
    {
        if (visual.Child(Ppt.VisualShape) is not { } v) return visual.Child(Ppt.VisualPage) is null ? null : "<p:tgtEl><p:sldTgt/></p:tgtEl>";
        if (v.Int(4) != 1 || !page.Shapes.TryGetValue(v.Int(8), out var shape)) return null;
        var part = "";
        if (v.Int(0) == 2 && shape.Text is { } text)
        {
            // letters from … to: whole paragraphs, as effects have them
            int first = text.ParagraphOf(v.Int(12)), last = Math.Max(first, text.ParagraphOf(Math.Max(v.Int(12), v.Int(16) - 1)));
            part = $"<p:txEl><p:pRg st=\"{first.S()}\" end=\"{last.S()}\"/></p:txEl>";
        }
        else if (v.Int(0) == 6) part = "<p:bg/>";
        return $"<p:tgtEl><p:spTgt spid=\"{shape.Id.S()}\"{(part.Length == 0 ? "/>" : $">{part}</p:spTgt>")}</p:tgtEl>";
    }

    private string Behave(EscherRecord node, string time)
    {
        if (node.Children.Find(static c => c.Type is >= Animate and <= Command) is not { } b || b.Child(Behavior) is not { } common) return "";
        if (common.Child(Visual) is not { } visual || Target(visual) is not { } target) return "";
        var atom = common.Child(BehaviorAtom);
        var attributes = new StringBuilder();
        if (atom is not null && (atom.Int(0) & 1) != 0) attributes.Append(atom.Int(4) switch { 0 => " additive=\"base\"", 1 => " additive=\"sum\"", 2 => " additive=\"repl\"", 3 => " additive=\"mult\"", 4 => " additive=\"none\"", _ => "" });
        EscherRecord? More(int id) => common.Child(Properties)?.All(Variant).FirstOrDefault(v => v.Instance == id);
        if (More(1) is { } context && Letters(context) is { Length: > 0 and < 100 } rctx) attributes.Append($" rctx=\"{XmlText.Attr(rctx)}\"");
        var names = string.Concat((common.Child(Names)?.All(Variant) ?? []).Select(static v => $"<p:attrName>{XmlText.Content(Letters(v))}</p:attrName>"));
        var core = $"<p:cBhvr{attributes}>{time}{target}{(names.Length == 0 ? "" : $"<p:attrNameLst>{names}</p:attrNameLst>")}</p:cBhvr>";
        EscherRecord? Said(int instance) => b.Children.Find(c => c.Type == Variant && c.Instance == instance);
        switch (b.Type)
        {
            case Set: return Said(1) is { } to ? $"<p:set>{core}<p:to>{Val(to)}</p:to></p:set>" : "";
            case Effect:
                var e = b.Child(EffectAtom);
                var way = e is not null && (e.Int(0) & 1) != 0 ? $" transition=\"{(e.Int(4) == 1 ? "out" : "in")}\"" : "";
                return $"<p:animEffect{way}{(Said(1) is { } f ? $" filter=\"{XmlText.Attr(Letters(f))}\"" : "")}{(Said(2) is { } l ? $" prLst=\"{XmlText.Attr(Letters(l))}\"" : "")}>{core}</p:animEffect>";
            case Animate:
                var m = b.Child(AnimateAtom);
                var mode = m?.Int(0) switch { 0 => "discrete", 2 => "fmla", _ => "lin" };
                var type = m is not null && (m.Int(4) & 0x20) != 0 ? m.Int(8) switch { 0 => " valueType=\"str\"", 1 => " valueType=\"num\"", 2 => " valueType=\"clr\"", _ => "" } : "";
                var ends = string.Concat(new[] { (1, "by"), (2, "from"), (3, "to") }.Select(p => Said(p.Item1) is { } v ? $" {p.Item2}=\"{XmlText.Attr(Plain(v))}\"" : ""));
                return $"<p:anim calcmode=\"{mode}\"{type}{ends}>{core}{Points(b.Child(Values))}</p:anim>";
            case Color when b.Child(ColorAtom) is { } c:
                string Of(int bit, int at, string name) => (c.Int(0) & bit) == 0 ? "" : name == "by" ? c.Int(at) == 1 ? $"<p:by><p:hsl h=\"{Turned(c.Int(at + 4))}\" s=\"{Share(c.Int(at + 8))}\" l=\"{Share(c.Int(at + 12))}\"/></p:by>"
                    : $"<p:by><p:rgb r=\"{Share(c.Int(at + 4))}\" g=\"{Share(c.Int(at + 8))}\" b=\"{Share(c.Int(at + 12))}\"/></p:by>" : $"<p:{name}>{ColorAt(c, at)}</p:{name}>";
                var hsl = More(3) is { } space ? space.Int(1) == 1 : (c.Int(0) & 8) != 0;
                return $"<p:animClr clrSpc=\"{(hsl ? "hsl" : "rgb")}\" dir=\"{(More(4)?.Int(1) == 1 ? "ccw" : "cw")}\">{core}{Of(1, 4, "by")}{Of(2, 20, "from")}{Of(4, 36, "to")}</p:animClr>";
            case Motion when Said(1) is { } path:
                var types = Letters(path);
                return $"<p:animMotion origin=\"layout\" path=\"{XmlText.Attr(types)}\" pathEditMode=\"relative\">{core}</p:animMotion>";
            case Rotation when b.Child(RotationAtom) is { } r:
                static string Angle(float v) => ((long)(float.IsFinite(v) ? Math.Clamp(v, -100000, 100000) * 60000 : 0)).S();
                return $"<p:animRot{((r.Int(0) & 1) != 0 ? $" by=\"{Angle(r.Float(4))}\"" : "")}{((r.Int(0) & 2) != 0 ? $" from=\"{Angle(r.Float(8))}\"" : "")}{((r.Int(0) & 4) != 0 ? $" to=\"{Angle(r.Float(12))}\"" : "")}>{core}</p:animRot>";
            case Scale when b.Child(ScaleAtom) is { } s:
                string Pair(int bit, int at, string name) => (s.Int(0) & bit) == 0 ? "" : $"<p:{name} x=\"{Thousandths(s.Float(at))}\" y=\"{Thousandths(s.Float(at + 4))}\"/>";
                return $"<p:animScale{((s.Int(0) & 8) != 0 && s.Byte(28) != 0 ? " zoomContents=\"1\"" : "")}>{core}{Pair(1, 4, "by")}{Pair(2, 12, "from")}{Pair(4, 20, "to")}</p:animScale>";
            case Command when Said(1) is { } order:
                return $"<p:cmd type=\"{(b.Child(CommandAtom)?.Int(4) switch { 0 => "evt", 2 => "verb", _ => "call" })}\" cmd=\"{XmlText.Attr(Letters(order))}\">{core}</p:cmd>";
            default: return "";
        }
    }

    private static string Thousandths(float v) => ((long)(float.IsFinite(v) ? Math.Clamp(v, -1e6f, 1e6f) * 1000 : 0)).S();

    private static string Share(int of255) => ((long)Math.Round(Math.Clamp(of255, -255, 255) * 100000 / 255.0)).S();

    private static string Turned(int of255) => ((long)Math.Round(Math.Clamp(of255, -255, 255) * 21600000 / 255.0)).S();

    private string ColorAt(EscherRecord c, int at) => c.Int(at) == 2 && c.Int(at + 4) is >= 0 and < 8 and var number ? page.Scheme(number)
        : PptPage.Rgb((uint)((c.Int(at + 4) & 0xFF) << 16 | (c.Int(at + 8) & 0xFF) << 8 | (c.Int(at + 12) & 0xFF)), "");

    private static string Val(EscherRecord v) => v.Byte(0) switch
    {
        0 => $"<p:boolVal val=\"{(v.Byte(1) != 0 ? 1 : 0)}\"/>", 1 => $"<p:intVal val=\"{v.Int(1).S()}\"/>", 2 => $"<p:fltVal val=\"{Plain(v)}\"/>", _ => $"<p:strVal val=\"{XmlText.Attr(Letters(v))}\"/>",
    };

    private static string Plain(EscherRecord v) => v.Byte(0) switch { 0 => v.Byte(1) != 0 ? "true" : "false", 1 => v.Int(1).S(), 2 => v.Float(1) is var f && float.IsFinite(f) ? ((double)f).S() : "0", _ => Letters(v) };

    private static string Points(EscherRecord? values)
    {
        if (values is null) return "";
        var sb = new StringBuilder();
        for (var i = 0; i < values.Children.Count; i++)
        {
            if (values.Children[i].Type != Value) continue;
            EscherRecord? value = null, formula = null;
            for (var k = i + 1; k < values.Children.Count && values.Children[k].Type == Variant; k++)
            {
                if (values.Children[k].Instance == 0) value = values.Children[k];
                else formula = values.Children[k];
            }
            var how = formula is not null && Letters(formula) is { Length: > 0 } text ? $" fmla=\"{XmlText.Attr(text)}\"" : "";
            var at = values.Children[i].Int(0);
            sb.Append($"<p:tav tm=\"{(at < 0 ? "indefinite" : (Math.Min(at, 1000) * 100).S())}\"{how}>{(value is null ? "" : $"<p:val>{Val(value)}</p:val>")}</p:tav>");
        }
        return sb.Length == 0 ? "" : $"<p:tavLst>{sb}</p:tavLst>";
    }

    /// <summary>Which texts come paragraph by paragraph.</summary>
    private string Builds(EscherRecord? list)
    {
        var sb = new StringBuilder();
        foreach (var b in list?.All(ParaBuild) ?? [])
        {
            if (b.Child(BuildAtom) is not { } atom || b.Child(ParaBuildAtom) is not { } how || !page.Shapes.TryGetValue(atom.Int(8), out var shape)) continue;
            var build = how.Int(0) switch { 0 => " build=\"allAtOnce\"", 1 => " build=\"p\"", 2 => " build=\"cust\"", _ => "" };
            if (how.Int(0) == 1 && how.Int(4) is > 1 and <= 5 and var level) build += $" bldLvl=\"{level.S()}\"";
            sb.Append($"<p:bldP spid=\"{shape.Id.S()}\" grpId=\"{atom.Int(4).S()}\"{build}{(how.Byte(8) != 0 ? " animBg=\"1\"" : "")}{(how.Byte(9) != 0 ? " rev=\"1\"" : "")}/>");
        }
        return sb.Length == 0 ? "" : $"<p:bldLst>{sb}</p:bldLst>";
    }

    // ───────────── effects from before 2002 ─────────────

    /// <summary>The order of the effects, one a shape; text may come paragraph by paragraph.</summary>
    private string Simple(EscherRecord slide)
    {
        var found = new List<(int Order, int Shape, EscherRecord Atom)>();
        Find(slide.Child(Ppt.Drawing), 0);
        if (found.Count == 0) return "";
        var steps = new StringBuilder();
        var builds = new StringBuilder();
        _id = 2;
        foreach (var (_, number, atom) in found.OrderBy(static f => f.Order))
        {
            if (!page.Shapes.TryGetValue(number, out var shape)) continue;
            var automatic = (atom.Int(4) & 4) != 0;
            var delay = automatic ? Math.Clamp(atom.Int(12), 0, 86_400_000) : 0;
            int level = atom.Byte(20) - 1;
            if (level >= 1 && shape.Text is { IsEmpty: false } text)
            {
                var levels = text.ParagraphLevels();
                for (var p = 0; p < Math.Min(levels.Count, 1000);)
                {
                    var last = p;
                    // paragraphs of deeper levels come with the one above them
                    while (last + 1 < levels.Count && levels[last + 1] >= level) last++;
                    steps.Append(Step(automatic, delay, Enumerable.Range(p, last - p + 1).Select(i => (shape.Id, $"<p:txEl><p:pRg st=\"{i.S()}\" end=\"{i.S()}\"/></p:txEl>")), atom));
                    p = last + 1;
                }
                builds.Append($"<p:bldP spid=\"{shape.Id.S()}\" grpId=\"0\" build=\"p\"{(level > 1 ? $" bldLvl=\"{Math.Min(level, 5).S()}\"" : "")}{((atom.Int(4) & 0x4000) != 0 ? " animBg=\"1\"" : "")}/>");
            }
            else
            {
                steps.Append(Step(automatic, delay, [(shape.Id, "")], atom));
                if (shape.Text is { IsEmpty: false }) builds.Append($"<p:bldP spid=\"{shape.Id.S()}\" grpId=\"0\"{((atom.Int(4) & 0x4000) != 0 ? " animBg=\"1\"" : "")}/>");
            }
        }
        if (steps.Length == 0) return "";
        return "<p:timing><p:tnLst><p:par><p:cTn id=\"1\" dur=\"indefinite\" restart=\"never\" nodeType=\"tmRoot\"><p:childTnLst><p:seq concurrent=\"1\" nextAc=\"seek\"><p:cTn id=\"2\" dur=\"indefinite\" nodeType=\"mainSeq\">"
            + $"<p:childTnLst>{steps}</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt=\"onPrev\" delay=\"0\"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt=\"onNext\" delay=\"0\"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>"
            + $"</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>{(builds.Length == 0 ? "" : $"<p:bldLst>{builds}</p:bldLst>")}</p:timing>";

        void Find(EscherRecord? r, int depth)
        {
            if (r is null || depth > 40) return;
            foreach (var c in r.Children)
            {
                if (c.Type is EscherRecord.Drawing or EscherRecord.Group) Find(c, depth + 1);
                else if (c.Type == EscherRecord.Shape && c.Child(EscherRecord.ClientData)?.Child(Ppt.Animation)?.Child(Ppt.AnimationAtom) is { } atom && atom.Data.Length >= 26 && c.Child(EscherRecord.ShapeInfo) is { } info)
                {
                    // sounds and films also carry one, to say how they start; an effect they have only when it says how
                    if (atom.Byte(20) == 0 || atom.Byte(20) == 0xFE) continue;
                    found.Add((atom.I16(16), info.Int(0), atom));
                }
            }
        }
    }

    private string Step(bool automatic, int delay, IEnumerable<(int Id, string Part)> targets, EscherRecord atom)
    {
        var sb = new StringBuilder($"<p:par><p:cTn id=\"{(++_id).S()}\" fill=\"hold\"><p:stCondLst><p:cond delay=\"indefinite\"/>{(automatic ? "<p:cond evt=\"onBegin\" delay=\"0\"><p:tn val=\"2\"/></p:cond>" : "")}</p:stCondLst><p:childTnLst>"
            + $"<p:par><p:cTn id=\"{(++_id).S()}\" fill=\"hold\"><p:stCondLst><p:cond delay=\"0\"/></p:stCondLst><p:childTnLst>");
        var first = true;
        foreach (var (id, part) in targets)
        {
            sb.Append(One(id, part, atom, first ? automatic ? "afterEffect" : "clickEffect" : "withEffect", delay));
            first = false;
        }
        return sb.Append("</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>").ToString();
    }

    private string One(int id, string part, EscherRecord atom, string start, int delay)
    {
        int effect = atom.Byte(21), direction = atom.Byte(22);
        var target = $"<p:tgtEl><p:spTgt spid=\"{id.S()}\"{(part.Length == 0 ? "/>" : $">{part}</p:spTgt>")}</p:tgtEl>";
        var side = direction switch { 0 => "left", 1 => "up", 2 => "right", _ => "down" };
        var sides = direction switch { 0 => 8, 1 => 1, 2 => 2, _ => 4 };
        var (preset, subtype, filter) = effect switch
        {
            2 => direction == 0 ? (3, 5, "blinds(vertical)") : (3, 10, "blinds(horizontal)"), 3 => direction == 1 ? (5, 5, "checkerboard(down)") : (5, 10, "checkerboard(across)"), 5 => (9, 0, "dissolve"),
            6 or 23 => (10, 0, "fade"), 8 => direction == 1 ? (14, 5, "randombar(vertical)") : (14, 10, "randombar(horizontal)"),
            9 => direction switch { 4 => (18, 9, "strips(upLeft)"), 5 => (18, 3, "strips(upRight)"), 6 => (18, 12, "strips(downLeft)"), _ => (18, 6, "strips(downRight)") }, 10 => (22, sides, $"wipe({side})"),
            11 => direction == 1 ? (4, 16, "box(in)") : (4, 32, "box(out)"), 13 => direction switch { 0 => (16, 42, "barn(outHorizontal)"), 1 => (16, 26, "barn(inHorizontal)"), 2 => (16, 37, "barn(outVertical)"), _ => (16, 21, "barn(inVertical)") },
            17 => (8, 16, "diamond(in)"), 18 => (13, 16, "plus(in)"), 19 => (20, 0, "wedge"), 26 => (21, 1, "wheel(1)"), 27 => (6, 16, "circle(in)"), 1 => (24, 0, "random"), _ => (1, 0, ""),
        };
        var fly = effect == 12;
        if (fly) (preset, subtype) = (2, direction switch { 0 => 8, 1 => 1, 2 => 2, 3 => 4, 4 => 9, 5 => 3, 6 => 12, 7 => 6, _ => 4 });
        var sb = new StringBuilder($"<p:par><p:cTn id=\"{(++_id).S()}\" presetID=\"{preset.S()}\" presetClass=\"entr\" presetSubtype=\"{subtype.S()}\" fill=\"hold\" grpId=\"0\" nodeType=\"{start}\"><p:stCondLst><p:cond delay=\"{delay.S()}\"/></p:stCondLst><p:childTnLst>"
            + $"<p:set><p:cBhvr><p:cTn id=\"{(++_id).S()}\" dur=\"1\" fill=\"hold\"><p:stCondLst><p:cond delay=\"0\"/></p:stCondLst></p:cTn>{target}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val=\"visible\"/></p:to></p:set>");
        if (fly)
        {
            string across = direction is 0 or 4 or 6 ? "0-#ppt_w/2" : direction is 2 or 5 or 7 ? "1+#ppt_w/2" : "#ppt_x", down = direction is 1 or 4 or 5 ? "0-#ppt_h/2" : direction is 3 or 6 or 7 or > 7 ? "1+#ppt_h/2" : "#ppt_y";
            foreach (var (name, from) in new[] { ("ppt_x", across), ("ppt_y", down) })
                sb.Append($"<p:anim calcmode=\"lin\" valueType=\"num\"><p:cBhvr additive=\"base\"><p:cTn id=\"{(++_id).S()}\" dur=\"500\" fill=\"hold\"/>{target}<p:attrNameLst><p:attrName>{name}</p:attrName></p:attrNameLst></p:cBhvr>"
                    + $"<p:tavLst><p:tav tm=\"0\"><p:val><p:strVal val=\"{from}\"/></p:val></p:tav><p:tav tm=\"100000\"><p:val><p:strVal val=\"#{name}\"/></p:val></p:tav></p:tavLst></p:anim>");
        }
        else if (filter.Length > 0) sb.Append($"<p:animEffect transition=\"in\" filter=\"{filter}\"><p:cBhvr><p:cTn id=\"{(++_id).S()}\" dur=\"500\"/>{target}</p:cBhvr></p:animEffect>");
        return sb.Append("</p:childTnLst></p:cTn></p:par>").ToString();
    }
}

internal static class PptFloats
{
    public static float Float(this EscherRecord r, int at) => at + 4 <= r.Data.Length ? BinaryPrimitives.ReadSingleLittleEndian(r.Data.Span[at..]) : 0;
}
