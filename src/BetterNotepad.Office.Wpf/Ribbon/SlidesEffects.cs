using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Office.Wpf.Ribbon;

/// <summary>
/// The transitions and animations a presentation offers, in PowerPoint's order, and what can be chosen about each. The values are names of
/// our own ("push", "in.fly"); a presentation keeps effects outside of this list and only shows them.
/// </summary>
public static class SlidesEffects
{
    private static readonly string[] Subtle = ["none", "fade", "push", "wipe", "split", "reveal", "cut", "randomBars", "shape", "uncover", "cover", "flash"], Exciting = ["dissolve", "checkerboard", "blinds", "clock", "comb", "zoom", "random"];
    private static readonly string[] Coming = ["appear", "fade", "fly", "float", "split", "wipe", "shape", "wheel", "randomBars", "turn", "zoom", "swivel", "bounce"];
    private static readonly string[] Emphasis = ["pulse", "teeter", "spin", "size", "desaturate", "darken", "lighten", "transparency", "fillColor", "lineColor", "fontColor"];
    private static readonly string[] Four = ["bottom", "left", "right", "top"], Eight = ["bottom", "bottomLeft", "left", "topLeft", "top", "topRight", "right", "bottomRight"];

    /// <summary>"none", "fade", "push"… for "slides.transition".</summary>
    public static IReadOnlyList<RibbonChoice> Transitions(RibbonLabels labels)
    {
        return [.. Of(Subtle, "subtle"), .. Of(Exciting, "exciting")];

        IEnumerable<RibbonChoice> Of(string[] names, string heading) => names.Select(n => new RibbonChoice(n, labels["transition." + n], new ArtLook("transition." + n)) { Heading = labels["transition.heading." + heading] });
    }

    /// <summary>"none", "in.fade", "emph.spin", "out.fly"… for "slides.anim"; without "none" for "slides.anim.add".</summary>
    public static IReadOnlyList<RibbonChoice> Animations(RibbonLabels labels, bool none = true)
    {
        var list = new List<RibbonChoice>(40);
        if (none) list.Add(new RibbonChoice("none", labels["anim.none"], new ArtLook("anim.none")) { Heading = labels["anim.heading.none"] });
        Add("in", Coming);
        Add("emph", Emphasis);
        Add("out", Coming);
        return list;

        void Add(string kind, string[] names)
        {
            foreach (var n in names) list.Add(new RibbonChoice(kind + "." + n, labels["anim." + kind + "." + n], new ArtLook("anim." + kind + "." + n)) { Heading = labels["anim.heading." + kind] });
        }
    }

    /// <summary>The choices of a transition; the first is its usual one. Directions say where the new slide comes from.</summary>
    public static IReadOnlyList<RibbonChoice> TransitionOptions(string? transition, RibbonLabels labels) => Choices(labels, transition switch
    {
        "fade" => ["smooth", "black"],
        "cut" => ["direct", "black"],
        "push" => Four,
        "wipe" or "uncover" or "cover" => ["right", "topRight", "top", "topLeft", "left", "bottomLeft", "bottom", "bottomRight"],
        "split" => ["vertical.out", "vertical.in", "horizontal.out", "horizontal.in"],
        "reveal" => ["right", "left", "black.right", "black.left"],
        "randomBars" or "blinds" or "comb" => ["vertical", "horizontal"],
        "checkerboard" => ["left", "top"],
        "shape" => ["circle", "diamond", "plus"],
        "clock" => ["clockwise", "counterclockwise", "wedge"],
        "zoom" => ["in", "out"],
        _ => [],
    });

    /// <summary>The choices of an animation; the first is its usual one.</summary>
    public static IReadOnlyList<RibbonChoice> AnimationOptions(string? animation, Theme theme, RibbonLabels labels)
    {
        if (animation is null) return [];
        var leaving = animation.StartsWith("out.", StringComparison.Ordinal);
        var name = animation[(animation.IndexOf('.') + 1)..];
        if (animation.StartsWith("emph.", StringComparison.Ordinal))
            return name switch
            {
                "spin" => [.. new[] { "full", "quarter", "half", "twice" }.Select(v => Choice("clockwise." + v, "anim.option.clockwise")), .. new[] { "full", "quarter", "half", "twice" }.Select(v => Choice("counterclockwise." + v, "anim.option.counterclockwise"))],
                "size" => Choices(labels, ["150", "25", "50", "400"]),
                "transparency" => Choices(labels, ["50", "25", "75", "100"]),
                "fillColor" or "lineColor" or "fontColor" => [.. Enumerable.Range(1, 6).Select(i => new RibbonChoice("accent" + i, labels["color.accent" + i], new SwatchLook(theme.Color("accent" + i) ?? Rgba.Black)))],
                _ => [],
            };
        // what comes from the left goes to the left
        return name switch
        {
            "fly" => Choices(labels, Eight, leaving ? "to." : ""),
            "float" => Choices(labels, leaving ? ["down", "up"] : ["up", "down"]),
            "split" => Choices(labels, ["vertical.in", "vertical.out", "horizontal.in", "horizontal.out"]),
            "wipe" => Choices(labels, Four),
            "shape" => [.. new[] { "circle", "box", "diamond", "plus" }.Select(v => Choice(v + (leaving ? ".out" : ".in"), leaving ? "option.out" : "option.in")), .. new[] { "circle", "box", "diamond", "plus" }.Select(v => Choice(v + (leaving ? ".in" : ".out"), leaving ? "option.in" : "option.out"))],
            "wheel" => Choices(labels, ["spokes1", "spokes2", "spokes3", "spokes4", "spokes8"]),
            "randomBars" => Choices(labels, ["horizontal", "vertical"]),
            "zoom" => Choices(labels, ["object", "slide"]),
            _ => [],
        };

        // two things in one value ("circle.in"): the second is the heading
        RibbonChoice Choice(string value, string heading)
        {
            var parts = value.Split('.');
            var part = parts[0] is "clockwise" or "counterclockwise" ? parts[1] : parts[0];
            return new RibbonChoice(value, labels["option." + part]) { Heading = labels[heading], Icon = IconOf(parts[0]) };
        }
    }

    /// <summary>How the text of a shape is animated: "one", "all", "paragraph"; nothing for shapes without text.</summary>
    public static IReadOnlyList<RibbonChoice> Sequences(RibbonLabels labels) => [.. new[] { "one", "all", "paragraph" }.Select(v => new RibbonChoice(v, labels["sequence." + v]) { Heading = labels["sequence.heading"], Icon = v == "one" ? "textbox" : v == "all" ? "align.justify" : "bullets" })];

    /// <summary>PowerPoint's numbers of an animation with one of its options (p:cTn: presetClass, presetID, presetSubtype); null for "none" and unknown names.</summary>
    /// <param name="option">A value of <see cref="AnimationOptions"/>; null = the usual one. The amounts and colors of an emphasis are no subtype.</param>
    public static (string Class, int Id, int Subtype)? Preset(string animation, string? option = null)
    {
        var dot = animation.IndexOf('.');
        if (dot < 0) return null;
        string kind = animation[..dot], name = animation[(dot + 1)..];
        if (kind == "emph")
            return name switch
            {
                "fillColor" => ("emph", 1, 2), "fontColor" => ("emph", 3, 2), "size" => ("emph", 6, 0), "lineColor" => ("emph", 7, 2), "spin" => ("emph", 8, 0), "transparency" => ("emph", 9, 0), "darken" => ("emph", 24, 0),
                "desaturate" => ("emph", 25, 0), "pulse" => ("emph", 26, 0), "lighten" => ("emph", 30, 0), "teeter" => ("emph", 32, 0), _ => null,
            };
        var leaving = kind == "out";
        var (id, subtype) = name switch
        {
            "appear" => (1, 0),
            "fly" => (2, Side(option ?? "bottom")),
            "fade" => (10, 0),
            "randomBars" => (14, option == "vertical" ? 5 : 10),
            "split" => (16, option switch { "horizontal.in" => 26, "horizontal.out" => 42, "vertical.out" => 37, _ => 21 }),
            "wheel" => (21, option is null ? 1 : option[^1] - '0'),
            "wipe" => (22, Side(option ?? "bottom")),
            "bounce" => (26, 0),
            "turn" => (31, 0),
            // the numbers are those of the way in: "ascend" rises when it comes and sinks when it goes
            "float" => ((option ?? (leaving ? "down" : "up")) == "up" != leaving ? 42 : 47, 0),
            "swivel" => (45, 0),
            "zoom" => (53, (leaving ? 32 : 16) + (option == "slide" ? 512 : 0)),
            "shape" => (option?[..option.IndexOf('.')] switch { "box" => 4, "diamond" => 8, "plus" => 13, _ => 6 }, option is null ? 16 : option.EndsWith(".out", StringComparison.Ordinal) ? 32 : 16),
            _ => (0, 0),
        };
        return id == 0 ? null : (leaving ? "exit" : "entr", id, subtype);

        static int Side(string side) => side switch { "top" => 1, "right" => 2, "topRight" => 3, "bottom" => 4, "bottomRight" => 6, "left" => 8, "topLeft" => 9, _ => 12 };
    }

    /// <summary>The element PowerPoint writes into p:transition for a transition with one of its options; "" for "none". An element in "p14:" needs mc:AlternateContent around it.</summary>
    /// <param name="option">A value of <see cref="TransitionOptions"/>; null = the usual one.</param>
    public static string TransitionElement(string transition, string? option = null)
    {
        // the file says where things go, the ribbon where the new slide comes from
        var way = option switch { "left" => " dir=\"r\"", "top" => " dir=\"d\"", "bottom" => " dir=\"u\"", "topLeft" => " dir=\"rd\"", "topRight" => " dir=\"ld\"", "bottomLeft" => " dir=\"ru\"", "bottomRight" => " dir=\"lu\"", _ => "" };
        var upright = option == "vertical" ? " dir=\"vert\"" : "";
        return transition switch
        {
            "fade" => option == "black" ? "<p:fade thruBlk=\"1\"/>" : "<p:fade/>",
            "cut" => option == "black" ? "<p:cut thruBlk=\"1\"/>" : "<p:cut/>",
            "push" => option is null ? "<p:push dir=\"u\"/>" : $"<p:push{way}/>",
            "wipe" => option is "topLeft" or "topRight" or "bottomLeft" or "bottomRight" ? $"<p:strips{(option == "bottomRight" ? "" : way)}/>" : $"<p:wipe{way}/>",
            "cover" => $"<p:cover{way}/>",
            "uncover" => $"<p:pull{way}/>",
            "split" => $"<p:split{(option is null or "vertical.out" or "vertical.in" ? " orient=\"vert\"" : "")}{(option is "vertical.in" or "horizontal.in" ? " dir=\"in\"" : "")}/>",
            "reveal" => $"<p14:reveal{(option?.StartsWith("black", StringComparison.Ordinal) == true ? " thruBlk=\"1\"" : "")}{(option is "left" or "black.left" ? " dir=\"r\"" : "")}/>",
            "randomBars" => $"<p:randomBar{(option is null ? " dir=\"vert\"" : upright)}/>",
            "blinds" => $"<p:blinds{(option is null ? " dir=\"vert\"" : upright)}/>",
            "comb" => $"<p:comb{(option is null ? " dir=\"vert\"" : upright)}/>",
            "checkerboard" => option == "top" ? "<p:checker dir=\"vert\"/>" : "<p:checker/>",
            "shape" => $"<p:{option ?? "circle"}/>",
            "clock" => option switch { "wedge" => "<p:wedge/>", "counterclockwise" => "<p14:wheelReverse spokes=\"1\"/>", _ => "<p:wheel spokes=\"1\"/>" },
            "zoom" => option == "out" ? "<p:zoom/>" : "<p:zoom dir=\"in\"/>",
            "flash" => "<p14:flash/>", "dissolve" => "<p:dissolve/>", "random" => "<p:random/>",
            _ => "",
        };
    }

    /// <summary>Seconds a new effect takes: names of <see cref="Transitions"/> or <see cref="Animations"/>.</summary>
    public static double DefaultSeconds(string effect) => effect switch
    {
        "fade" => 0.7, "split" => 1.5, "reveal" => 3.4, "cut" => 0.1, "dissolve" => 1.2, "checkerboard" => 2.5, "blinds" => 1.6, "comb" => 1.2, "none" or "in.appear" or "out.appear" => 0,
        "in.float" or "out.float" or "in.turn" or "out.turn" or "emph.teeter" => 1, "in.shape" or "out.shape" or "in.wheel" or "out.wheel" or "in.swivel" or "out.swivel" or "in.bounce" or "out.bounce" => 2,
        "emph.spin" or "emph.size" or "emph.fillColor" or "emph.lineColor" or "emph.fontColor" => 2,
        "emph.transparency" => 0, // stays until the slide ends
        _ => effect.Contains('.') ? 0.5 : 1,
    };

    private static IReadOnlyList<RibbonChoice> Choices(RibbonLabels labels, string[] values, string text = "") => [.. values.Select(v => new RibbonChoice(v, labels["option." + text + v]) { Icon = IconOf(text + v) })];

    private static string? IconOf(string value)
    {
        if (value.StartsWith("black.", StringComparison.Ordinal)) value = value[6..];
        if (value.StartsWith("to.", StringComparison.Ordinal)) value = Opposite(value[3..]);
        return value switch
        {
            "circle" => "shape.ellipse", "box" => "shape.rect", "diamond" => "shape.diamond", "plus" => "shape.plus",
            "smooth" => "option.smooth", "direct" => "slide", "black" => "option.black", "up" => "dir.bottom", "down" => "dir.top", "clockwise" => "rotate", "counterclockwise" => "rotate.left",
            _ => Icons.IconArt.Has("dir." + value) ? "dir." + value : Icons.IconArt.Has("option." + value) ? "option." + value : null,
        };
    }

    private static string Opposite(string side) => side switch { "left" => "right", "right" => "left", "top" => "bottom", "bottom" => "top", "topLeft" => "bottomRight", "bottomRight" => "topLeft", "topRight" => "bottomLeft", _ => "topRight" };
}
