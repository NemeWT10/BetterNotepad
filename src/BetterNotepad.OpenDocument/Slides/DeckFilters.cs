namespace BetterNotepad.OpenDocument.Slides;

/// <summary>Changes of slides and filters of animations: the names of SMIL (smil:type, smil:subtype, smil:direction) ↔ those of PowerPoint.</summary>
internal static class DeckFilters
{
    /// <summary>Filters of p:animEffect. Reverse means smil:direction="reverse".</summary>
    private static readonly (string Filter, string Type, string Subtype, bool Reverse)[] Effects =
    [
        ("fade", "fade", "crossfade", false), ("wipe(left)", "barWipe", "leftToRight", false), ("wipe(right)", "barWipe", "leftToRight", true), ("wipe(up)", "barWipe", "topToBottom", false), ("wipe(down)", "barWipe", "topToBottom", true),
        ("barn(inHorizontal)", "barnDoorWipe", "horizontal", true), ("barn(outHorizontal)", "barnDoorWipe", "horizontal", false), ("barn(inVertical)", "barnDoorWipe", "vertical", true), ("barn(outVertical)", "barnDoorWipe", "vertical", false),
        ("blinds(horizontal)", "blindsWipe", "horizontal", false), ("blinds(vertical)", "blindsWipe", "vertical", false), ("box(in)", "irisWipe", "rectangle", true), ("box(out)", "irisWipe", "rectangle", false),
        ("checkerboard(across)", "checkerBoardWipe", "across", false), ("checkerboard(down)", "checkerBoardWipe", "down", false), ("circle(in)", "ellipseWipe", "circle", true), ("circle(out)", "ellipseWipe", "circle", false),
        ("diamond(in)", "irisWipe", "diamond", true), ("diamond(out)", "irisWipe", "diamond", false), ("dissolve", "dissolve", "", false), ("plus(in)", "fourBoxWipe", "cornersOut", true), ("plus(out)", "fourBoxWipe", "cornersOut", false),
        ("randombar(horizontal)", "randomBarWipe", "horizontal", false), ("randombar(vertical)", "randomBarWipe", "vertical", false),
        ("slide(fromLeft)", "slideWipe", "fromLeft", false), ("slide(fromRight)", "slideWipe", "fromRight", false), ("slide(fromTop)", "slideWipe", "fromTop", false), ("slide(fromBottom)", "slideWipe", "fromBottom", false),
        ("strips(downRight)", "waterfallWipe", "horizontalLeft", false), ("strips(downLeft)", "waterfallWipe", "horizontalRight", false), ("strips(upRight)", "waterfallWipe", "horizontalRight", true), ("strips(upLeft)", "waterfallWipe", "horizontalLeft", true),
        ("wedge", "fanWipe", "centerTop", false), ("wheel(1)", "pinWheelWipe", "oneBlade", false), ("wheel(2)", "pinWheelWipe", "twoBladeVertical", false), ("wheel(3)", "pinWheelWipe", "threeBlade", false), ("wheel(4)", "pinWheelWipe", "fourBlade", false), ("wheel(8)", "pinWheelWipe", "eightBlade", false),
        // other names for the same
        ("plus(in)", "starWipe", "fourPoint", true), ("plus(out)", "starWipe", "fourPoint", false), ("wheel(1)", "clockWipe", "clockwiseTwelve", false), ("dissolve", "dissolve", "default", false), ("wheel(2)", "pinWheelWipe", "twoBlade", false),
    ];

    /// <summary>Null for a filter PowerPoint has not.</summary>
    /// <param name="preset">PowerPoint's number of the effect: what it calls a wipe is written as a slide by itself.</param>
    public static string? Effect(string? type, string? subtype, bool reverse, int preset = 0)
    {
        if (preset == 22 && type == "slideWipe") return subtype switch { "fromLeft" => "wipe(left)", "fromRight" => "wipe(right)", "fromTop" => "wipe(up)", _ => "wipe(down)" };
        foreach (var e in Effects)
            if (e.Type == type && (e.Subtype == subtype || e.Subtype.Length == 0 || subtype is null) && e.Reverse == reverse) return e.Filter;
        foreach (var e in Effects)
            if (e.Type == type) return e.Filter;
        return null;
    }

    public static (string Type, string Subtype, bool Reverse)? Smil(string filter)
    {
        // several may be named, the first one is meant
        filter = filter.Split(';')[0].Trim();
        foreach (var e in Effects)
            if (e.Filter == filter) return (e.Type, e.Subtype, e.Reverse);
        return null;
    }

    // ───────────── slides ─────────────

    private static string Dir(string side, string usual = "l") => side == usual ? "" : $" dir=\"{side}\"";

    /// <summary>From where → to where.</summary>
    private static string Towards(string? subtype) => subtype switch
    {
        "fromLeft" => "r", "fromTop" => "d", "fromBottom" => "u", "fromTopLeft" => "rd", "fromTopRight" => "ld", "fromBottomLeft" => "ru", "fromBottomRight" => "lu", _ => "l",
    };

    private static string From(string? towards) => towards switch { "r" => "fromLeft", "d" => "fromTop", "u" => "fromBottom", "rd" => "fromTopLeft", "ld" => "fromTopRight", "ru" => "fromBottomLeft", "lu" => "fromBottomRight", _ => "fromRight" };

    /// <summary>The element inside of p:transition; null for one PowerPoint has not.</summary>
    public static string? Transition(string type, string? subtype, bool reverse, bool throughBlack) => type switch
    {
        "fade" => subtype is "fadeOverColor" or "fadeFromColor" or "fadeToColor" || throughBlack ? "<p:fade thruBlk=\"1\"/>" : "<p:fade/>",
        "pushWipe" => subtype switch { "combHorizontal" => "<p:comb/>", "combVertical" => "<p:comb dir=\"vert\"/>", _ => $"<p:push{Dir(Towards(subtype))}/>" },
        "slideWipe" => reverse ? $"<p:pull{Dir(Towards(subtype))}/>" : $"<p:cover{Dir(Towards(subtype))}/>",
        "barWipe" => subtype switch { "topToBottom" => $"<p:wipe{Dir(reverse ? "u" : "d")}/>", "fadeOverColor" => "<p:cut thruBlk=\"1\"/>", _ => $"<p:wipe{Dir(reverse ? "l" : "r")}/>" },
        "barnDoorWipe" => $"<p:split{(subtype == "vertical" ? " orient=\"vert\"" : "")}{(reverse ? " dir=\"in\"" : "")}/>",
        "blindsWipe" => subtype == "vertical" ? "<p:blinds dir=\"vert\"/>" : "<p:blinds/>",
        "checkerBoardWipe" => subtype == "down" ? "<p:checker dir=\"vert\"/>" : "<p:checker/>",
        "randomBarWipe" => subtype == "vertical" ? "<p:randomBar dir=\"vert\"/>" : "<p:randomBar/>",
        "irisWipe" => subtype == "diamond" ? "<p:diamond/>" : reverse ? "<p:zoom dir=\"in\"/>" : "<p:zoom/>",
        "ellipseWipe" => "<p:circle/>", "starWipe" or "fourBoxWipe" => "<p:plus/>", "dissolve" => "<p:dissolve/>", "fanWipe" => "<p:wedge/>", "clockWipe" => "<p:wheel spokes=\"1\"/>",
        "pinWheelWipe" => subtype switch { "oneBlade" => "<p:wheel spokes=\"1\"/>", "twoBlade" or "twoBladeVertical" or "twoBladeHorizontal" => "<p:wheel spokes=\"2\"/>", "threeBlade" => "<p:wheel spokes=\"3\"/>", "eightBlade" => "<p:wheel spokes=\"8\"/>", _ => "<p:wheel/>" },
        "waterfallWipe" => (subtype, reverse) switch { ("horizontalRight", false) => "<p:strips dir=\"ld\"/>", ("horizontalRight", true) => "<p:strips dir=\"ru\"/>", (_, true) => "<p:strips/>", _ => "<p:strips dir=\"rd\"/>" },
        "zoom" => "<p:newsflash/>", "random" => "<p:random/>", _ => null,
    };

    /// <summary>The names of the first version of OpenDocument, which PowerPoint still writes for some.</summary>
    public static string? OldTransition(string style)
    {
        string? Side(string from) => style.StartsWith(from, StringComparison.Ordinal) ? style[from.Length..] switch { "left" => "r", "top" => "d", "right" => "l", "bottom" => "u", "upperleft" => "rd", "upperright" => "ld", "lowerleft" => "ru", "lowerright" => "lu", _ => "l" } : null;
        return style switch
        {
            "vertical-stripes" => "<p:blinds dir=\"vert\"/>", "horizontal-stripes" => "<p:blinds/>", "vertical-lines" => "<p:randomBar dir=\"vert\"/>", "horizontal-lines" => "<p:randomBar/>", "vertical-checkerboard" => "<p:checker dir=\"vert\"/>",
            "horizontal-checkerboard" => "<p:checker/>", "dissolve" => "<p:dissolve/>", "random" => "<p:random/>", "open-vertical" => "<p:split orient=\"vert\"/>", "open-horizontal" => "<p:split/>", "close-vertical" => "<p:split orient=\"vert\" dir=\"in\"/>",
            "close-horizontal" => "<p:split dir=\"in\"/>", "fade-to-center" => "<p:zoom dir=\"in\"/>", "fade-from-center" => "<p:zoom/>", "clockwise" or "counterclockwise" => "<p:wheel spokes=\"1\"/>", "none" or "" => null,
            _ when Side("fade-from-") is { } a => $"<p:wipe{Dir(a.Length == 1 ? a : a[..1])}/>", _ when Side("move-from-") is { } b => $"<p:cover{Dir(b)}/>", _ when Side("roll-from-") is { } c => $"<p:push{Dir(c.Length == 1 ? c : c[..1])}/>",
            _ when Side("uncover-to-") is { } d => $"<p:pull{Dir(d switch { "r" => "l", "l" => "r", "u" => "d", "d" => "u", _ => d })}/>", _ => "<p:fade/>",
        };
    }

    /// <summary>What a transition of PowerPoint is called here; null for one of the newer kinds, which nobody else has.</summary>
    /// <param name="local">"push", "wipe"…: the element without its prefix.</param>
    public static (string Type, string Subtype, bool Reverse)? Smil(string local, string? direction, bool vertical, int spokes, bool black) => local switch
    {
        "cut" => black ? ("barWipe", "fadeOverColor", false) : null,
        "fade" => ("fade", black ? "fadeOverColor" : "crossfade", false), "push" => ("pushWipe", From(direction), false), "cover" => ("slideWipe", From(direction), false), "pull" => ("slideWipe", From(direction), true),
        "comb" => ("pushWipe", vertical ? "combVertical" : "combHorizontal", false), "wipe" => ("barWipe", direction is "u" or "d" ? "topToBottom" : "leftToRight", direction is null or "l" or "u"),
        "split" => ("barnDoorWipe", vertical ? "vertical" : "horizontal", direction == "in"), "blinds" => ("blindsWipe", vertical ? "vertical" : "horizontal", false), "checker" => ("checkerBoardWipe", vertical ? "down" : "across", false),
        "randomBar" => ("randomBarWipe", vertical ? "vertical" : "horizontal", false), "zoom" => ("irisWipe", "rectangle", direction == "in"), "diamond" => ("irisWipe", "diamond", false), "circle" => ("ellipseWipe", "circle", false),
        "plus" => ("fourBoxWipe", "cornersOut", false), "dissolve" => ("dissolve", "", false), "wedge" => ("fanWipe", "centerTop", false),
        "wheel" => ("pinWheelWipe", spokes switch { 1 => "oneBlade", 2 => "twoBladeVertical", 3 => "threeBlade", 8 => "eightBlade", _ => "fourBlade" }, false),
        "strips" => direction switch { "ld" => ("waterfallWipe", "horizontalRight", false), "ru" => ("waterfallWipe", "horizontalRight", true), "rd" => ("waterfallWipe", "horizontalLeft", false), _ => ("waterfallWipe", "horizontalLeft", true) },
        "newsflash" => ("zoom", "rotateIn", false), "random" => ("random", "", false), _ => null,
    };
}
