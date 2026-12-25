using System.Globalization;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Timing;

/// <summary>How a slide comes in. Kinds this app cannot play as they are (3D, morph) are <see cref="Other"/>: they are played as a fade.</summary>
public enum TransitionKind : byte
{
    Cut, Fade, Push, Wipe, Split, Reveal, RandomBars, Cover, Uncover, Shape, Blinds, Checkerboard, Comb, Dissolve, Newsflash, Wedge, Wheel, Zoom, Strips, Flash, Random, Other,
}

/// <summary>
/// The change to a slide from the one before. Read from p:transition or, in newer files, from the choice inside mc:AlternateContent.
/// Kept word for word in the file as long as nobody changes it.
/// </summary>
public sealed record Transition
{
    public TransitionKind Kind { get; init; } = TransitionKind.Cut;

    /// <summary>The effect's element as the file names it: "p:push", "p14:vortex", "p159:morph"; null = none (only times).</summary>
    public string? Element { get; init; }

    /// <summary>"l", "r", "u", "d", "lu", "ru", "ld", "rd"; for split and zoom "in", "out"; null = the effect's usual one.</summary>
    public string? Direction { get; init; }

    /// <summary>Bars and blinds, split: across ("horz") or upright ("vert").</summary>
    public bool Vertical { get; init; }

    /// <summary>For <see cref="TransitionKind.Shape"/>: "circle", "diamond", "plus".</summary>
    public string? Figure { get; init; }

    /// <summary>Spokes of a wheel.</summary>
    public int Spokes { get; init; } = 4;

    /// <summary>Cut or fade through black.</summary>
    public bool ThroughBlack { get; init; }

    /// <summary>Milliseconds.</summary>
    public double Duration { get; init; } = 500;

    /// <summary>A click goes on to the next slide.</summary>
    public bool OnClick { get; init; } = true;

    /// <summary>The next slide comes by itself after so many milliseconds; null = it waits.</summary>
    public double? After { get; init; }

    /// <summary>A sound that is played with it (relationship of the slide).</summary>
    public string? SoundRelId { get; init; }
    public string? SoundName { get; init; }
    public bool SoundLoops { get; init; }
    /// <summary>Stops the sound of the slide before.</summary>
    public bool StopsSound { get; init; }

    /// <summary>The effect's element word for word: it may say more than the fields here do (3-D effects, morph).</summary>
    internal string? Source { get; init; }

    /// <summary>The element that holds it at the end of a page: p:transition or an mc:AlternateContent with one.</summary>
    internal static XElem? Holder(XElem root) =>
        root.Children.FirstOrDefault(static c => c.Name == "p:transition" || (c.Name == "mc:AlternateContent" && c.Children.Any(static b => b.Child("p:transition") is not null)));

    internal static Transition? Read(Fragment page)
    {
        if (Holder(page.Element) is not { } holder) return null;
        var e = holder;
        if (holder.Name != "p:transition")
        {
            var choice = holder.ChildrenNamed("mc:Choice").FirstOrDefault(static c => c.Child("p:transition") is not null) ?? holder.Child("mc:Fallback");
            e = choice!.Child("p:transition") ?? holder.Children.Select(static c => c.Child("p:transition")).First(static t => t is not null)!;
        }
        var effect = e.Children.FirstOrDefault(static c => c.Name is not ("p:sndAc" or "p:extLst"));
        var sound = e.Child("p:sndAc");
        var start = sound?.Child("p:stSnd");
        var t = new Transition
        {
            Element = effect?.Name, Source = effect is null ? null : page.Slice(effect), Direction = effect?["dir"], ThroughBlack = effect?.Bool("thruBlk") == true, OnClick = e.Bool("advClick") != false, After = e.Double("advTm"),
            Duration = e.Double("p14:dur") ?? e["spd"] switch { "slow" => 1000, "med" => 750, _ => 500 }, SoundRelId = start?.Child("p:snd")?["r:embed"], SoundName = start?.Child("p:snd")?["name"],
            SoundLoops = start?.Bool("loop") == true, StopsSound = sound?.Child("p:endSnd") is not null,
        };
        return WithKind(t, effect);
    }

    private static Transition WithKind(Transition t, XElem? effect) =>
        effect?.Name switch
        {
            null => t with { Kind = TransitionKind.Cut },
            "p:cut" => t with { Kind = TransitionKind.Cut },
            "p:fade" => t with { Kind = TransitionKind.Fade },
            "p:push" => t with { Kind = TransitionKind.Push },
            "p:wipe" => t with { Kind = TransitionKind.Wipe },
            "p:split" => t with { Kind = TransitionKind.Split, Vertical = effect["orient"] == "vert" },
            "p14:reveal" => t with { Kind = TransitionKind.Reveal },
            "p:randomBar" => t with { Kind = TransitionKind.RandomBars, Vertical = effect["dir"] == "vert", Direction = null },
            "p:cover" => t with { Kind = TransitionKind.Cover },
            "p:pull" => t with { Kind = TransitionKind.Uncover },
            "p:circle" or "p:diamond" or "p:plus" => t with { Kind = TransitionKind.Shape, Figure = effect.Local },
            "p:blinds" => t with { Kind = TransitionKind.Blinds, Vertical = effect["dir"] == "vert", Direction = null },
            "p:checker" => t with { Kind = TransitionKind.Checkerboard, Vertical = effect["dir"] == "vert", Direction = null },
            "p:comb" => t with { Kind = TransitionKind.Comb, Vertical = effect["dir"] == "vert", Direction = null },
            "p:dissolve" => t with { Kind = TransitionKind.Dissolve },
            "p:newsflash" => t with { Kind = TransitionKind.Newsflash },
            "p:wedge" => t with { Kind = TransitionKind.Wedge },
            "p:wheel" or "p14:wheelReverse" => t with { Kind = TransitionKind.Wheel, Spokes = effect.Int("spokes") ?? 4 },
            "p:zoom" => t with { Kind = TransitionKind.Zoom },
            "p:strips" => t with { Kind = TransitionKind.Strips },
            "p14:flash" => t with { Kind = TransitionKind.Flash },
            "p:random" => t with { Kind = TransitionKind.Random },
            _ => t with { Kind = TransitionKind.Other },
        };

    // ───────────── writing ─────────────

    /// <summary>The effect's element: the one that was read while the fields still say the same, else a new one with what differs from the usual.</summary>
    private string EffectXml()
    {
        if (Source is { } source && Fragment.Parse(source).Element is var was && WithKind(new Transition { Direction = was["dir"], ThroughBlack = was.Bool("thruBlk") == true }, was) is var said
            && (said.Kind, said.Direction, said.Vertical, said.Figure, said.Spokes, said.ThroughBlack) == (Kind, Direction, Vertical, Figure, Spokes, ThroughBlack)) return source;
        var line = Vertical ? " dir=\"vert\"" : "";
        return Kind switch
        {
            TransitionKind.Cut => $"<p:cut{Black()}/>", TransitionKind.Fade => $"<p:fade{Black()}/>", TransitionKind.Push => $"<p:push{Dir("l")}/>", TransitionKind.Wipe => $"<p:wipe{Dir("l")}/>",
            TransitionKind.Split => $"<p:split{(Vertical ? " orient=\"vert\"" : "")}{Dir("out")}/>", TransitionKind.Reveal => $"<p14:reveal{Black()}{Dir("l")}/>", TransitionKind.RandomBars => $"<p:randomBar{line}/>",
            TransitionKind.Cover => $"<p:cover{Dir("l")}/>", TransitionKind.Uncover => $"<p:pull{Dir("l")}/>", TransitionKind.Shape => $"<p:{(Figure is "diamond" or "plus" ? Figure : "circle")}/>",
            TransitionKind.Blinds => $"<p:blinds{line}/>", TransitionKind.Checkerboard => $"<p:checker{line}/>", TransitionKind.Comb => $"<p:comb{line}/>", TransitionKind.Dissolve => "<p:dissolve/>",
            TransitionKind.Newsflash => "<p:newsflash/>", TransitionKind.Wedge => "<p:wedge/>", TransitionKind.Wheel => $"<{(Element == "p14:wheelReverse" ? Element : "p:wheel")}{(Spokes == 4 ? "" : $" spokes=\"{Spokes.ToString(CultureInfo.InvariantCulture)}\"")}/>",
            TransitionKind.Zoom => $"<p:zoom{Dir("out")}/>", TransitionKind.Strips => $"<p:strips{Dir("lu")}/>", TransitionKind.Flash => "<p14:flash/>", TransitionKind.Random => "<p:random/>", _ => "<p:fade/>",
        };

        string Dir(string usual) => Direction is { } d && d != usual ? $" dir=\"{XmlText.Attr(d)}\"" : "";
        string Black() => ThroughBlack ? " thruBlk=\"1\"" : "";
    }

    /// <summary>As PowerPoint writes it: the exact time and newer effects in a choice, and beside it what older programs show instead.</summary>
    internal string ToXml()
    {
        var effect = Element is null && Source is null && Kind == TransitionKind.Cut && !ThroughBlack ? "" : EffectXml();
        var speed = Duration <= 500 ? "" : Duration < 1000 ? " spd=\"med\"" : " spd=\"slow\"";
        var times = (OnClick ? "" : " advClick=\"0\"") + (After is { } a ? string.Create(CultureInfo.InvariantCulture, $" advTm=\"{Math.Round(a)}\"") : "");
        var sound = SoundRelId is { } id ? $"<p:sndAc><p:stSnd{(SoundLoops ? " loop=\"1\"" : "")}><p:snd r:embed=\"{XmlText.Attr(id)}\" name=\"{XmlText.Attr(SoundName ?? "")}\"/></p:stSnd></p:sndAc>" : StopsSound ? "<p:sndAc><p:endSnd/></p:sndAc>" : "";
        var needs = effect.StartsWith("<p159:", StringComparison.Ordinal) ? "p159" : effect.StartsWith("<p15:", StringComparison.Ordinal) ? "p15" : "p14";
        var newer = effect.StartsWith("<p14:", StringComparison.Ordinal) || needs != "p14";
        var plain = $"<p:transition{speed}{times}>{(newer ? "<p:fade/>" : effect)}{sound}</p:transition>";
        if (!newer && Duration == (speed switch { "" => 500, " spd=\"med\"" => 750, _ => 1000 })) return plain;
        var exact = string.Create(CultureInfo.InvariantCulture, $" p14:dur=\"{Math.Round(Duration)}\"");
        return $"<mc:AlternateContent {Declare("mc")}><mc:Choice {(needs == "p14" ? Declare("p14") : Declare(needs))} Requires=\"{needs}\"><p:transition{speed}{(needs == "p14" ? "" : " " + Declare("p14"))}{exact}{times}>{effect}{sound}</p:transition></mc:Choice><mc:Fallback>{plain}</mc:Fallback></mc:AlternateContent>";

        static string Declare(string prefix) => $"xmlns:{prefix}=\"{Namespaces.UriOf(prefix)}\"";
    }
}
