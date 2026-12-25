using System.Collections.Concurrent;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Resolve;

/// <summary>
/// The text styles that count for one shape or cell: nine levels, everything inherited put together. The same object is given again as
/// long as nothing it depends on changed — a layout of a paragraph can be cached under (paragraph, styles, width). Thread-safe.
/// </summary>
public sealed class TextStyles
{
    private readonly Theme _theme;
    private readonly ParaValues[] _levels;
    private readonly ConcurrentDictionary<ParaProps, ParaLook> _paragraphs = new();
    private readonly ConcurrentDictionary<(RunProps, int), RunLook> _runs = new();

    internal TextStyles(Theme theme, ParaValues[] levels) => (_theme, _levels) = (theme, levels);

    /// <summary>What counts for a level (0 … 8) before the paragraph says anything itself.</summary>
    public ParaValues Level(int level) => _levels[Math.Clamp(level, 0, 8)];

    public ParaLook Of(TextParagraph paragraph) => Of(paragraph.Props);

    public ParaLook Of(ParaProps props) => _paragraphs.TryGetValue(props, out var look) ? look : _paragraphs.GetOrAdd(props, Make);

    /// <summary>The look of characters with these properties in a paragraph.</summary>
    public RunLook Of(TextParagraph paragraph, RunProps run) => Of(run, paragraph.Level);

    public RunLook Of(RunProps run, int level) => _runs.TryGetValue((run, level), out var look) ? look : _runs.GetOrAdd((run, level), Make);

    /// <summary>The look of the empty end of a paragraph: an empty paragraph is as high as this.</summary>
    public RunLook OfEnd(TextParagraph paragraph) => Of(paragraph.EndProps.Xml.Length == 0 && !paragraph.Spans.IsEmpty ? paragraph.Spans[^1].Props : paragraph.EndProps, paragraph.Level);

    private ParaLook Make(ParaProps props)
    {
        var v = props.Values.Over(_levels[props.Level]);
        return new ParaLook
        {
            Level = props.Level, Align = v.Align ?? TextAlign.Left, RightToLeft = v.RightToLeft ?? false, MarginLeft = v.MarginLeft ?? 0, MarginRight = v.MarginRight ?? 0, Indent = v.Indent ?? 0,
            LineSpacing = v.LineSpacing ?? TextSpacing.Share(1), Before = v.Before ?? TextSpacing.Share(0), After = v.After ?? TextSpacing.Share(0), Tabs = v.Tabs ?? [],
            DefaultTab = v.DefaultTab is > 0 and var tab ? tab : 72, FontAlign = v.FontAlign ?? "auto", BreakLatinWords = v.BreakLatinWords ?? false, BreakEastAsian = v.BreakEastAsian ?? true,
            HangingPunctuation = v.HangingPunctuation ?? false, Bullet = v.Bullet ?? Bullet.None,
            BulletFont = v.BulletFont is { Name: "a:buFont" } f && f["typeface"] is { Length: > 0 } face ? FontOf(face) : null,
            BulletColor = v.BulletColor is { Name: "a:buClr" } c ? _theme.ColorIn(c) : null,
            BulletSize = v.BulletSize switch
            {
                { Name: "a:buSzPct" } s when s.Double("val") is { } share => new BulletSize(share / 100000, true),
                { Name: "a:buSzPts" } s when s.Double("val") is { } points => new BulletSize(points / 100, false),
                _ => BulletSize.AsText,
            },
        };
    }

    private RunLook Make((RunProps Run, int Level) key)
    {
        var v = key.Run.Values.Over(_levels[Math.Clamp(key.Level, 0, 8)].Run);
        var fill = FillOf(v.Fill) ?? new SolidFill(_theme.Color("tx1") ?? Rgba.Black);
        var underline = v.Underline ?? "none";
        Fill? own = null;
        if (v.Click is { OwnColor: false } link && (link.RelId is not null || link.Action is not null))
        {
            // links have the theme's color whatever the text says
            own = fill;
            fill = new SolidFill(_theme.Color("hlink") ?? Rgba.Black);
            if (underline == "none") underline = "sng";
        }
        return new RunLook
        {
            Latin = FontOf(v.Latin ?? "+mn-lt") ?? _theme.MinorLatin, ThemeFont = (v.Latin ?? "+mn-lt") is ['+', ..] slot ? slot : null, EastAsian = FontOf(v.EastAsian ?? "+mn-ea"), Complex = FontOf(v.Complex ?? "+mn-cs"), Symbol = v.Symbol is null ? null : FontOf(v.Symbol),
            Size = v.Size is > 0 and var size ? size : 18, Bold = v.Bold ?? false, Italic = v.Italic ?? false, Underline = underline, Strike = v.Strike ?? "noStrike", Caps = v.Caps ?? "none", Baseline = v.Baseline ?? 0,
            Spacing = v.Spacing ?? 0, Kerning = v.Kerning, Language = v.Language, Fill = fill, OwnFill = own, Outline = v.Outline is { } line ? ShapeLook.ReadLine(line, _theme, null, null) : LineLook.None,
            Shadow = ShapeLook.ReadShadow(v.Effects, _theme, null), Effects = v.Effects, Highlight = _theme.ColorIn(v.Highlight),
            UnderlineFill = v.UnderlineFill is { Name: "a:uFill" } uf ? ShapeLook.FillOf(uf, _theme) : null, UnderlineLine = v.UnderlineLine is { Name: "a:uLn" } ul ? ShapeLook.ReadLine(ul, _theme, null, null) : null,
            Click = v.Click, Hover = v.Hover,
        };
    }

    /// <summary>A fill element, or the color inside a font reference or table text style.</summary>
    private Fill? FillOf(XElem? e) => e switch
    {
        null => null,
        { Name: "a:fontRef" or "a:tcTxStyle" } => ColorAmong(e) is { } c ? new SolidFill(c) : null,
        _ => ShapeLook.ReadFill(e, _theme),
    };

    private Rgba? ColorAmong(XElem e)
    {
        foreach (var c in e.Children)
            if (_theme.DrawingColor(c) is { } color) return color;
        return null;
    }

    private string? FontOf(string face) => FontOf(face, _theme);

    /// <summary>What the theme names for a script ("Jpan", "Arab"…) when it has no font for East Asian or complex text in general; null = nothing.</summary>
    public string? ScriptFont(RunLook look, string script) => _theme.ScriptFont(look.IsMajor, script) is { Length: > 0 } font ? font : null;

    /// <summary>A font's name; "+mn-lt" and the like come from the theme. Null when the theme names none.</summary>
    public static string? FontOf(string face, Theme theme)
    {
        var name = face switch
        {
            "+mj-lt" => theme.MajorLatin, "+mn-lt" => theme.MinorLatin, "+mj-ea" => theme.MajorEastAsia, "+mn-ea" => theme.MinorEastAsia, "+mj-cs" => theme.MajorComplex, "+mn-cs" => theme.MinorComplex, _ => face,
        };
        return name.Length == 0 ? null : name;
    }

    /// <summary>The color an element of a text's effects names.</summary>
    public Rgba? ColorIn(XElem? wrapper) => _theme.ColorIn(wrapper);

    // ───────────── putting styles together ─────────────

    private static readonly string[] LevelNames = ["a:lvl1pPr", "a:lvl2pPr", "a:lvl3pPr", "a:lvl4pPr", "a:lvl5pPr", "a:lvl6pPr", "a:lvl7pPr", "a:lvl8pPr", "a:lvl9pPr"];

    /// <summary>The nine levels of an a:lstStyle or one of the lists of a master; null when it says nothing.</summary>
    internal static ParaValues[]? Read(XElem? list, string part)
    {
        if (list is null || list.Children.Count == 0) return null;
        var common = Own(ParaValues.Read(list.Child("a:defPPr")));
        var levels = new ParaValues[9];
        for (var i = 0; i < 9; i++) levels[i] = Own(ParaValues.Read(list.Child(LevelNames[i]))).Over(common);
        return levels;

        ParaValues Own(ParaValues v) => v.Bullet is PictureBullet b ? v with { Bullet = b with { Part = part } } : v;
    }

    /// <summary>Lists put on each other, the one that counts most first.</summary>
    internal static ParaValues[] Merge(IEnumerable<ParaValues[]?> lists)
    {
        ParaValues[]? all = null;
        foreach (var l in lists)
        {
            if (l is null) continue;
            if (all is null) all = [.. l];
            else
                for (var i = 0; i < 9; i++) all[i] = all[i].Over(l[i]);
        }
        return all ?? Enumerable.Repeat(ParaValues.Nothing, 9).ToArray();
    }

    /// <summary>The same character formatting on every level.</summary>
    internal static ParaValues[]? Everywhere(RunValues? run) => run is null ? null : Enumerable.Repeat(new ParaValues { Run = run }, 9).ToArray();
}
