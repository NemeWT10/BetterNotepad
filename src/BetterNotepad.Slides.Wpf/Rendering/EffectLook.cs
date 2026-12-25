using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Slides.Wpf.Rendering;

/// <summary>A copy of the shape's outline in one color behind it: moved, scaled and slanted from the corner <paramref name="Align"/> names. Points and degrees.</summary>
internal sealed record DropShadow(Rgba Color, double Blur, double Distance, double Direction)
{
    public double ScaleX { get; init; } = 1;
    public double ScaleY { get; init; } = 1;
    public double SkewX { get; init; }
    public double SkewY { get; init; }
    public string Align { get; init; } = "b";
    /// <summary>False: it falls the same way on the page however the shape is turned.</summary>
    public bool TurnsWithShape { get; init; } = true;
}

/// <summary>The shape mirrored below itself, fading out. Shares of the shape's height tell where the fading starts and ends.</summary>
internal sealed record Reflection(double Blur, double StartOpacity, double StartAt, double EndOpacity, double EndAt, double Distance, double Direction, double FadeDirection)
{
    public double ScaleX { get; init; } = 1;
    public double ScaleY { get; init; } = 1;
    public double SkewX { get; init; }
    public double SkewY { get; init; }
    public string Align { get; init; } = "b";
    public bool TurnsWithShape { get; init; } = true;
}

/// <summary>What an a:effectLst says, with real colors and points.</summary>
internal sealed record EffectLook
{
    public static readonly EffectLook None = new();

    public DropShadow? Outer { get; init; }
    /// <summary>Falls from the edge into the shape.</summary>
    public DropShadow? Inner { get; init; }
    public (Rgba Color, double Radius)? Glow { get; init; }
    /// <summary>How far the edge fades inwards.</summary>
    public double SoftEdge { get; init; }
    public Reflection? Mirror { get; init; }

    public bool Any => this != None;

    /// <param name="placeholder">What a:phClr means in an effect of the theme.</param>
    public static EffectLook Read(XElem? list, Theme theme, Rgba? placeholder)
    {
        if (list is null || list.Children.Count == 0) return None;
        var look = None;
        foreach (var e in list.Name == "a:effectDag" ? list.Descendants() : list.Children)
            switch (e.Name)
            {
                case "a:outerShdw": look = look with { Outer = Shadow(e) ?? look.Outer }; break;
                case "a:prstShdw" when look.Outer is null: look = look with { Outer = Preset(e) }; break;
                case "a:innerShdw": look = look with { Inner = Shadow(e) ?? look.Inner }; break;
                case "a:glow" when theme.ColorIn(e, placeholder) is { A: > 0 } c && Pt(e, "rad") is > 0 and var r: look = look with { Glow = (c, r) }; break;
                case "a:softEdge": look = look with { SoftEdge = Math.Max(Pt(e, "rad"), 0) }; break;
                case "a:reflection":
                    look = look with
                    {
                        Mirror = new Reflection(Pt(e, "blurRad"), Share(e, "stA", 1), Share(e, "stPos", 0), Share(e, "endA", 0), Share(e, "endPos", 1), Pt(e, "dist"), Angle(e, "dir", 0), Angle(e, "fadeDir", 90))
                        {
                            ScaleX = Share(e, "sx", 1), ScaleY = Share(e, "sy", 1), SkewX = Angle(e, "kx", 0), SkewY = Angle(e, "ky", 0), Align = e["algn"] ?? "b", TurnsWithShape = e.Bool("rotWithShape") ?? true,
                        },
                    };
                    break;
            }
        return look;

        DropShadow? Shadow(XElem e) => theme.ColorIn(e, placeholder) is not { A: > 0 } c ? null : new DropShadow(c, Math.Max(Pt(e, "blurRad"), 0), Pt(e, "dist"), Angle(e, "dir", 0))
        {
            ScaleX = Share(e, "sx", 1), ScaleY = Share(e, "sy", 1), SkewX = Angle(e, "kx", 0), SkewY = Angle(e, "ky", 0), Align = e["algn"] ?? "b", TurnsWithShape = e.Bool("rotWithShape") ?? true,
        };

        // the twenty shadows of old versions: the simple ones are hard copies at a distance, the others lie on the ground
        DropShadow? Preset(XElem e)
        {
            if (theme.ColorIn(e, placeholder) is not { A: > 0 } c) return null;
            var s = new DropShadow(c, 0, Pt(e, "dist"), Angle(e, "dir", 0)) { TurnsWithShape = false };
            return e["prst"] switch
            {
                "shdw11" or "shdw12" or "shdw15" or "shdw16" => s with { ScaleY = 0.5, SkewX = 40, Align = "bl" },
                "shdw3" or "shdw4" or "shdw5" or "shdw6" or "shdw7" or "shdw8" => s with { ScaleY = 0.5, SkewX = -40, Align = "br" },
                _ => s,
            };
        }

        static double Pt(XElem e, string name) => (e.Double(name) ?? 0) / Units.EmuPerPoint;

        static double Share(XElem e, string name, double usual) => e.Double(name) / 100000 ?? usual;

        static double Angle(XElem e, string name, double usual) => e.Double(name) / 60000 ?? usual;
    }
}
