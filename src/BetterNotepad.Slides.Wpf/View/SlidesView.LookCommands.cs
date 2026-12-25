using System.Collections.Immutable;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View;

// Fills beyond one color, and effects: shadow, reflection, glow, soft edges.
public sealed partial class SlidesView
{
    private SlidesGalleries? _galleries;

    /// <summary>The theme as it counts on the page in front: a slide can have colors of its own.</summary>
    internal Theme ThemeHere => Front is { } page ? Document.ThemeOf(page) : Document.Masters.FirstOrDefault()?.Theme.Theme ?? Theme.Default;

    /// <summary>The galleries show the colors of the slide in front.</summary>
    private void UpdateGalleries()
    {
        if (_galleries is not null) _galleries.Theme = ThemeHere;
    }

    private void ConnectLooks(RibbonCommands c)
    {
        _galleries = new SlidesGalleries(_ribbonLabels) { Theme = ThemeHere };
        _galleries.Connect(c);
        Set<string>("slides.object.fill.gradient", v => Editor.SetFill(GradientOf(v, ColorHere)), can: () => LookHere is not null);
        Set<string>("slides.object.fill.pattern", v => Editor.SetFill(new PatternFillSpec(v, ColorHere, new ObjectColor(null, "bg1"))), () => LookHere?.Fill is PatternFill p ? p.Name : null, () => LookHere is not null);
        Open("slides.object.fill.picture", () =>
        {
            PickFillPicture(f => Edit(() => Editor.SetFill(f)));
        }, () => LookHere is not null);

        bool Can() => LookHere is not null;
        Set<string>("slides.object.shadow", v => Editor.SetEffects(new EffectSpec { Shadow = ShadowOf(v) }), can: Can);
        Set<string>("slides.object.reflection", v => Editor.SetEffects(new EffectSpec { Reflection = ReflectionOf(v) }), can: Can);
        Set<string>("slides.object.glow", v => Editor.SetEffects(new EffectSpec { Glow = GlowOf(v) }), can: Can);
        Set<double>("slides.object.softedge", v => Editor.SetEffects(new EffectSpec { SoftEdge = v }), can: Can);
    }

    /// <summary>The fill color of the selected shape, by its name in the theme when it has one: gradients and patterns made of it follow the theme too.</summary>
    private ObjectColor ColorHere
    {
        get
        {
            return LookHere?.Fill is SolidFill { Color: var c } ? Named(c) : new ObjectColor(ThemeHere.Color("accent1"), "accent1");
        }
    }

    /// <summary>"light.down", "dark.center"…: from a lighter tone to the color, or from the color to a darker one.</summary>
    internal static GradientFillSpec GradientOf(string value, ObjectColor color)
    {
        var dot = value.IndexOf('.');
        var light = value[..dot] == "light";
        var tone = Toned(color, light ? 0.6 : -0.5);
        ImmutableArray<GradientStop> stops = light ? [new(0, tone), new(1, color)] : [new(0, color), new(1, tone)];
        return value[(dot + 1)..] switch { "right" => new GradientFillSpec(stops, 0), "corner" => new GradientFillSpec(stops, 45), "center" => new GradientFillSpec(stops, 0, "circle"), _ => new GradientFillSpec(stops) };
    }

    private static ObjectColor Toned(ObjectColor c, double tint)
    {
        if (c.Slot is not null || c.Color is not { } rgb) return c with { Tint = tint };
        byte Mix(byte x) => (byte)Math.Round(tint > 0 ? x + (255 - x) * tint : x * (1 + tint));
        return new ObjectColor(Rgba.From(255, Mix(rgb.R), Mix(rgb.G), Mix(rgb.B)));
    }

    private static readonly ObjectColor Black = new(Rgba.Black);

    /// <summary>The shadows of the ribbon with PowerPoint's measures.</summary>
    internal static ShadowSpec ShadowOf(string v) => v switch
    {
        "none" => ShadowSpec.None, "center" => new ShadowSpec(Black, 0.6, 5, 0, 0, 1.02),
        _ => new ShadowSpec(Black, 0.6, 4, 3, v switch { "bottom" => 90, "bottomLeft" => 135, "right" => 0, "left" => 180, "topRight" => 315, "top" => 270, "topLeft" => 225, _ => 45 }),
    };

    internal static ReflectionSpec ReflectionOf(string v) => v == "none" ? ReflectionSpec.None : new ReflectionSpec(v == "tight" ? 0.48 : 0.5, v switch { "tight" => 0.35, "half" => 0.55, _ => 0.9 }, 0, 0.5);

    internal static (double Radius, ObjectColor Color, double Transparency) GlowOf(string v) => v == "none" ? (0, default, 0)
        : (double.Parse(v[(v.IndexOf('.') + 1)..], System.Globalization.CultureInfo.InvariantCulture), new ObjectColor(null, v[..v.IndexOf('.')]), 0.6);
}
