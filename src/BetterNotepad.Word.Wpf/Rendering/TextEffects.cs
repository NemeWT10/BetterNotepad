using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.Rendering;

/// <summary>
/// How letters with effects are painted: the old ones (outline, shadow, embossed, engraved) and those of WordArt (w14: fill,
/// outline, shadow, glow, reflection). Null for ordinary text, which is drawn as glyph runs.
/// </summary>
internal sealed partial class TextEffects
{
    private static readonly ConditionalWeakTable<RunFormat, Holder> Known = [];

    private sealed record Holder(TextEffects? Effects);

    public Brush? Fill { get; private init; }
    public bool NoFill { get; private init; }
    public Pen? Line { get; private init; }
    public Vector Shadow { get; private init; }
    public Brush? ShadowFill { get; private init; }
    public Pen? Glow { get; private init; }
    public double Reflection { get; private init; }
    /// <summary>Letters in the color of the paper with a light edge above and a dark one below (embossed), or the other way round (engraved, negative).</summary>
    public int Relief { get; private init; }

    public static TextEffects? Of(RunFormat f, Theme theme)
    {
        if (!f.Outline && !f.Shadow && !f.Emboss && !f.Imprint && f.Props.Extra is null) return null;
        return Known.GetValue(f, _ => new Holder(Read(f, theme))).Effects;
    }

    private static TextEffects? Read(RunFormat f, Theme theme)
    {
        if (Modern(f, theme) is { } m) return m;
        if (f.Emboss || f.Imprint) return new TextEffects { Relief = f.Emboss ? 1 : -1 };
        if (!f.Outline && !f.Shadow) return null;
        var ink = f.Color is { } c ? Of(c) : Brushes.Black;
        return new TextEffects
        {
            NoFill = f.Outline, Line = f.Outline ? Frozen(new Pen(ink, Math.Max(0.3, f.Size / 40)) { LineJoin = PenLineJoin.Round }) : null,
            Shadow = f.Shadow ? new Vector(f.Size / 18, f.Size / 18) : default, ShadowFill = f.Shadow ? Of(new Rgba(0xFFA0A0A0)) : null,
        };
    }

    /// <summary>The w14: children the reader keeps as they are; the same elements as in drawings, only with other prefixes.</summary>
    private static TextEffects? Modern(RunFormat f, Theme theme)
    {
        if (f.Props.Extra is not { } raw || !raw.Contains("<w14:", StringComparison.Ordinal)) return null;
        XElem root;
        try
        {
            var xml = Attribute().Replace(Element().Replace(raw, "<$1a:"), " $1=");
            root = XmlParser.Parse($"<bn xmlns:a=\"{Namespaces.A}\" xmlns:w=\"{Namespaces.W}\" xmlns:w14=\"{Namespaces.UriOf("w14")}\" xmlns:w15=\"{Namespaces.UriOf("w15")}\" xmlns:r=\"{Namespaces.R}\">{xml}</bn>");
        }
        catch (System.IO.InvalidDataException)
        {
            return null;
        }
        XElem? fill = root.Child("a:textFill"), line = root.Child("a:textOutline"), shadow = root.Child("a:shadow"), glow = root.Child("a:glow"), mirror = root.Child("a:reflection");
        if (fill is null && line is null && shadow is null && glow is null && mirror is null) return null;
        var own = fill?.Children.FirstOrDefault();
        var width = Units.EmuToPt(line?.Double("w") ?? 9525);
        var lineColor = theme.ColorIn(line?.Child("a:solidFill"));
        double angle = (shadow?.Double("dir") ?? 0) / 60000 * Math.PI / 180, distance = Units.EmuToPt(shadow?.Double("dist") ?? 0);
        var shade = shadow?.Children.Select(c => theme.DrawingColor(c)).FirstOrDefault(c => c is not null);
        var shine = glow?.Children.Select(c => theme.DrawingColor(c)).FirstOrDefault(c => c is not null);
        return new TextEffects
        {
            NoFill = own?.Name == "a:noFill",
            Fill = own?.Name switch { "a:solidFill" => theme.ColorIn(own) is { } c ? Of(c) : null, "a:gradFill" => Gradient(own, theme), _ => null },
            Line = lineColor is { } l && line?.Child("a:noFill") is null ? Frozen(new Pen(Of(l), width) { LineJoin = PenLineJoin.Round }) : null,
            Shadow = new Vector(Math.Cos(angle) * distance, Math.Sin(angle) * distance), ShadowFill = shade is { } s ? Of(s) : null,
            Glow = shine is { } g ? Frozen(new Pen(Of(g), 2 * Units.EmuToPt(glow!.Double("rad") ?? 0)) { LineJoin = PenLineJoin.Round }) : null,
            Reflection = (mirror?.Double("stA") ?? 0) / 100000,
        };
    }

    private static Brush? Gradient(XElem g, Theme theme)
    {
        var stops = new GradientStopCollection();
        foreach (var s in g.Child("a:gsLst")?.ChildrenNamed("a:gs") ?? [])
            if (s.Children.Count > 0 && theme.DrawingColor(s.Children[0]) is { } c) stops.Add(new GradientStop(Color.FromArgb(c.A, c.R, c.G, c.B), (s.Double("pos") ?? 0) / 100000));
        return stops.Count == 0 ? null : Frozen<Brush>(new LinearGradientBrush(stops, (g.Child("a:lin")?.Double("ang") ?? 5400000) / 60000));
    }

    public void Draw(DrawingContext dc, GlyphRun run, Brush ink, double size)
    {
        var letters = run.BuildGeometry();
        if (letters.IsEmpty()) return;
        if (Relief != 0)
        {
            var d = Math.Max(0.35, size / 36) * Relief;
            Moved(new Vector(-d, -d), Brushes.Gainsboro);
            Moved(new Vector(d, d), Brushes.Gray);
            dc.DrawGeometry(Brushes.White, null, letters);
            return;
        }
        if (Glow is not null) dc.DrawGeometry(null, Glow, letters);
        if (ShadowFill is not null) Moved(Shadow, ShadowFill);
        dc.DrawGeometry(NoFill ? null : Fill ?? ink, Line, letters);
        if (Reflection <= 0) return;
        // the letters once more, upside down under the baseline and fading out
        var y = run.BaselineOrigin.Y;
        dc.PushOpacityMask(Frozen(new LinearGradientBrush(Colors.Transparent, Colors.Black, 90)));
        dc.PushOpacity(Reflection);
        dc.PushTransform(new MatrixTransform(1, 0, 0, -1, 0, 2 * y));
        dc.DrawGeometry(NoFill ? null : Fill ?? ink, Line, letters);
        dc.Pop();
        dc.Pop();
        dc.Pop();

        void Moved(Vector by, Brush brush)
        {
            dc.PushTransform(new TranslateTransform(by.X, by.Y));
            dc.DrawGeometry(brush, NoFill ? null : Line is null ? null : Frozen(new Pen(brush, Line.Thickness)), letters);
            dc.Pop();
        }
    }

    private static SolidColorBrush Of(Rgba c) => Frozen(new SolidColorBrush(Color.FromArgb(c.A, c.R, c.G, c.B)));

    private static T Frozen<T>(T f) where T : Freezable
    {
        f.Freeze();
        return f;
    }

    [GeneratedRegex(@"<(/?)w14:")]
    private static partial Regex Element();

    [GeneratedRegex(@" w14:(\w+)=")]
    private static partial Regex Attribute();
}
