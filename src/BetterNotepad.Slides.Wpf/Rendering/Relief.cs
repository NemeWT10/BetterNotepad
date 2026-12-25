using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Slides.Wpf.Rendering;

/// <summary>The surface of a shape under the light of its scene (a:scene3d, a:sp3d): what its color becomes, and its rounded or slanted edge (a:bevelT). Points.</summary>
/// <param name="Kind">"circle", "angle", "softRound"…</param>
internal sealed record ReliefLook(string Kind, double Width, double Height, Lights Lights, Stage? Stage)
{
    /// <summary>A line around the outside (a:contourClr).</summary>
    public (Rgba Color, double Width)? Contour { get; init; }

    /// <summary>Glass and powder can be seen through.</summary>
    public double Opacity { get; init; } = 1;

    /// <summary>The colors before the light falls on them.</summary>
    public Fill Fill { get; init; } = Fill.None;

    public LineLook Line { get; init; } = LineLook.None;

    /// <param name="stage">Turned to the side the shape catches other light.</param>
    public static ReliefLook? Read(XElem? scene, XElem? depth, Stage? stage, Theme theme, Rgba? placeholder)
    {
        if (depth is null && scene is null) return null;
        (Rgba, double)? contour = depth?.Double("contourW") is > 0 and var c && theme.ColorIn(depth.Child("a:contourClr"), placeholder) is { } color ? (color, c / Units.EmuPerPoint) : null;
        // the wires of the old programs: only the outline is left
        var wires = depth?["prstMaterial"] == "legacyWireframe";
        if (wires) contour ??= (Rgba.From(255, 96, 96, 96), 0.5);
        var bevel = wires ? null : depth?.Child("a:bevelT");
        return new ReliefLook(bevel?["prst"] ?? "circle", bevel is null ? 0 : (bevel.Double("w") ?? 76200) / Units.EmuPerPoint, bevel is null ? 0 : (bevel.Double("h") ?? 76200) / Units.EmuPerPoint, Lights.Of(scene, depth), stage)
        {
            Contour = contour, Opacity = depth?["prstMaterial"] switch { "clear" => 0.12, "powder" => 0.3, "translucentPowder" => 0.5, "legacyWireframe" => 0, _ => 1 },
        };
    }

    /// <summary>A color of the face as the light shows it.</summary>
    public Rgba Lit(Rgba c)
    {
        var lit = Lights.Lit(c, 0, 0, 1, Stage?.Viewer ?? (0, 0, 1));
        return Opacity < 1 ? Rgba.From((byte)Math.Round(c.A * Opacity), lit.R, lit.G, lit.B) : lit;
    }

    public Fill Lit(Fill fill) => fill switch
    {
        SolidFill s => new SolidFill(Lit(s.Color)), GradientFill g => g with { Stops = [.. g.Stops.Select(s => (s.Position, Lit(s.Color)))] }, PatternFill p => p with { Foreground = Lit(p.Foreground), Background = Lit(p.Background) }, _ => fill,
    };

    /// <summary>How far the surface leans outwards (the sine of the angle; negative = inwards) from the rim to the inner end of the edge, in twelve steps, for an edge as high as wide. Read off PowerPoint's light and shade.</summary>
    private static readonly Dictionary<string, double[]> Leaning = new(StringComparer.Ordinal)
    {
        ["circle"] = [1, 0.92, 0.83, 0.75, 0.67, 0.58, 0.5, 0.42, 0.33, 0.25, 0.17, 0.08, 0], ["angle"] = [0.707, 0.707, 0.707, 0.707, 0.707, 0.707, 0.707, 0.707, 0.707, 0.707, 0.707, 0.707, 0.707],
        ["relaxedInset"] = [1, 0.92, 0.82, 0.7, 0.58, 0.45, -0.6, -0.8, -0.7, -0.55, -0.35, -0.15, 0], ["slope"] = [0.95, 0.93, 0.8, 0.4, 0, 0, -0.2, -0.4, 0.3, 0.5, 0.4, -0.3, 0],
        ["cross"] = [0.75, 0, 0, 0, 0, 0.45, 0.75, 0, 0, 0, 0, 0, 0], ["softRound"] = [0.95, 0.93, -0.75, -0.72, -0.7, -0.68, -0.6, -0.45, -0.35, -0.28, -0.2, -0.1, 0], ["convex"] = [0.7, 0.12, 0.22, 0.33, 0.45, 0.55, 0.65, 0.73, 0.8, 0.87, 0.94, 0.6, 0],
        ["coolSlant"] = [0.95, 0.94, 0.93, 0.9, 0.7, 0.45, 0.22, 0, 0, 0, 0, 0, 0], ["divot"] = [1, 0.93, 0.83, 0.7, 0.55, 0.4, 0.22, 0, 0, 0, 0.5, 0.3, 0], ["riblet"] = [1, 0.92, 0.84, 0.78, 0.72, 0.64, 0.45, 0.25, 0.1, 0, 0, 0.7, 0],
        ["hardEdge"] = [0.95, 0.95, 0.72, 0, 0, 0, 0, -0.15, -0.6, -0.4, -0.3, -0.12, 0], ["artDeco"] = [1, 0.75, 0.45, 0.2, 1, 0.88, 0.75, 0.62, 0.5, 0.37, 0.25, 0.12, 0],
    };

    /// <summary>The same as height for width at a share of the edge, with its real height.</summary>
    private double Slope(double t)
    {
        var table = Leaning.GetValueOrDefault(Kind) ?? Leaning["circle"];
        var at = Math.Clamp(t, 0, 1) * (table.Length - 1);
        var i = Math.Min((int)at, table.Length - 2);
        var lean = Math.Clamp(table[i] + (table[i + 1] - table[i]) * (at - i), -0.99, 0.99);
        return lean / Math.Sqrt(1 - lean * lean) * Height / Width;
    }

    /// <summary>The edge as the light shows it, to be laid over the shape. Made from how far each point is from the rim.</summary>
    /// <param name="map">What is covered, in the measures of the shape.</param>
    /// <param name="toPage">The light stands still when the shape is turned.</param>
    /// <param name="box">What gradients of the shape run over.</param>
    public BitmapSource Shade(AlphaMap map, Matrix toPage, Rect box)
    {
        var d = map.Distances();
        int w = map.Width, h = map.Height;
        var line = Line.Visible ? Line.Width : 0;
        Rgba? lineColor = line > 0 && Line.Fill is SolidFill { Color: { A: 255 } own } ? own : null;
        var colors = Opacity < 1 ? null : ColorsOf(Fill, box);
        // the lamps do not turn with the shape on the page, the viewer beside it does as little
        var viewer = Stage?.Viewer ?? (0, 0, 1);
        var beside = OnPage(viewer.Right, viewer.Down);
        viewer = (beside.X, beside.Y, viewer.Out);
        var (face, faceWhite) = Lights.At(0, 0, 1, viewer);
        return map.ToImage(i =>
        {
            var cover = map.Values[i];
            var depth = -d[i];
            if (cover <= 0 || depth >= Width) return default;
            int x = i % w, y = i / w;
            // where the rim is
            var away = new Vector(At(x + 2, y - 1) + 2 * At(x + 2, y) + At(x + 2, y + 1) - At(x - 2, y - 1) - 2 * At(x - 2, y) - At(x - 2, y + 1), At(x - 1, y + 2) + 2 * At(x, y + 2) + At(x + 1, y + 2) - At(x - 1, y - 2) - 2 * At(x, y - 2) - At(x + 1, y - 2));
            if (away.Length < 1e-6) return default;
            away.Normalize();
            var steep = Slope(Math.Clamp(depth / Width, 0, 1));
            var up = 1 / Math.Sqrt(1 + steep * steep);
            var rim = OnPage(away.X * steep * up, away.Y * steep * up);
            var (share, white) = Lights.At(rim.X, rim.Y, up, viewer);
            // the outline first, then what is inside
            var inside = Math.Clamp((depth - line) * map.Scale + 0.5, 0, 1);
            var filled = inside > 0 ? colors?.Invoke(new Point(map.Area.X + (x + 0.5) / map.Scale, map.Area.Y + (y + 0.5) / map.Scale)) : null;
            if ((inside <= 0 || filled is not null) && (inside >= 1 || lineColor is not null))
            {
                var (o, f) = (lineColor ?? filled!.Value, filled ?? lineColor!.Value);
                return (One(o.R, f.R, share.Red, white.Red), One(o.G, f.G, share.Green, white.Green), One(o.B, f.B, share.Blue, white.Blue), cover);

                float One(byte outer, byte inner, double part, double shine) => (float)Math.Clamp((outer + (inner - outer) * inside) / 255 * part + shine, 0, 1);
            }
            // over a picture or a pattern: darker first, the highlight over it
            double less = share.Green / Math.Max(face.Green, 0.01), shine = Math.Clamp(white.Green - faceWhite.Green + Math.Max(less - 1, 0) * 0.5, 0, 0.95), dark = Math.Clamp(1 - less, 0, 0.95), over = shine + dark * (1 - shine);
            var gray = over <= 0 ? 0f : (float)(shine / over);
            return (gray, gray, gray, (float)over * cover);
        });

        float At(int x, int y) => d[Math.Clamp(y, 0, h - 1) * w + Math.Clamp(x, 0, w - 1)];

        // turned and mirrored like the shape, but not stretched
        Vector OnPage(double right, double down)
        {
            var v = toPage.Transform(new Vector(right, down));
            return v.Length > 1e-9 ? v * (Math.Sqrt(right * right + down * down) / v.Length) : v;
        }
    }

    /// <summary>The color a fill has at a place; null when it is not that simple.</summary>
    private static Func<Point, Rgba?>? ColorsOf(Fill fill, Rect box)
    {
        if (fill is SolidFill { Color: { A: 255 } one }) return _ => one;
        if (fill is not GradientFill { Kind: GradientKind.Linear, Stops.Count: > 0 } g || g.Stops.Any(static s => s.Color.A < 255)) return null;
        var stops = Gradients.AsShown(g).Stops;
        double a = g.Angle * Math.PI / 180, dx = Math.Cos(a), dy = Math.Sin(a);
        if (g.Scaled)
        {
            (dx, dy) = (dx * box.Height, dy * box.Width);
            var length = Math.Sqrt(dx * dx + dy * dy);
            if (length > 0) (dx, dy) = (dx / length, dy / length);
        }
        var whole = Math.Max(Math.Abs(box.Width * dx) + Math.Abs(box.Height * dy), 1e-6);
        return p =>
        {
            var t = ((p.X - box.X - box.Width / 2) * dx + (p.Y - box.Y - box.Height / 2) * dy) / whole + 0.5;
            var i = 0;
            while (i < stops.Count && stops[i].Position < t) i++;
            if (i == 0) return stops[0].Color;
            if (i == stops.Count) return stops[^1].Color;
            var (from, to) = (stops[i - 1], stops[i]);
            var part = to.Position - from.Position is > 1e-9 and var way ? (t - from.Position) / way : 1;
            return Rgba.From(255, Mix(from.Color.R, to.Color.R), Mix(from.Color.G, to.Color.G), Mix(from.Color.B, to.Color.B));

            byte Mix(byte x, byte y) => (byte)Math.Round(x + (y - x) * part);
        };
    }
}
