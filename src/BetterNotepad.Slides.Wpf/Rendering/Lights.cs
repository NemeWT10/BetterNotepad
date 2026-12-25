using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Slides.Wpf.Rendering;

/// <summary>
/// The light of a scene (a:lightRig) on a surface (prstMaterial): a few lamps far away, each with a highlight halfway between the lamp and the
/// viewer. The lamps stand before the shape however the camera is turned: that moves only the highlights. Lamps, highlights and materials were measured on discs of PowerPoint with edges of known slope, to about two of 255 steps.
/// </summary>
internal sealed class Lights
{
    /// <summary>A direction as degrees away from the viewer and clockwise from "above", and how much red, green and blue comes from there.</summary>
    private readonly record struct Lamp(double Tilt, double Azimuth, double Red, double Green, double Blue)
    {
        public Lamp(double tilt, double azimuth, double all) : this(tilt, azimuth, all, all, all)
        {
        }
    }

    /// <param name="Ambient">What comes from everywhere: one number or red, green and blue.</param>
    /// <param name="Shines">Highlights on the usual material, where they are seen from straight ahead.</param>
    private sealed record Rig(double[] Ambient, Lamp[] Lamps, Lamp[] Shines);

    /// <param name="Diffuse">Share of the lamps' light a surface gives back in its own color, <paramref name="Ambient"/> that of all sides.</param>
    /// <param name="Shine">Highlights against those of the usual material, <paramref name="Power"/> how small they are.</param>
    private readonly record struct Material(double Diffuse, double Ambient, double Shine, double Power);

    private static readonly Dictionary<string, Rig> Rigs = new(StringComparer.Ordinal)
    {
        ["threePt"] = new([0.018], [new(45.1, 338.1, 1.12), new(61.9, 165.7, 0.475), new(141.8, 205.2, 1.05)], [new(22.55, 338.1, 0.358), new(30.95, 165.7, 0.152), new(70.9, 205.2, 0.336)]),
        ["twoPt"] = new([0.242], [new(68.5, 14.9, 0.296), new(41.7, 218.1, 0.842)], [new(34.25, 14.9, 0.092), new(20.85, 218.1, 0.261)]),
        ["balanced"] = new([0.129], [new(88.3, 20.2, 1.026), new(42.1, 218.2, 1.046), new(129.5, 97.5, 0.517)], [new(44.15, 20.2, 0.318), new(21.05, 218.2, 0.324), new(64.75, 97.5, 0.16)]),
        ["soft"] = new([0.612], [new(80.7, 359.9, 0.066), new(36, 13.9, 0.414), new(83.3, 91.1, 0.069)], [new(23.8, 19.3, 0.248)]),
        ["harsh"] = new([0.269], [new(71.8, 225.4, 0.884), new(71.1, 308.1, 0.891)], [new(35.9, 225.4, 0.274), new(35.55, 308.1, 0.276)]),
        ["flood"] = new([0.116], [new(65.5, 8.2, 0.554), new(80.8, 283.1, 1.114), new(71.9, 233.2, 1.078)], [new(32.75, 8.2, 0.172), new(40.4, 283.1, 0.345), new(35.95, 233.2, 0.334)]),
        ["contrasting"] = new([0.993], [], [new(45.6, 89.7, 0.294), new(45.7, 270.2, 0.293)]),
        ["morning"] = new([0], [new(66.3, 222.5, 0.916, 0.877, 0.888), new(100.3, 48.4, 0.636, 0.584, 0.527), new(32.5, 122.8, 0.416, 0.399, 0.33), new(80, 259.1, 0.891, 0.867, 0.74)], [new(50.9, 67.2, 0.195, 0.181, 0.155), new(50.9, 91.7, 0.184, 0.17, 0.145), new(40.6, 229.3, 0.255, 0.236, 0.191)]),
        ["sunrise"] = new([0], [new(79, 228.7, 0.656, 0.621, 0.521), new(66, 221.7, 0.815, 0.7, 0.628), new(32.4, 300.7, 0.461, 0.459, 0.369), new(100, 78.9, 1.505, 1.314, 0.991)], [new(40.4, 240.9, 0.126, 0.118, 0.099), new(40.2, 217.9, 0.13, 0.126, 0.105)]),
        ["sunset"] = new([0], [new(78.8, 227.6, 0.561, 0.028, 0.101), new(32.7, 245.1, 0.535, 0.52, 0.372), new(100, 62.6, 0.872, 0.797, 0.473), new(66, 222.1, 0.74, 0.616, 0.478)], [new(40.8, 229.6, 0.262, 0.052, 0.051)]),
        ["chilly"] = new([0.083, 0.077, 0.073], [new(77, 231.5, 0.605, 0.613, 0.6), new(67.3, 222.4, 0.936, 0.934, 1.079), new(89.4, 53.5, 0.165, 0.197, 0.217), new(34.6, 21.1, 0.498, 0.503, 0.51)], [new(51.1, 53.9, 0.121, 0.134, 0.144), new(40.5, 229, 0.084)]),
        ["freezing"] = new([0], [new(99.8, 79.2, 0.964, 1.18, 1.35), new(79.3, 228.6, 0.519, 0.537, 0.637), new(66.2, 222.1, 0.654, 0.658, 0.916), new(32.8, 302.4, 0.364, 0.456, 0.459)], [new(50.9, 66.4, 0.202, 0.247, 0.285), new(51, 91.1, 0.2, 0.246, 0.28), new(40.3, 229.2, 0.164, 0.175, 0.241)]),
        ["flat"] = new([0.993], [], [new(66, 86.8, 1.546, 1.567, 1.569), new(41.1, 231.5, 1.049), new(38.4, 349.9, 0.24)]),
        ["glow"] = new([0.994], [new(90, 89.4, 0.697), new(90.1, 270.3, 0.994)], [new(45.6, 101.8, 0.14), new(45.7, 76.9, 0.134), new(50.1, 270.1, 1.102)]),
        ["brightRoom"] = new([0.993], [new(100.3, 30, 0.223), new(91.3, 273.3, 1.217), new(95.3, 164.1, 0.303), new(93.3, 84.7, 0.612)], [new(29.1, 193.3, 0.306)]),
        ["legacyFlat3"] = new([0.584], [new(100.3, 91.7, 0.227), new(77.3, 268.9, 0.351), new(32.2, 83.2, 0.121)], [new(40, 282.6, 0.108), new(39.9, 259.6, 0.119)]),
        ["legacyFlat1"] = new([0.596], [new(0, 159.9, 0.856)], [new(0, 130.3, 0.173)]),
        ["legacyNormal3"] = new([0.327], [new(78, 271.2, 0.433), new(100.3, 87.7, 0.239), new(34.5, 260.4, 0.1)], [new(40, 258.6, 0.126), new(39.9, 281.5, 0.13)]),
        ["legacyNormal1"] = new([0.325], [new(0, 227.2, 0.86)], [new(0, 43.3, 0.202)]),
        ["legacyHarsh3"] = new([0.057], [new(78.7, 89.6, 0.187), new(79.3, 269.7, 0.796)], [new(39.35, 89.6, 0.058), new(39.65, 269.7, 0.247)]),
    };

    private static readonly Dictionary<string, Material> Materials = new(StringComparer.Ordinal)
    {
        ["warmMatte"] = new(0.96, 0.034, 1, 35), ["matte"] = new(1, 0, 0, 35), ["legacyMatte"] = new(1, 0, 0, 35), ["plastic"] = new(0.95, 0.039, 1.97, 49), ["metal"] = new(0.87, 0.119, 4.1, 50),
        ["dkEdge"] = new(1.13, -0.138, 3.4, 139), ["softEdge"] = new(0.93, 0.078, 3.1, 132), ["flat"] = new(0.05, 0.943, 2.4, 170), ["softmetal"] = new(0.95, 0.06, 2.3, 35), ["legacyPlastic"] = new(1, 0.002, 3.15, 32),
        ["legacyMetal"] = new(0.77, -0.048, 1.3, 43),
    };

    private readonly double[] _ambient;
    private readonly (double X, double Y, double Z, Lamp Lamp)[] _lamps, _shines;
    private readonly Material _material;

    private Lights(Rig rig, double turn, Material material)
    {
        _material = material;
        _ambient = rig.Ambient.Length == 3 ? rig.Ambient : [rig.Ambient[0], rig.Ambient[0], rig.Ambient[0]];
        _lamps = [.. rig.Lamps.Select(Turned)];
        // a highlight halfway to the viewer comes from a lamp twice as far away from them
        _shines = [.. rig.Shines.Select(static s => s with { Tilt = s.Tilt * 2 }).Select(Turned)];

        (double, double, double, Lamp) Turned(Lamp l)
        {
            double t = l.Tilt * Math.PI / 180, a = (l.Azimuth + turn) * Math.PI / 180;
            return (Math.Sin(t) * Math.Sin(a), -Math.Sin(t) * Math.Cos(a), Math.Cos(t), l);
        }
    }

    public static Lights Of(XElem? scene, XElem? depth)
    {
        var rig = scene?.Child("a:lightRig");
        var name = rig?["rig"] ?? "threePt";
        // both the side the light comes from and its own rotation turn it clockwise
        var turn = rig?["dir"] switch { "tr" => 45, "r" => 90, "br" => 135, "b" => 180, "bl" => 225, "l" => 270, "tl" => 315, _ => 0 } + (rig?.Child("a:rot")?.Double("rev") ?? 0) / 60000;
        // the old ones come in fours that differ little in what was measured of them
        if (name.StartsWith("legacy", StringComparison.Ordinal) && !Rigs.ContainsKey(name)) name = name.EndsWith('1') ? "legacyNormal1" : name[..^1] + "3";
        return new Lights(Rigs.GetValueOrDefault(name) ?? Rigs["threePt"], turn, Materials.GetValueOrDefault(depth?["prstMaterial"] ?? "warmMatte", Materials["warmMatte"]));
    }

    /// <summary>What a surface shows: its color times <c>Own</c> plus <c>White</c> (1 = full).</summary>
    /// <param name="right">Where the surface looks: right, down, and out of the face of the shape.</param>
    /// <param name="viewer">Where the viewer is, in the same measures.</param>
    public ((double Red, double Green, double Blue) Own, (double Red, double Green, double Blue) White) At(double right, double down, double outwards, (double Right, double Down, double Out) viewer)
    {
        double r = 0, g = 0, b = 0, wr = 0, wg = 0, wb = 0;
        foreach (var (x, y, z, l) in _lamps)
            if (x * right + y * down + z * outwards is > 0 and var share) (r, g, b) = (r + share * l.Red, g + share * l.Green, b + share * l.Blue);
        if (_material.Shine > 0)
            foreach (var (x, y, z, l) in _shines)
            {
                double hx = x + viewer.Right, hy = y + viewer.Down, hz = z + viewer.Out, length = Math.Sqrt(hx * hx + hy * hy + hz * hz);
                if (length > 1e-6 && (hx * right + hy * down + hz * outwards) / length is > 0.5 and var near)
                {
                    var share = Math.Pow(near, _material.Power) * _material.Shine;
                    (wr, wg, wb) = (wr + share * l.Red, wg + share * l.Green, wb + share * l.Blue);
                }
            }
        return ((One(_ambient[0], r), One(_ambient[1], g), One(_ambient[2], b)), (wr, wg, wb));

        // light from all sides counts like that of lamps; what the material adds is its own
        double One(double ambient, double lamps) => Math.Max(0, (ambient + lamps) * _material.Diffuse + _material.Ambient);
    }

    /// <summary>A color on such a surface.</summary>
    public Rgba Lit(Rgba c, double right, double down, double outwards, (double Right, double Down, double Out) viewer)
    {
        var (own, white) = At(right, down, outwards, viewer);
        return Rgba.From(c.A, One(c.R, own.Red, white.Red), One(c.G, own.Green, white.Green), One(c.B, own.Blue, white.Blue));

        static byte One(byte v, double k, double w) => (byte)Math.Clamp(Math.Round(v * k + 255 * w), 0, 255);
    }
}
