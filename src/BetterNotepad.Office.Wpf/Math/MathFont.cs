using System.Buffers.Binary;
using System.Collections.Concurrent;
using BetterNotepad.Office.Wpf.Fonts;

namespace BetterNotepad.Office.Wpf.Equations;

/// <summary>
/// A font with an OpenType MATH table (Cambria Math): the constants equations are laid out with, corrections and attachment
/// points of glyphs, taller and wider forms of brackets, roots and operators. All measures are fractions of the font size.
/// </summary>
internal sealed class MathFont
{
    private static readonly ConcurrentDictionary<string, MathFont> Fonts = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The font of a document's equations; one without a MATH table gives Cambria Math.</summary>
    public static MathFont Get(string family)
    {
        var f = Fonts.GetOrAdd(family, static n => new MathFont(FontLibrary.Get(n)));
        return f.HasMath || family == "Cambria Math" ? f : Get("Cambria Math");
    }

    private static readonly ConcurrentDictionary<FontFace, MathFont> Texts = new();

    /// <summary>Glyph boxes of an ordinary font (normal text in an equation, characters the math font does not have).</summary>
    public static MathFont Of(FontFace face) => Texts.GetOrAdd(face, static f => new MathFont(f));

    /// <summary>Forgets the loaded fonts (the last Office tab was closed).</summary>
    public static void Trim()
    {
        Fonts.Clear();
        Texts.Clear();
    }

    private readonly double _em = 2048;
    private readonly short[] _boxes; // left, bottom, right, top of every glyph
    private readonly Dictionary<ushort, float> _italic = [], _accent = [];
    private readonly HashSet<ushort> _extended = [];
    private readonly Dictionary<ushort, Kern?[]> _kern = [];
    private readonly Dictionary<ushort, Stretch> _vertical = [], _horizontal = [];
    private readonly Dictionary<ushort, (ushort First, ushort Second)> _script = [];
    private readonly Dictionary<ushort, ushort> _dotless = [], _flat = [];

    /// <summary>One corner of a glyph: how far scripts may move in, by height.</summary>
    private sealed record Kern(float[] Heights, float[] Values)
    {
        public double At(double height)
        {
            var i = 0;
            while (i < Heights.Length && height >= Heights[i]) i++;
            return Values[i];
        }
    }

    /// <summary>A piece of a glyph assembled to any size.</summary>
    public readonly record struct Part(ushort Glyph, double StartConnector, double EndConnector, double Advance, bool Extender);

    /// <summary>The bigger forms of a glyph, smallest first, and the pieces it can be assembled from.</summary>
    public sealed record Stretch((ushort Glyph, double Size)[] Variants, Part[] Parts);

    public FontFace Face { get; }
    public bool HasMath { get; }
    public double MinConnectorOverlap { get; }

    private readonly double[] _constants = new double[56];

    private double C(int index) => _constants[index];

    // the order of the MathConstants table
    public double ScriptScale { get; } = 0.73;
    public double ScriptScriptScale { get; } = 0.6;
    public double DelimitedSubFormulaMinHeight { get; } = 1.465;
    public double DisplayOperatorMinHeight { get; } = 1.22;
    public double MathLeading => C(0);
    public double AxisHeight => C(1);
    public double AccentBaseHeight => C(2);
    public double FlattenedAccentBaseHeight => C(3);
    public double SubscriptShiftDown => C(4);
    public double SubscriptTopMax => C(5);
    public double SubscriptBaselineDropMin => C(6);
    public double SuperscriptShiftUp => C(7);
    public double SuperscriptShiftUpCramped => C(8);
    public double SuperscriptBottomMin => C(9);
    public double SuperscriptBaselineDropMax => C(10);
    public double SubSuperscriptGapMin => C(11);
    public double SuperscriptBottomMaxWithSubscript => C(12);
    public double SpaceAfterScript => C(13);
    public double UpperLimitGapMin => C(14);
    public double UpperLimitBaselineRiseMin => C(15);
    public double LowerLimitGapMin => C(16);
    public double LowerLimitBaselineDropMin => C(17);
    public double StackTopShiftUp => C(18);
    public double StackTopDisplayStyleShiftUp => C(19);
    public double StackBottomShiftDown => C(20);
    public double StackBottomDisplayStyleShiftDown => C(21);
    public double StackGapMin => C(22);
    public double StackDisplayStyleGapMin => C(23);
    public double StretchStackTopShiftUp => C(24);
    public double StretchStackBottomShiftDown => C(25);
    public double StretchStackGapAboveMin => C(26);
    public double StretchStackGapBelowMin => C(27);
    public double FractionNumeratorShiftUp => C(28);
    public double FractionNumeratorDisplayStyleShiftUp => C(29);
    public double FractionDenominatorShiftDown => C(30);
    public double FractionDenominatorDisplayStyleShiftDown => C(31);
    public double FractionNumeratorGapMin => C(32);
    public double FractionNumDisplayStyleGapMin => C(33);
    public double FractionRuleThickness => C(34);
    public double FractionDenominatorGapMin => C(35);
    public double FractionDenomDisplayStyleGapMin => C(36);
    public double SkewedFractionHorizontalGap => C(37);
    public double SkewedFractionVerticalGap => C(38);
    public double OverbarVerticalGap => C(39);
    public double OverbarRuleThickness => C(40);
    public double OverbarExtraAscender => C(41);
    public double UnderbarVerticalGap => C(42);
    public double UnderbarRuleThickness => C(43);
    public double UnderbarExtraDescender => C(44);
    public double RadicalVerticalGap => C(45);
    public double RadicalDisplayStyleVerticalGap => C(46);
    public double RadicalRuleThickness => C(47);
    public double RadicalExtraAscender => C(48);
    public double RadicalKernBeforeDegree => C(49);
    public double RadicalKernAfterDegree => C(50);
    public double RadicalDegreeBottomRaise { get; } = 0.65;

    /// <summary>What Cambria Math says (design units of 2048): used when a font has no table.</summary>
    private static readonly short[] Standard =
    [
        300, 585, 976, 1250, 418, 760, 320, 750, 615, 239, 460, 300, 765, 85, 133, 500, 133, 1240, 940, 1550, 770, 1370, 400, 660, 1600, 1180, 133, 133, 1200, 1550, 1030, 1370, 133, 260, 133, 133, 260,
        800, 133, 345, 133, 133, 345, 133, 133, 166, 345, 133, 133, 133, -640,
    ];

    private MathFont(FontFace face)
    {
        Face = face;
        var file = new OpenTypeFile(face.Glyphs);
        if (file.Table("head") is { Length: >= 54 } head) _em = U16(head, 18);
        _boxes = Boxes(file, face.Glyphs.GlyphCount);
        for (var i = 0; i < Standard.Length; i++) _constants[i] = Standard[i] / 2048.0;
        ReadSubstitutions(file.Table("GSUB"));
        var math = file.Table("MATH");
        if (math.Length < 10) return;
        HasMath = true;
        var c = math[U16(math, 4)..];
        ScriptScale = I16(c, 0) / 100.0;
        ScriptScriptScale = I16(c, 2) / 100.0;
        DelimitedSubFormulaMinHeight = U16(c, 4) / _em;
        DisplayOperatorMinHeight = U16(c, 6) / _em;
        for (var i = 0; i < Standard.Length; i++) _constants[i] = I16(c, 8 + 4 * i) / _em;
        RadicalDegreeBottomRaise = I16(c, 8 + 4 * Standard.Length) / 100.0;

        var info = math[U16(math, 6)..];
        ReadValues(info, U16(info, 0), _italic);
        ReadValues(info, U16(info, 2), _accent);
        if (U16(info, 4) is > 0 and var ext)
            foreach (var g in Coverage(info[ext..])) _extended.Add(g);
        if (U16(info, 6) is > 0 and var kern) ReadKerns(info[kern..]);

        var v = math[U16(math, 8)..];
        MinConnectorOverlap = U16(v, 0) / _em;
        int vertical = U16(v, 6), horizontal = U16(v, 8);
        ReadStretch(v, U16(v, 2), vertical, 10, _vertical);
        ReadStretch(v, U16(v, 4), horizontal, 10 + 2 * vertical, _horizontal);
    }

    // ───────────── glyphs ─────────────

    /// <summary>The ink of a glyph around its origin: left, bottom, right, top (up is positive).</summary>
    public (double Left, double Bottom, double Right, double Top) Ink(ushort glyph)
    {
        var i = glyph * 4;
        if (i + 3 >= _boxes.Length) return default;
        return (_boxes[i] / _em, _boxes[i + 1] / _em, _boxes[i + 2] / _em, _boxes[i + 3] / _em);
    }

    public double Advance(ushort glyph) => Face.Advance(glyph);

    public double Italic(ushort glyph) => _italic.GetValueOrDefault(glyph);

    /// <summary>Where the middle of an accent goes; the middle of the glyph when the font does not say.</summary>
    public double AccentAt(ushort glyph)
    {
        if (_accent.TryGetValue(glyph, out var a)) return a;
        if (Advance(glyph) is > 0 and var w) return (w + Italic(glyph)) / 2;
        var ink = Ink(glyph);
        return (ink.Left + ink.Right) / 2;
    }

    public bool HasAccentPoint(ushort glyph) => _accent.ContainsKey(glyph);

    /// <summary>Tall operators whose scripts are placed by their box, not like those of a letter.</summary>
    public bool IsExtended(ushort glyph) => _extended.Contains(glyph);

    /// <summary>The form drawn for small sizes: 1 = script, 2 = script of a script.</summary>
    public ushort ForScript(ushort glyph, int level) => level <= 0 || !_script.TryGetValue(glyph, out var s) ? glyph : level == 1 ? s.First : s.Second;

    public ushort Dotless(ushort glyph) => _dotless.GetValueOrDefault(glyph, glyph);

    /// <summary>The flatter form of an accent over capitals.</summary>
    public ushort Flat(ushort glyph) => _flat.GetValueOrDefault(glyph, glyph);

    public Stretch? Vertical(ushort glyph) => _vertical.GetValueOrDefault(glyph);

    public Stretch? Horizontal(ushort glyph) => _horizontal.GetValueOrDefault(glyph);

    public enum Corner { TopRight, TopLeft, BottomRight, BottomLeft }

    /// <summary>How far a script moves towards a corner of a glyph at a height (mostly negative: closer).</summary>
    public double CutIn(ushort glyph, Corner corner, double height) => _kern.TryGetValue(glyph, out var k) && k[(int)corner] is { } c ? c.At(height) : 0;

    // ───────────── reading ─────────────

    private static ushort U16(ReadOnlySpan<byte> s, int at) => at + 2 <= s.Length ? BinaryPrimitives.ReadUInt16BigEndian(s[at..]) : (ushort)0;

    private static short I16(ReadOnlySpan<byte> s, int at) => (short)U16(s, at);

    private static uint U32(ReadOnlySpan<byte> s, int at) => at + 4 <= s.Length ? BinaryPrimitives.ReadUInt32BigEndian(s[at..]) : 0;

    private short[] Boxes(OpenTypeFile file, int count)
    {
        var boxes = new short[count * 4];
        ReadOnlySpan<byte> loca = file.Table("loca"), glyf = file.Table("glyf"), head = file.Table("head");
        if (loca.Length == 0 || glyf.Length == 0)
        {
            // PostScript outlines: WPF knows the ink from the bearings
            var g = Face.Glyphs;
            for (ushort i = 0; i < count; i++)
            {
                if (!g.AdvanceWidths.TryGetValue(i, out var w)) continue;
                double bottom = -g.DistancesFromHorizontalBaselineToBlackBoxBottom[i], height = g.AdvanceHeights[i] - g.TopSideBearings[i] - g.BottomSideBearings[i];
                boxes[i * 4] = (short)(g.LeftSideBearings[i] * _em);
                boxes[i * 4 + 1] = (short)(bottom * _em);
                boxes[i * 4 + 2] = (short)((w - g.RightSideBearings[i]) * _em);
                boxes[i * 4 + 3] = (short)((bottom + height) * _em);
            }
            return boxes;
        }
        var wide = I16(head, 50) != 0;
        for (var i = 0; i < count; i++)
        {
            long start = wide ? U32(loca, 4 * i) : 2 * U16(loca, 2 * i), end = wide ? U32(loca, 4 * i + 4) : 2 * U16(loca, 2 * i + 2);
            if (end <= start || start + 10 > glyf.Length) continue;
            for (var k = 0; k < 4; k++) boxes[i * 4 + k] = I16(glyf, (int)start + 2 + 2 * k);
        }
        return boxes;
    }

    private static List<ushort> Coverage(ReadOnlySpan<byte> s)
    {
        var list = new List<ushort>();
        int n = U16(s, 2);
        if (U16(s, 0) == 1)
        {
            for (var i = 0; i < n; i++) list.Add(U16(s, 4 + 2 * i));
        }
        else
        {
            for (var i = 0; i < n; i++)
                for (int g = U16(s, 4 + 6 * i), end = U16(s, 6 + 6 * i); g <= end; g++) list.Add((ushort)g);
        }
        return list;
    }

    private void ReadValues(ReadOnlySpan<byte> info, int at, Dictionary<ushort, float> to)
    {
        if (at == 0) return;
        var t = info[at..];
        var glyphs = Coverage(t[U16(t, 0)..]);
        for (var i = 0; i < glyphs.Count && i < U16(t, 2); i++) to[glyphs[i]] = (float)(I16(t, 4 + 4 * i) / _em);
    }

    private void ReadKerns(ReadOnlySpan<byte> t)
    {
        var glyphs = Coverage(t[U16(t, 0)..]);
        for (var i = 0; i < glyphs.Count && i < U16(t, 2); i++)
        {
            var corners = new Kern?[4];
            for (var c = 0; c < 4; c++)
            {
                int at = U16(t, 4 + 8 * i + 2 * c);
                if (at == 0) continue;
                var k = t[at..];
                int n = U16(k, 0);
                var heights = new float[n];
                var values = new float[n + 1];
                for (var h = 0; h < n; h++) heights[h] = (float)(I16(k, 2 + 4 * h) / _em);
                for (var h = 0; h <= n; h++) values[h] = (float)(I16(k, 2 + 4 * n + 4 * h) / _em);
                corners[c] = new Kern(heights, values);
            }
            _kern[glyphs[i]] = corners;
        }
    }

    private void ReadStretch(ReadOnlySpan<byte> v, int coverage, int count, int offsets, Dictionary<ushort, Stretch> to)
    {
        if (coverage == 0) return;
        var glyphs = Coverage(v[coverage..]);
        for (var i = 0; i < glyphs.Count && i < count; i++)
        {
            var c = v[U16(v, offsets + 2 * i)..];
            var variants = new (ushort, double)[U16(c, 2)];
            for (var k = 0; k < variants.Length; k++) variants[k] = (U16(c, 4 + 4 * k), U16(c, 6 + 4 * k) / _em);
            Part[] parts = [];
            if (U16(c, 0) is > 0 and var at)
            {
                var a = c[at..];
                parts = new Part[U16(a, 4)];
                for (var k = 0; k < parts.Length; k++)
                {
                    var p = a[(6 + 10 * k)..];
                    parts[k] = new Part(U16(p, 0), U16(p, 2) / _em, U16(p, 4) / _em, U16(p, 6) / _em, (U16(p, 8) & 1) != 0);
                }
            }
            to[glyphs[i]] = new Stretch(variants, parts);
        }
    }

    /// <summary>Glyph forms for small sizes, letters without dots, flat accents: the features ssty, dtls and flac.</summary>
    private void ReadSubstitutions(ReadOnlySpan<byte> t)
    {
        if (t.Length < 10) return;
        ReadOnlySpan<byte> features = t[U16(t, 6)..], lookups = t[U16(t, 8)..];
        var done = new HashSet<int>();
        for (var i = 0; i < U16(features, 0); i++)
        {
            var tag = System.Text.Encoding.ASCII.GetString(features.Slice(2 + 6 * i, 4));
            if (tag is not ("ssty" or "dtls" or "flac")) continue;
            var f = features[U16(features, 6 + 6 * i)..];
            for (var k = 0; k < U16(f, 2); k++)
            {
                int index = U16(f, 4 + 2 * k);
                if (!done.Add(index)) continue;
                var l = lookups[U16(lookups, 2 + 2 * index)..];
                for (var s = 0; s < U16(l, 4); s++)
                {
                    int type = U16(l, 0);
                    var sub = l[U16(l, 6 + 2 * s)..];
                    if (type == 7)
                    {
                        type = U16(sub, 2);
                        sub = sub[(int)U32(sub, 4)..];
                    }
                    ReadSubstitution(type, sub, tag);
                }
            }
        }
    }

    private void ReadSubstitution(int type, ReadOnlySpan<byte> s, string tag)
    {
        if (type is not (1 or 3)) return;
        var glyphs = Coverage(s[U16(s, 2)..]);
        for (var i = 0; i < glyphs.Count; i++)
        {
            ushort first, second;
            if (type == 1)
            {
                first = U16(s, 0) == 1 ? (ushort)(glyphs[i] + I16(s, 4)) : U16(s, 6 + 2 * i);
                second = first;
            }
            else
            {
                var a = s[U16(s, 6 + 2 * i)..];
                int n = U16(a, 0);
                if (n == 0) continue;
                first = U16(a, 2);
                second = n > 1 ? U16(a, 4) : first;
            }
            if (tag == "ssty") _script[glyphs[i]] = (first, second);
            else (tag == "dtls" ? _dotless : _flat)[glyphs[i]] = first;
        }
    }
}
