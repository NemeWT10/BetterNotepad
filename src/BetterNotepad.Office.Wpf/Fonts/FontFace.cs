using System.Buffers.Binary;
using System.Windows;
using System.Windows.Media;

namespace BetterNotepad.Office.Wpf.Fonts;

/// <summary>
/// One font file of a family with the metrics Office lays text out with. Widths are design widths (unhinted, no kerning unless
/// asked for), all measures are fractions of the font size. Safe to read from any thread.
/// </summary>
public sealed class FontFace
{
    /// <summary>Glyphs by character, 256 at a time as they are needed: a document uses two or three of these pages.</summary>
    private readonly ushort[]?[] _glyphOf = new ushort[256][];
    private readonly float[] _advance;
    private readonly Lock _lock = new();
    private readonly bool _symbol;
    private Dictionary<uint, short>? _kern;

    internal FontFace(GlyphTypeface face, string family, bool wantBold, bool wantItalic, bool substitute)
    {
        Glyphs = face;
        Family = family;
        IsSubstitute = substitute;
        SimulateBold = wantBold && face.Weight.ToOpenTypeWeight() < 600;
        SimulateItalic = wantItalic && face.Style == FontStyles.Normal;
        _symbol = face.Symbol;
        _advance = new float[face.GlyphCount];
        Array.Fill(_advance, float.NaN);

        var file = new OpenTypeFile(face);
        double em = file.Table("head") is { Length: >= 54 } head ? BinaryPrimitives.ReadUInt16BigEndian(head[18..]) : 2048;
        // hints may change widths, and there is no table that says to what
        _hintedWidths = file.Table("head") is { Length: >= 54 } flags && (BinaryPrimitives.ReadUInt16BigEndian(flags[16..]) & 0x10) != 0 && file.Table("hdmx").IsEmpty && file.Table("LTSH").IsEmpty;
        double hAsc = face.Baseline, hDesc = face.Height - face.Baseline, gap = 0, winAsc = hAsc, winDesc = hDesc;
        if (file.Table("hhea") is { Length: >= 10 } hhea)
        {
            hAsc = BinaryPrimitives.ReadInt16BigEndian(hhea[4..]) / em;
            hDesc = -BinaryPrimitives.ReadInt16BigEndian(hhea[6..]) / em;
            gap = Math.Max(0, BinaryPrimitives.ReadInt16BigEndian(hhea[8..]) / em);
        }
        if (file.Table("OS/2") is { Length: >= 78 } os2)
        {
            winAsc = BinaryPrimitives.ReadUInt16BigEndian(os2[74..]) / em;
            winDesc = BinaryPrimitives.ReadUInt16BigEndian(os2[76..]) / em;
            UseTypoMetrics = (BinaryPrimitives.ReadUInt16BigEndian(os2[62..]) & 0x80) != 0;
            TypoAscent = BinaryPrimitives.ReadInt16BigEndian(os2[68..]) / em;
            TypoDescent = -BinaryPrimitives.ReadInt16BigEndian(os2[70..]) / em;
            TypoLineGap = Math.Max(0, BinaryPrimitives.ReadInt16BigEndian(os2[72..]) / em);
            AverageWidth = BinaryPrimitives.ReadInt16BigEndian(os2[2..]) / em;
            SubscriptSize = BinaryPrimitives.ReadInt16BigEndian(os2[12..]) / em;
            SubscriptOffset = BinaryPrimitives.ReadInt16BigEndian(os2[16..]) / em;
            SuperscriptOffset = BinaryPrimitives.ReadInt16BigEndian(os2[24..]) / em;
            StrikeSize = BinaryPrimitives.ReadInt16BigEndian(os2[26..]) / em;
            IsEastAsian = os2.Length >= 86 && (BinaryPrimitives.ReadUInt32BigEndian(os2[78..]) & 0x003E0000) != 0;
            StrikePosition = BinaryPrimitives.ReadInt16BigEndian(os2[28..]) / em;
        }
        if (UseTypoMetrics)
        {
            Ascent = TypoAscent;
            Descent = TypoDescent;
            LineGap = TypoLineGap;
        }
        else
        {
            // GDI's rule: the window metrics, plus what is left of the hhea line gap
            Ascent = winAsc;
            Descent = winDesc;
            LineGap = Math.Max(0, gap - (winAsc + winDesc - (hAsc + hDesc)));
        }
        UnderlinePosition = -face.UnderlinePosition;
        UnderlineSize = face.UnderlineThickness;
        MaxDigitWidth = Enumerable.Range('0', 10).Max(c => Advance(GlyphOf(c)));
    }

    public GlyphTypeface Glyphs { get; }

    /// <summary>The family asked for (not the one found, when it is a substitute).</summary>
    public string Family { get; }

    /// <summary>The family is not on this computer; another one stands in.</summary>
    public bool IsSubstitute { get; }

    public bool SimulateBold { get; }
    public bool SimulateItalic { get; }

    /// <summary>For <see cref="GlyphRun"/>'s typeface when the family has no bold / italic of its own.</summary>
    public StyleSimulations Simulations => (SimulateBold ? StyleSimulations.BoldSimulation : 0) | (SimulateItalic ? StyleSimulations.ItalicSimulation : 0);

    private GlyphTypeface? _drawn;

    /// <summary>The typeface to draw glyphs with: the file itself, or with bold / italic imitated when the family has none.</summary>
    public GlyphTypeface Drawn
    {
        get
        {
            if (_drawn is { } d) return d;
            if (Simulations == StyleSimulations.None) return _drawn = Glyphs;
            return _drawn = new GlyphTypeface(Glyphs.FontUri, Simulations);
        }
    }

    /// <summary>Single line spacing = Ascent + Descent + LineGap.</summary>
    public double Ascent { get; }
    public double Descent { get; }
    public double LineGap { get; }
    public double LineHeight => Ascent + Descent + LineGap;
    public bool UseTypoMetrics { get; }
    public double TypoAscent { get; }
    public double TypoDescent { get; }
    public double TypoLineGap { get; }
    public double AverageWidth { get; }
    /// <summary>Made for Chinese, Japanese or Korean (code pages in OS/2): Word gives its lines more room.</summary>
    public bool IsEastAsian { get; }
    public double SubscriptSize { get; }
    /// <summary>How far the font wants subscript below and superscript above the baseline (both positive).</summary>
    public double SubscriptOffset { get; } = 0.14;
    public double SuperscriptOffset { get; } = 0.45;
    /// <summary>Below the baseline (positive).</summary>
    public double UnderlinePosition { get; }
    public double UnderlineSize { get; }
    /// <summary>Above the baseline (positive).</summary>
    public double StrikePosition { get; }
    public double StrikeSize { get; }
    /// <summary>The widest of 0…9: Excel's unit of column width.</summary>
    public double MaxDigitWidth { get; }

    /// <summary>The glyph of a code point, 0 when the font has none.</summary>
    public ushort GlyphOf(int codePoint)
    {
        if (codePoint > 0xFFFF) return Glyphs.CharacterToGlyphMap.TryGetValue(codePoint, out var far) ? far : (ushort)0;
        return (Volatile.Read(ref _glyphOf[codePoint >> 8]) ?? LoadPage(codePoint >> 8))[codePoint & 0xFF];
    }

    /// <summary>Width of a glyph as a fraction of the font size.</summary>
    public double Advance(ushort glyph)
    {
        if (glyph >= _advance.Length) return 0;
        var a = _advance[glyph];
        if (!float.IsNaN(a)) return a;
        lock (_lock) return _advance[glyph] = Glyphs.AdvanceWidths.TryGetValue(glyph, out var w) ? (float)w : 0;
    }

    private readonly bool _hintedWidths;
    private GlyphTypeface? _plain;

    /// <summary>
    /// The width PowerPoint gives a letter. It is <see cref="Advance"/>, but bold imitated for a family that has none takes no more room than
    /// the plain letter; in fonts whose hints may change widths it even takes a little less. Measured on 32 fonts, right for 31.
    /// </summary>
    public double AdvanceOnSlides(ushort glyph)
    {
        const double less = 0.9814;
        var widened = (Glyphs.StyleSimulations & StyleSimulations.BoldSimulation) != 0;
        if (!widened && !SimulateBold) return Advance(glyph);
        if (!widened) return Advance(glyph) * (_hintedWidths ? less : 1);
        var plain = _plain ??= new GlyphTypeface(Glyphs.FontUri);
        return (plain.AdvanceWidths.TryGetValue(glyph, out var w) ? w : 0) * (_hintedWidths ? less : 1);
    }

    private PairKerning? _pairs;
    private volatile bool _pairsKnown;

    private PairKerning? Pairs
    {
        get
        {
            if (_pairsKnown) return _pairs;
            _pairs = PairKerning.Load(new OpenTypeFile(Glyphs));
            _pairsKnown = true;
            return _pairs;
        }
    }

    /// <summary>Letters are kerned with the spaces around them too: only with pairs from GPOS, never with the old table.</summary>
    public bool KernsSpaces(bool openType) => Pairs is { } p && (openType || p.IsLatin);

    /// <summary>
    /// Correction between two glyphs (Word uses it only when kerning is switched on): from the font's GPOS table when it has pairs
    /// there, else from the old "kern" table — except for text with OpenType features, for which the old table does not count.
    /// </summary>
    public double Kern(ushort left, ushort right, bool openType = false)
    {
        if (Pairs is { } p && (openType || p.IsLatin)) return p.Of(left, right);
        return openType ? 0 : KernOld(left, right);
    }

    /// <summary>The same from the old "kern" table alone, as programs that know nothing of OpenType features have it (PowerPoint).</summary>
    public double KernOld(ushort left, ushort right) => (_kern ??= LoadKern()).TryGetValue((uint)left << 16 | right, out var v) ? v / 65536.0 * 4 : 0;

    private Ligatures? _ligatures;

    /// <summary>The standard ligature the glyphs begin with ("fi"): how many of them it stands for, 0 = none.</summary>
    public int Ligature(ReadOnlySpan<ushort> glyphs, out ushort ligature) => (_ligatures ??= Ligatures.Load(new OpenTypeFile(Glyphs))).Match(glyphs, out ligature);

    private Ligatures? _compositions;

    /// <summary>The glyph a sequence of others is put together to by every text ("ccmp"): emoji of several characters.</summary>
    public int Compose(ReadOnlySpan<ushort> glyphs, out ushort whole) => (_compositions ??= Ligatures.Load(new OpenTypeFile(Glyphs), "ccmp")).Match(glyphs, out whole);

    private ColorGlyphs? _colors;
    private volatile bool _colorsKnown;

    /// <summary>A glyph as a colored picture for a font size of one, its origin at (0, 0); null when the font has only its outline.</summary>
    public DrawingGroup? ColorGlyph(ushort glyph)
    {
        if (!_colorsKnown)
        {
            _colors = ColorGlyphs.Load(new OpenTypeFile(Glyphs));
            _colorsKnown = true;
        }
        return _colors?.Of(Glyphs, glyph);
    }

    private ushort[] LoadPage(int page)
    {
        lock (_lock)
        {
            if (_glyphOf[page] is { } known) return known;
            var glyphs = new ushort[256];
            var map = Glyphs.CharacterToGlyphMap;
            for (var c = page << 8; c < (page + 1) << 8; c++)
            {
                if (map.TryGetValue(c, out var g)) glyphs[c & 0xFF] = g;
                // symbol fonts live at F000…F0FF; documents use both forms
                else if (_symbol && (c < 0x100 && map.TryGetValue(0xF000 + c, out g) || c is >= 0xF000 and <= 0xF0FF && map.TryGetValue(c - 0xF000, out g))) glyphs[c & 0xFF] = g;
            }
            Volatile.Write(ref _glyphOf[page], glyphs);
            return glyphs;
        }
    }

    private Dictionary<uint, short> LoadKern()
    {
        var d = new Dictionary<uint, short>();
        var file = new OpenTypeFile(Glyphs);
        var t = file.Table("kern");
        double em = file.Table("head") is { Length: >= 54 } head ? BinaryPrimitives.ReadUInt16BigEndian(head[18..]) : 2048;
        if (t.Length < 18 || BinaryPrimitives.ReadUInt16BigEndian(t) != 0) return d;
        int tables = BinaryPrimitives.ReadUInt16BigEndian(t[2..]), at = 4;
        for (var i = 0; i < tables && at + 14 <= t.Length; i++)
        {
            int length = BinaryPrimitives.ReadUInt16BigEndian(t[(at + 2)..]), coverage = BinaryPrimitives.ReadUInt16BigEndian(t[(at + 4)..]);
            if ((coverage & 0xFF01) == 1)
            {
                int pairs = BinaryPrimitives.ReadUInt16BigEndian(t[(at + 6)..]);
                for (var p = 0; p < pairs && at + 14 + 6 * p + 6 <= t.Length; p++)
                {
                    var e = t[(at + 14 + 6 * p)..];
                    d[BinaryPrimitives.ReadUInt32BigEndian(e)] = (short)Math.Clamp(BinaryPrimitives.ReadInt16BigEndian(e[4..]) / em * 16384, short.MinValue, short.MaxValue);
                }
            }
            at += Math.Max(length, 6);
        }
        return d;
    }
}
