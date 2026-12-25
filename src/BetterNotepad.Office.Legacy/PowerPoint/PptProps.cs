using System.Buffers.Binary;
using System.Globalization;
using BetterNotepad.Office.Legacy.Drawing;

namespace BetterNotepad.Office.Legacy.PowerPoint;

/// <summary>Reads a block of numbers one after another; past the end everything is zero.</summary>
internal struct PptReader(ReadOnlyMemory<byte> data)
{
    private readonly ReadOnlyMemory<byte> _data = data;

    public int At { get; set; }

    public readonly bool AtEnd => At >= _data.Length;

    public int U16()
    {
        var v = At + 2 <= _data.Length ? BinaryPrimitives.ReadUInt16LittleEndian(_data.Span[At..]) : 0;
        At += 2;
        return v;
    }

    public int I16() => (short)U16();

    public int I32()
    {
        var v = At + 4 <= _data.Length ? BinaryPrimitives.ReadInt32LittleEndian(_data.Span[At..]) : 0;
        At += 4;
        return v;
    }
}

/// <summary>The properties of a paragraph and of characters as the old format has them; null = inherited.</summary>
internal sealed class PptProps
{
    public const int NoColor = -1;

    public bool? Bullet, BulletHasFont, BulletHasColor, BulletHasSize, RightToLeft, BreakEastAsian, BreakLatin, Hanging, Bold, Italic, Underline, Shadow, Emboss;
    public int? BulletChar, BulletFont, BulletSize, BulletColor, Align, LineSpacing, Before, After, Left, First, DefaultTab, FontAlign, Font, EastAsianFont, SymbolFont, Size, Color, Position;

    /// <summary>Added in 2000: a picture as the bullet (its number), and numbering (kind, first number).</summary>
    public int? BulletPicture;
    public (int Kind, int Start)? Number;
    public bool? HasNumber;

    /// <summary>Tab stops: place and kind.</summary>
    public (int At, int Kind)[]? Tabs;

    /// <summary>Which of the properties added in 2000 belong to these characters.</summary>
    public int Added;

    public static PptProps Paragraph(ref PptReader r, PptProps? into = null)
    {
        var p = into ?? new PptProps();
        var mask = r.I32();
        bool Has(int bit) => (mask >> bit & 1) != 0;
        if ((mask & 0xF) != 0)
        {
            var v = r.U16();
            if (Has(0)) p.Bullet = (v & 1) != 0;
            if (Has(1)) p.BulletHasFont = (v & 2) != 0;
            if (Has(2)) p.BulletHasColor = (v & 4) != 0;
            if (Has(3)) p.BulletHasSize = (v & 8) != 0;
        }
        if (Has(7)) p.BulletChar = r.U16();
        if (Has(4)) p.BulletFont = r.U16();
        if (Has(6)) p.BulletSize = r.I16();
        if (Has(5)) p.BulletColor = r.I32();
        if (Has(11)) p.Align = r.U16();
        if (Has(12)) p.LineSpacing = r.I16();
        if (Has(13)) p.Before = r.I16();
        if (Has(14)) p.After = r.I16();
        if (Has(8)) p.Left = r.I16();
        if (Has(10)) p.First = r.I16();
        if (Has(15)) p.DefaultTab = r.I16();
        if (Has(20)) p.Tabs = TabsAt(ref r);
        if (Has(16)) p.FontAlign = r.U16();
        if ((mask & 0xE0000) != 0)
        {
            var v = r.U16();
            if (Has(17)) p.BreakEastAsian = (v & 1) != 0;
            if (Has(18)) p.BreakLatin = (v & 2) != 0;
            if (Has(19)) p.Hanging = (v & 4) != 0;
        }
        if (Has(21)) p.RightToLeft = r.U16() == 1;
        return p;
    }

    private static (int, int)[] TabsAt(ref PptReader r)
    {
        var tabs = new (int, int)[Math.Min(r.U16(), 256)];
        for (var i = 0; i < tabs.Length; i++) tabs[i] = (r.I16(), r.U16());
        return tabs;
    }

    public static PptProps Characters(ref PptReader r, PptProps? into = null)
    {
        var p = into ?? new PptProps();
        var mask = r.I32();
        bool Has(int bit) => (mask >> bit & 1) != 0;
        if ((mask & 0xFFFF) != 0)
        {
            var v = r.U16();
            if (Has(0)) p.Bold = (v & 1) != 0;
            if (Has(1)) p.Italic = (v & 2) != 0;
            if (Has(2)) p.Underline = (v & 4) != 0;
            if (Has(4)) p.Shadow = (v & 0x10) != 0;
            if (Has(9)) p.Emboss = (v & 0x200) != 0;
            p.Added = v >> 10 & 15;
        }
        if (Has(16)) p.Font = r.U16();
        if (Has(21)) p.EastAsianFont = r.U16();
        if (Has(22)) r.U16();
        if (Has(23)) p.SymbolFont = r.U16();
        if (Has(17)) p.Size = r.U16();
        if (Has(18)) p.Color = r.I32();
        if (Has(19)) p.Position = r.I16();
        return p;
    }

    /// <summary>What version 2000 added to a paragraph; behind it stand its additions to characters, which are passed over.</summary>
    public static PptProps Added9(ref PptReader r, bool special = true)
    {
        var p = new PptProps();
        var mask = r.I32();
        if ((mask & 0x800000) != 0) p.BulletPicture = r.U16() is var n && n == 0xFFFF ? null : n;
        if ((mask & 0x2000000) != 0) p.HasNumber = r.I16() != 0;
        if ((mask & 0x1000000) != 0) p.Number = (r.U16(), r.U16());
        if ((r.I32() & 0x100000) != 0) r.I32();
        if (special) Special(ref r);
        return p;
    }

    /// <summary>Spelling, language and so on of characters; only the language is kept (0 = none).</summary>
    public static int Special(ref PptReader r)
    {
        int mask = r.I32(), language = 0;
        if ((mask & 1) != 0) r.U16();
        if ((mask & 2) != 0) language = r.U16();
        if ((mask & 4) != 0) r.U16();
        if ((mask & 0x40) != 0) r.U16();
        if ((mask & 0x20) != 0) r.I32();
        if ((mask & 0x200) != 0) for (var n = Math.Clamp(r.I32(), 0, 4096); n > 0; n--) r.I32();
        return language;
    }

    /// <summary>Margins and tabs of the ruler over a text, for all paragraphs of a level.</summary>
    public static PptProps[] Ruler(EscherRecord ruler)
    {
        var levels = new PptProps[5];
        for (var i = 0; i < 5; i++) levels[i] = new PptProps();
        var r = new PptReader(ruler.Data);
        var mask = r.I32();
        if ((mask & 2) != 0) r.U16();
        if ((mask & 1) != 0)
        {
            var tab = r.I16();
            foreach (var l in levels) l.DefaultTab = tab;
        }
        if ((mask & 4) != 0)
        {
            var tabs = TabsAt(ref r);
            foreach (var l in levels) l.Tabs = tabs;
        }
        for (var i = 0; i < 5; i++)
        {
            if ((mask & 8 << i) != 0) levels[i].Left = r.I16();
            if ((mask & 0x100 << i) != 0) levels[i].First = r.I16();
        }
        return levels;
    }

    /// <summary>These properties, and where they say nothing, those of the other.</summary>
    public PptProps Over(PptProps? o) => o is null ? this : new PptProps
    {
        Bullet = Bullet ?? o.Bullet, BulletHasFont = BulletHasFont ?? o.BulletHasFont, BulletHasColor = BulletHasColor ?? o.BulletHasColor, BulletHasSize = BulletHasSize ?? o.BulletHasSize,
        RightToLeft = RightToLeft ?? o.RightToLeft, BreakEastAsian = BreakEastAsian ?? o.BreakEastAsian, BreakLatin = BreakLatin ?? o.BreakLatin, Hanging = Hanging ?? o.Hanging, Bold = Bold ?? o.Bold,
        Italic = Italic ?? o.Italic, Underline = Underline ?? o.Underline, Shadow = Shadow ?? o.Shadow, Emboss = Emboss ?? o.Emboss, BulletChar = BulletChar ?? o.BulletChar, BulletFont = BulletFont ?? o.BulletFont,
        BulletSize = BulletSize ?? o.BulletSize, BulletColor = BulletColor ?? o.BulletColor, Align = Align ?? o.Align, LineSpacing = LineSpacing ?? o.LineSpacing, Before = Before ?? o.Before, After = After ?? o.After,
        Left = Left ?? o.Left, First = First ?? o.First, DefaultTab = DefaultTab ?? o.DefaultTab, FontAlign = FontAlign ?? o.FontAlign, Font = Font ?? o.Font, EastAsianFont = EastAsianFont ?? o.EastAsianFont,
        SymbolFont = SymbolFont ?? o.SymbolFont, Size = Size ?? o.Size, Color = Color ?? o.Color, Position = Position ?? o.Position, Tabs = Tabs ?? o.Tabs, Added = Added,
        BulletPicture = BulletPicture ?? o.BulletPicture, HasNumber = HasNumber ?? o.HasNumber, Number = Number ?? o.Number,
    };
}

/// <summary>Five levels of text styles as a master has them for one type of text.</summary>
internal static class PptStyles
{
    /// <param name="below">The styles a derived type stands on (centered titles on titles, half bodies on bodies).</param>
    public static PptProps[] Read(EscherRecord? style, EscherRecord? added, PptProps[]? below)
    {
        var levels = new PptProps[5];
        var derived = style?.Instance >= 5;
        if (style is not null)
        {
            var r = new PptReader(style.Data);
            var count = Math.Min(r.U16(), 5);
            for (var i = 0; i < count && !r.AtEnd; i++)
            {
                var level = derived ? Math.Min(r.U16(), 4) : i;
                levels[level] = PptProps.Characters(ref r, PptProps.Paragraph(ref r));
            }
        }
        if (added is not null)
        {
            var r = new PptReader(added.Data);
            var count = Math.Min(r.U16(), 5);
            for (var i = 0; i < count && !r.AtEnd; i++)
            {
                var level = added.Instance >= 5 ? Math.Min(r.U16(), 4) : i;
                levels[level] = PptProps.Added9(ref r, special: false).Over(levels[level]);
            }
        }
        for (var i = 0; i < 5; i++)
        {
            // a level that says nothing is like the one above it, unless there is another type below
            var under = below?[i] ?? (i > 0 ? levels[i - 1] : null);
            levels[i] = (levels[i] ?? new PptProps()).Over(under);
        }
        return levels;
    }
}

/// <summary>Numbers as XML has them.</summary>
internal static class PptNumbers
{
    public static string S(this long v) => v.ToString(CultureInfo.InvariantCulture);

    public static string S(this int v) => v.ToString(CultureInfo.InvariantCulture);

    public static string S(this double v) => v.ToString("0.######", CultureInfo.InvariantCulture);
}
