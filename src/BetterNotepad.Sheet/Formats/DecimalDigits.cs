using System.Globalization;

namespace BetterNotepad.Sheet.Formats;

/// <summary>
/// The decimal digits of a number as Excel sees them: at most 15 significant ones, then rounded half up — so 1.005 with two
/// decimals is 1.01, which rounding the binary value would not give. Value = 0.d₁d₂d₃… × 10^Exp.
/// </summary>
internal ref struct DecimalDigits
{
    private readonly Span<byte> _d;
    public int Count { get; private set; }
    public int Exp { get; private set; }

    public const int Size = 20;

    public DecimalDigits(double abs, Span<byte> room)
    {
        _d = room;
        if (abs == 0 || !double.IsFinite(abs)) return;
        Span<char> s = stackalloc char[32];
        abs.TryFormat(s, out var n, "E14", CultureInfo.InvariantCulture); // d.dddddddddddddde±ddd
        _d[0] = (byte)(s[0] - '0');
        for (var i = 0; i < 14; i++) _d[i + 1] = (byte)(s[i + 2] - '0');
        Count = 15;
        Exp = int.Parse(s[17..n], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture) + 1;
        Trim();
    }

    public readonly bool IsZero => Count == 0;

    /// <summary>The digit standing for 10^power (0 where there is none).</summary>
    public readonly int At(int power)
    {
        var i = Exp - 1 - power;
        return (uint)i < (uint)Count ? _d[i] : 0;
    }

    /// <summary>Multiplies by 10^n.</summary>
    public void Shift(int n)
    {
        if (Count > 0) Exp += n;
    }

    /// <summary>Rounds to the given number of decimals (negative: tens, hundreds…).</summary>
    public void Round(int decimals)
    {
        var keep = Exp + decimals;
        if (keep >= Count) return;
        if (keep < 0)
        {
            Count = 0;
            Exp = 0;
            return;
        }
        var up = _d[keep] >= 5;
        Count = keep;
        if (up)
        {
            var i = keep - 1;
            while (i >= 0 && _d[i] == 9) i--;
            if (i < 0)
            {
                _d[0] = 1;
                Count = 1;
                Exp++;
            }
            else
            {
                _d[i]++;
                Count = i + 1;
            }
        }
        Trim();
    }

    private void Trim()
    {
        while (Count > 0 && _d[Count - 1] == 0) Count--;
        if (Count == 0) Exp = 0;
    }

    /// <summary>Digits needed after the decimal point.</summary>
    public readonly int Decimals => Math.Max(0, Count - Exp);
}
