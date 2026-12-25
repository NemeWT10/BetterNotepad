using System.Buffers.Text;
using System.Globalization;
using System.Text;

namespace BetterNotepad.Sheet.Reading;

/// <summary>Numbers and texts out of UTF-8 XML, quickly.</summary>
internal static class Utf8Numbers
{
    private static readonly double[] Pow10 = [.. Enumerable.Range(0, 23).Select(i => double.Parse("1E" + i, CultureInfo.InvariantCulture))];

    /// <summary>A number as Excel writes it. Up to 15 digits with a small power of ten are exact with one multiplication or division; the rest goes the slow way.</summary>
    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
    public static bool TryParse(ReadOnlySpan<byte> s, out double value)
    {
        var i = 0;
        var negative = s.Length > 0 && s[0] == '-';
        if (negative) i++;
        long mantissa = 0;
        int digits = 0, scale = 0;
        for (; i < s.Length && (uint)(s[i] - '0') <= 9; i++)
        {
            mantissa = mantissa * 10 + (s[i] - '0');
            if (mantissa != 0) digits++;
            if (digits > 18) return Slow(s, out value);
        }
        if (i < s.Length && s[i] == '.')
            for (i++; i < s.Length && (uint)(s[i] - '0') <= 9; i++)
            {
                mantissa = mantissa * 10 + (s[i] - '0');
                if (mantissa != 0) digits++;
                if (digits > 18) return Slow(s, out value);
                scale--;
            }
        if (i < s.Length || i == (negative ? 1 : 0) || mantissa > 1L << 53 || scale < -22) return Slow(s, out value);
        value = scale == 0 ? mantissa : mantissa / Pow10[-scale];
        if (negative) value = -value;
        return true;
    }

    private static bool Slow(ReadOnlySpan<byte> s, out double value)
    {
        s = s.Trim((byte)' ');
        if (Utf8Parser.TryParse(s, out value, out var used) && used == s.Length && double.IsFinite(value)) return true;
        return double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out value) && double.IsFinite(value);
    }

    public static int Int(ReadOnlySpan<byte> s, int otherwise = 0)
    {
        if (s.Length == 0) return otherwise;
        long v = 0;
        var i = s[0] == '-' ? 1 : 0;
        for (; i < s.Length; i++)
        {
            var d = s[i] - '0';
            if ((uint)d > 9) return TryParse(s, out var x) && Math.Abs(x) < int.MaxValue ? (int)x : otherwise;
            v = v * 10 + d;
            if (v > int.MaxValue) return otherwise;
        }
        return (int)(s[0] == '-' ? -v : v);
    }

    public static bool Bool(ReadOnlySpan<byte> s) => s.Length > 0 && s[0] is (byte)'1' or (byte)'t' or (byte)'o' && !s.SequenceEqual("off"u8);

    /// <summary>Text with entities and Excel's _x000D_ escapes undone.</summary>
    public static string Text(ReadOnlySpan<byte> s)
    {
        if (s.Length == 0) return "";
        var t = Encoding.UTF8.GetString(s);
        if (s.Contains((byte)'&')) t = Office.Xml.XmlText.Decode(t);
        return s.Contains((byte)'\r') ? Unescape(t).Replace("\r\n", "\n").Replace('\r', '\n') : Unescape(t);
    }

    /// <summary>"_x000D_" → the character.</summary>
    public static string Unescape(string t)
    {
        var at = t.IndexOf("_x", StringComparison.Ordinal);
        if (at < 0) return t;
        StringBuilder? sb = null;
        var copied = 0;
        while (at >= 0)
        {
            if (at + 7 <= t.Length && t[at + 6] == '_' && ushort.TryParse(t.AsSpan(at + 2, 4), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var code))
            {
                (sb ??= new StringBuilder(t.Length)).Append(t, copied, at - copied).Append((char)code);
                copied = at + 7;
                at = t.IndexOf("_x", copied, StringComparison.Ordinal);
            }
            else at = t.IndexOf("_x", at + 2, StringComparison.Ordinal);
        }
        return sb is null ? t : sb.Append(t, copied, t.Length - copied).ToString();
    }

    /// <summary>The way back: control characters and texts that look like an escape.</summary>
    public static string Escape(string t)
    {
        var clean = true;
        for (var i = 0; i < t.Length && clean; i++) clean = !NeedsEscape(t, i);
        if (clean) return t;
        var sb = new StringBuilder(t.Length + 16);
        for (var i = 0; i < t.Length; i++)
        {
            if (!NeedsEscape(t, i)) sb.Append(t[i]);
            else if (t[i] == '_') sb.Append("_x005F_");
            else sb.Append(CultureInfo.InvariantCulture, $"_x{(int)t[i]:X4}_");
        }
        return sb.ToString();

        static bool NeedsEscape(string t, int i)
        {
            var c = t[i];
            if (c is < ' ' and not ('\t' or '\n') or '\uFFFE' or '\uFFFF') return true;
            return c == '_' && i + 7 <= t.Length && t[i + 1] == 'x' && t[i + 6] == '_' && ushort.TryParse(t.AsSpan(i + 2, 4), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out _);
        }
    }
}
