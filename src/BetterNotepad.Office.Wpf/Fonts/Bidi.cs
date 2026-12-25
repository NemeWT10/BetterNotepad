namespace BetterNotepad.Office.Wpf.Fonts;

/// <summary>Directions of mixed left-to-right and right-to-left text: the parts of the Unicode algorithm that ordinary documents need.</summary>
public static class Bidi
{
    private enum Class : byte { L, R, EN, AN, ES, ET, NSM, N }

    /// <summary>Hebrew, Arabic, Syriac, Thaana, N'Ko and their presentation forms.</summary>
    public static bool IsRightToLeft(char c) => c is >= '\u0590' and <= '\u08FF' or >= '\uFB1D' and <= '\uFDFF' or >= '\uFE70' and <= '\uFEFE' or '\u200F';

    private static Class Of(char c) => c switch
    {
        >= '0' and <= '9' or >= '\u06F0' and <= '\u06F9' => Class.EN,
        >= '\u0660' and <= '\u0669' => Class.AN,
        '+' or '-' => Class.ES,
        ',' or '.' or ':' or '/' or '\u00A0' => Class.ES,
        '#' or '$' or '%' or '\u20AC' or '\u00B0' or '\u00A3' => Class.ET,
        >= '\u0300' and <= '\u036F' or >= '\u0591' and <= '\u05BD' or >= '\u064B' and <= '\u065F' or '\u0670' => Class.NSM,
        _ when IsRightToLeft(c) => Class.R,
        _ when char.IsLetter(c) || char.IsSurrogate(c) => Class.L,
        '\u200E' => Class.L,
        _ => Class.N,
    };

    /// <summary>One embedding level per character (even = left to right). <paramref name="marked"/>: characters formatted as right-to-left text.</summary>
    public static byte[] Levels(string text, bool rightToLeft, Func<int, bool> marked)
    {
        int n = text.Length, b = rightToLeft ? 1 : 0;
        var levels = new byte[n];
        var cls = new Class[n];
        var last = rightToLeft ? Class.R : Class.L;
        for (var i = 0; i < n; i++)
        {
            var c = Of(text[i]);
            if (c is Class.NSM) c = i > 0 ? cls[i - 1] : last;
            else if (c is Class.N or Class.ES or Class.ET && marked(i)) c = Class.R;
            cls[i] = c;
        }
        for (var i = 0; i < n; i++)
        {
            if (cls[i] is Class.ES) cls[i] = i > 0 && i + 1 < n && cls[i - 1] == cls[i + 1] && cls[i - 1] is Class.EN or Class.AN ? cls[i - 1] : Class.N;
            else if (cls[i] is Class.ET) cls[i] = i > 0 && cls[i - 1] == Class.EN || i + 1 < n && cls[i + 1] == Class.EN ? Class.EN : Class.N;
        }
        // numbers after left-to-right letters are part of them
        for (var i = 0; i < n; i++)
        {
            if (cls[i] is Class.L or Class.R) last = cls[i];
            else if (cls[i] == Class.EN && last == Class.L) cls[i] = Class.L;
        }
        for (var i = 0; i < n;)
        {
            if (cls[i] != Class.N)
            {
                i++;
                continue;
            }
            var e = i;
            while (e < n && cls[e] == Class.N) e++;
            var before = i == 0 ? b : cls[i - 1] == Class.L ? 0 : 1;
            var after = e == n ? b : cls[e] == Class.L ? 0 : 1;
            var d = before == after ? before : b;
            for (; i < e; i++) levels[i] = (byte)(d == (b & 1) ? b : b + 1);
        }
        for (var i = 0; i < n; i++)
            levels[i] = cls[i] switch { Class.L => (byte)(b == 0 ? 0 : 2), Class.R => 1, Class.EN or Class.AN => 2, _ => levels[i] };
        return levels;
    }

    /// <summary>The stretches of a line in the order they are seen (rule L2).</summary>
    /// <param name="breaks">Characters that begin a stretch of their own although their level is that of the one before.</param>
    public static List<(int Start, int End, byte Level)> Order(byte[] levels, int start, int end, byte paragraphLevel, string text, bool[]? breaks = null)
    {
        var runs = new List<(int Start, int End, byte Level)>();
        // white space at the end of the line and tabs take the paragraph's direction
        var tail = end;
        while (tail > start && char.IsWhiteSpace(text[tail - 1])) tail--;
        for (var i = start; i < end;)
        {
            var l = Level(i);
            var e = i + 1;
            while (e < end && Level(e) == l && text[e] != '\t' && text[i] != '\t' && breaks?[e] != true) e++;
            runs.Add((i, e, l));
            i = e;
        }
        if (runs.Count == 0) return runs;
        int max = runs.Max(r => r.Level);
        for (var l = max; l >= 1; l--)
            for (var i = 0; i < runs.Count;)
            {
                if (runs[i].Level < l)
                {
                    i++;
                    continue;
                }
                var e = i;
                while (e < runs.Count && runs[e].Level >= l && (l < 2 || e == i || breaks?[runs[e].Start] != true)) e++;
                runs.Reverse(i, e - i);
                i = e;
            }
        return runs;

        byte Level(int i) => i >= tail || text[i] == '\t' ? paragraphLevel : levels[i];
    }
}
