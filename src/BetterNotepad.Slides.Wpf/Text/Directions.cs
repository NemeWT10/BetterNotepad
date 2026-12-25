using BetterNotepad.Office.Wpf.Fonts;

namespace BetterNotepad.Slides.Wpf.Typesetting;

/// <summary>
/// Directions of mixed text as PowerPoint has them: unlike in Word and in the Unicode algorithm the language a stretch of text is marked with
/// decides. In Hebrew, Arabic and the like signs belong to the letters from right to left unless Latin ones stand on both sides, and numbers
/// always count from the right. In all other languages (and without one) signs and digits run from left to right, and only the spaces behind a
/// letter from right to left stay with it. Read off 178 mixes of PowerPoint.
/// </summary>
internal static class Directions
{
    private enum Kind : byte { Left, Right, Number, Sign }

    /// <param name="Levels">One per character, even = left to right.</param>
    /// <param name="Breaks">Where, inside text from left to right, a new piece begins that is ordered on its own ("3" before "MP"); null when nowhere.</param>
    public readonly record struct Result(byte[] Levels, bool[]? Breaks);

    /// <summary>Languages written from right to left.</summary>
    public static bool IsRightToLeft(string? language) => language is { Length: >= 2 } && language.AsSpan(0, 2) is "ar" or "he" or "fa" or "ur" or "yi" or "ps" or "sd" or "ug" or "dv" && (language.Length == 2 || language[2] == '-');

    /// <param name="stretches">The ends of the runs with their languages, in order.</param>
    public static Result Of(string text, bool rightToLeft, IReadOnlyList<(int End, string? Language)> stretches)
    {
        var levels = new byte[text.Length];
        var kinds = new Kind[text.Length];
        byte left = rightToLeft ? (byte)2 : (byte)0;
        for (int k = 0, start = 0; k < stretches.Count; start = stretches[k++].End)
        {
            // runs that only look different are one stretch
            while (k + 1 < stretches.Count && Same(stretches[k].Language, stretches[k + 1].Language)) k++;
            var end = Math.Min(stretches[k].End, text.Length);
            if (IsRightToLeft(stretches[k].Language)) InRight(start, end);
            else InLeft(start, end);
        }

        // Latin letters and numbers next to each other, in text from right to left, are seen from right to left as pieces
        bool[]? breaks = null;
        var piece = Kind.Sign;
        for (var i = 0; i < text.Length; i++)
        {
            if (levels[i] < 2) piece = Kind.Sign;
            else if (kinds[i] != Kind.Sign)
            {
                if (piece != Kind.Sign && kinds[i] != piece) (breaks ??= new bool[text.Length])[i] = true;
                piece = kinds[i];
            }
        }
        return new Result(levels, breaks);

        static bool Same(string? a, string? b) => IsRightToLeft(a) ? string.Equals(a, b, StringComparison.OrdinalIgnoreCase) : !IsRightToLeft(b);

        void InLeft(int from, int to)
        {
            var behind = false; // a letter from right to left, and spaces after it
            for (var i = from; i < to; i++)
            {
                var c = text[i];
                if (IsMark(c)) behind |= i > from && kinds[i - 1] == Kind.Right;
                else if (IsArabicDigit(c))
                {
                    (kinds[i], levels[i], behind) = (Kind.Number, 2, true);
                    continue;
                }
                else behind = Bidi.IsRightToLeft(c) || c == ' ' && behind;
                (kinds[i], levels[i]) = behind ? (Kind.Right, (byte)1) : (Kind.Left, left);
            }
        }

        void InRight(int from, int to)
        {
            for (var i = from; i < to; i++) kinds[i] = KindOf(i);
            // "10:30", "1,5" and "3-5" are one number, and so is one with its percent, degree or euro
            for (var i = from + 1; i < to - 1; i++)
                if (text[i] is ',' or '.' or ':' or '/' or '+' or '-' or '\u00A0' && kinds[i - 1] == Kind.Number && kinds[i + 1] == Kind.Number) kinds[i] = Kind.Number;
            for (var i = from; i < to; i++)
                if (text[i] is '%' or '\u00B0' or '\u20AC' && (i > from && kinds[i - 1] == Kind.Number || i + 1 < to && kinds[i + 1] == Kind.Number)) kinds[i] = Kind.Number;

            var letters = Kind.Right; // the last ones; before the first ones it is as if some from right to left had been there
            var before = Kind.Right; // what signs lean on: a number counts as what stands before it
            for (var i = from; i < to;)
            {
                switch (kinds[i])
                {
                    case Kind.Sign: break;
                    case Kind.Number:
                        levels[i++] = 2;
                        before = letters;
                        continue;
                    default:
                        letters = before = kinds[i];
                        levels[i] = kinds[i] == Kind.Left ? left : (byte)1;
                        i++;
                        continue;
                }
                var e = i;
                while (e < to && kinds[e] == Kind.Sign) e++;
                // at the end of the paragraph signs stay with Latin letters, though not with a number
                var after = e < to ? kinds[e] == Kind.Number ? letters : kinds[e] : e == text.Length && !rightToLeft && i > from && kinds[i - 1] == Kind.Left ? Kind.Left : Kind.Right;
                var between = before == Kind.Left && after == Kind.Left;
                for (; i < e; i++) levels[i] = between ? left : (byte)1;
            }
            // a closing bracket goes where its opening one went
            var open = new Stack<int>();
            for (var i = from; i < to; i++)
                if (kinds[i] != Kind.Sign) continue;
                else if (text[i] is '(' or '[' or '{') open.Push(i);
                else if (text[i] is ')' or ']' or '}' && open.TryPop(out var opening) && levels[opening] == left) levels[i] = left;
        }

        Kind KindOf(int i)
        {
            var c = text[i];
            if (IsMark(c)) return i > 0 ? kinds[i - 1] : Kind.Right;
            if (c is >= '0' and <= '9' or >= '\u06F0' and <= '\u06F9' || IsArabicDigit(c)) return Kind.Number;
            if (Bidi.IsRightToLeft(c)) return Kind.Right;
            return char.IsLetter(c) || char.IsSurrogate(c) || c == '\u200E' ? Kind.Left : Kind.Sign;
        }
    }

    private static bool IsArabicDigit(char c) => c is >= '\u0660' and <= '\u0669';

    /// <summary>Points and accents stay with the letter they are on.</summary>
    private static bool IsMark(char c) => c is >= '\u0300' and <= '\u036F' or >= '\u0591' and <= '\u05BD' or >= '\u064B' and <= '\u065F' or '\u0670';
}
