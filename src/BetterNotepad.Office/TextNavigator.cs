using System.Globalization;

namespace BetterNotepad.Office;

/// <summary>What happens to the case of letters.</summary>
public enum TextCase { Lower, Upper, Sentence, Title, Toggle }

/// <summary>Steps through text by what a reader sees as one character, and by words.</summary>
public static class TextNavigator
{
    /// <summary>The offset behind the character at <paramref name="at"/> (letters with accents, emoji… as a whole).</summary>
    public static int Next(string text, int at) => at >= text.Length ? text.Length : at + StringInfo.GetNextTextElementLength(text.AsSpan(at));

    public static int Previous(string text, int at)
    {
        if (at <= 1) return 0;
        // far enough back to stand at the start of a visible character
        var from = Math.Max(0, at - 32);
        while (from > 0 && (char.IsLowSurrogate(text[from])
            || char.GetUnicodeCategory(text[from]) is UnicodeCategory.NonSpacingMark or UnicodeCategory.EnclosingMark or UnicodeCategory.Format)) from--;
        var last = from;
        while (from < at)
        {
            last = from;
            from += StringInfo.GetNextTextElementLength(text.AsSpan(from));
        }
        return last;
    }

    private static int Class(char c) => char.IsWhiteSpace(c) ? 0 : char.IsLetterOrDigit(c) || c is '_' or '\u00AD' or '\u2011' || char.IsSurrogate(c)
        || char.GetUnicodeCategory(c) == UnicodeCategory.NonSpacingMark ? 1 : 2;

    /// <summary>The start of the next word (what Ctrl+Right and Ctrl+Delete use).</summary>
    public static int NextWord(string text, int at)
    {
        if (at >= text.Length) return text.Length;
        var c = Class(text[at]);
        while (at < text.Length && Class(text[at]) == c) at++;
        while (at < text.Length && Class(text[at]) == 0) at++;
        return at;
    }

    public static int PreviousWord(string text, int at)
    {
        while (at > 0 && Class(text[at - 1]) == 0) at--;
        if (at == 0) return 0;
        var c = Class(text[at - 1]);
        while (at > 0 && Class(text[at - 1]) == c) at--;
        return at;
    }

    /// <summary>The word around a place (a double click); empty between spaces.</summary>
    public static (int Start, int End) WordAt(string text, int at)
    {
        if (text.Length == 0) return (0, 0);
        var c = at < text.Length && Class(text[at]) != 0 ? Class(text[at]) : at > 0 ? Class(text[at - 1]) : 0;
        if (c == 0) return (at, at);
        int start = at, end = at;
        while (start > 0 && Class(text[start - 1]) == c) start--;
        while (end < text.Length && Class(text[end]) == c) end++;
        return (start, end);
    }

    /// <summary>Case rules per character, so that lengths (and all offsets) stay.</summary>
    public static string Recase(string text, int from, int to, TextCase change, string? language)
    {
        CultureInfo culture;
        try
        {
            culture = CultureInfo.GetCultureInfo(language ?? "");
        }
        catch (CultureNotFoundException)
        {
            culture = CultureInfo.InvariantCulture;
        }
        var chars = text.ToCharArray();
        var sentence = from == 0 || text.AsSpan(0, from).TrimEnd() is var before && (before.Length == 0 || before[^1] is '.' or '!' or '?' or '\n');
        for (var i = from; i < to; i++)
        {
            var c = chars[i];
            var wordStart = i == 0 || !(char.IsLetterOrDigit(text[i - 1]) || text[i - 1] is '\'' or '’');
            chars[i] = change switch
            {
                TextCase.Upper => char.ToUpper(c, culture),
                TextCase.Lower => char.ToLower(c, culture),
                TextCase.Title => wordStart ? char.ToUpper(c, culture) : char.ToLower(c, culture),
                TextCase.Toggle => char.IsUpper(c) ? char.ToLower(c, culture) : char.ToUpper(c, culture),
                _ => sentence && char.IsLetter(c) ? char.ToUpper(c, culture) : char.ToLower(c, culture),
            };
            if (char.IsLetterOrDigit(c)) sentence = false;
            else if (c is '.' or '!' or '?' or '\n') sentence = true;
        }
        return new string(chars);
    }
}
