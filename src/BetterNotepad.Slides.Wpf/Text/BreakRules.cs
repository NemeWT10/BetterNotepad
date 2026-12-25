using System.Globalization;

namespace BetterNotepad.Slides.Wpf.Typesetting;

/// <summary>Where a line of slide text may end.</summary>
internal static class BreakRules
{
    /// <summary>Spaces that hang over the edge at the end of a line.</summary>
    public static bool IsSpace(char c) => c is ' ' or '\u2002' or '\u2003' or '\u3000';

    /// <summary>Whether a line may end between a character and the one before it (both are neither spaces nor tabs: those are places to break anyway).</summary>
    /// <param name="asian">The rules of Chinese and Japanese for signs that begin or end no line count here.</param>
    public static bool Between(char before, char after, bool asian)
    {
        if (after is '\u00A0' or '\u202F' or '\u2011' or '\u2060' || before is '\u00A0' or '\u202F' or '\u2011' or '\u2060') return false;
        if (before is '-' or '\u2010' or '\u2012' or '\u2013' or '\u2014' or '\u00AD') return after is not ('-' or '\u2010' or '\u2013' or '\u2014');
        bool a = IsIdeograph(before), b = IsIdeograph(after);
        if (!a && !b) return false;
        // Korean breaks at its spaces
        if (IsHangul(before) && IsHangul(after)) return false;
        return !asian || !ForbiddenAtStart(after) && !ForbiddenAtEnd(before);
    }

    /// <summary>Whether a line may end behind the spaces before this character.</summary>
    public static bool AfterSpace(char after, bool asian) => !asian || !IsIdeograph(after) || !ForbiddenAtStart(after);

    /// <summary>Signs that may hang over the edge of an Asian text instead of taking their character with them to the next line.</summary>
    public static bool Hangs(char c) => c is '、' or '。' or '，' or '．' or '｡' or '､';

    /// <summary>Chinese characters, kana and Hangul.</summary>
    public static bool IsIdeograph(char c) => c is >= '\u1100' and <= '\u11FF' or >= '\u2E80' and <= '\uA4CF' or >= '\uAC00' and <= '\uD7FF' or >= '\uF900' and <= '\uFAFF' or >= '\uFE30' and <= '\uFE4F' or >= '\uFF00' and <= '\uFFEF'
        or >= '\uD840' and <= '\uD87F';

    private static bool IsHangul(char c) => c is >= '\u1100' and <= '\u11FF' or >= '\u3130' and <= '\u318F' or >= '\uAC00' and <= '\uD7FF';

    private static bool ForbiddenAtStart(char c) => "!%),.:;?]}¢°·ˇˉ―‖’”…‰′″›℃∶、。〃〉》」』】〕〗〞︶︺︾﹀﹄﹚﹜﹞！＂％＇），．：；？］｀｜｝～ぁぃぅぇぉっゃゅょゎァィゥェォッャュョヮヵヶーゝゞ々".Contains(c);

    private static bool ForbiddenAtEnd(char c) => "$([{£¥·‘“〈《「『【〔〖〝﹙﹛﹝＄（．［｛￡￥".Contains(c);

    /// <summary>Languages whose texts follow the rules for signs at the edges of lines.</summary>
    public static bool IsAsian(string? language) => language is { Length: >= 2 } && language.AsSpan(0, 2) is "ja" or "zh" or "ko";

    /// <summary>The index behind the character that begins at <paramref name="i"/> with everything that sits on it: a long word is never cut inside.</summary>
    public static int NextCharacter(string text, int i) => i + Math.Max(1, StringInfo.GetNextTextElementLength(text, i));
}
