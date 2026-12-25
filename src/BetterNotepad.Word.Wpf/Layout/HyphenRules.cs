using System.Globalization;
using System.Text;
using BetterNotepad.Word.Hyphenation;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.Layout;

/// <summary>How the words of a document are divided at the ends of its lines (w:autoHyphenation and what goes with it). Exists only while the document does so.</summary>
internal sealed class HyphenRules(DocSettings settings)
{
    private Hyphenator? _polish, _english;

    /// <summary>Reads the patterns the document will need while its first page is being measured.</summary>
    public HyphenRules Load(string? language)
    {
        Task.Run(() => For(language));
        return this;
    }

    /// <summary>The settings it was made from: others need another one.</summary>
    public DocSettings Settings { get; } = settings;

    /// <summary>Points a line may stay short before a word is divided; only documents of Word 2010 and before follow it.</summary>
    public double Zone { get; } = settings.HyphenationZone / 20.0;

    /// <summary>
    /// Rules of Word 2010 and before: two letters are enough behind the hyphen; of a word with digits, hyphens or signs in it only the part before them
    /// is divided, one with optional hyphens only at those.
    /// </summary>
    private readonly bool _old = settings.Compatibility < 15;

    public PageEndHyphens AtPageEnd => Settings.PageEndHyphens;

    /// <summary>Hyphenated lines in a row, 0 = any number.</summary>
    public int Limit => Settings.ConsecutiveHyphenLimit;

    /// <summary>Whether other settings divide words in the same way.</summary>
    public bool Fits(DocSettings s) => ReferenceEquals(s, Settings) || s.AutoHyphenation && s.HyphenationZone == Settings.HyphenationZone && s.ConsecutiveHyphenLimit == Settings.ConsecutiveHyphenLimit
        && s.DoNotHyphenateCaps == Settings.DoNotHyphenateCaps && s.Compatibility == Settings.Compatibility && s.PageEndHyphens == Settings.PageEndHyphens;

    private Hyphenator? For(string? language)
    {
        // text without a language is English, as everywhere in Word
        language ??= "en";
        return language.StartsWith("pl", StringComparison.OrdinalIgnoreCase) ? _polish ??= Hyphenator.For(language) : language.StartsWith("en", StringComparison.OrdinalIgnoreCase) ? _english ??= Hyphenator.For(language) : null;
    }

    /// <summary>A word of a paragraph with its breaks. Digits, signs and hyphens part words, formats and invisible characters do not.</summary>
    public readonly record struct Word(int Start, int End, ulong Breaks, byte[] Letters)
    {
        /// <summary>Whether the next line may begin with this character.</summary>
        public bool BreaksBefore(int offset) => Breaks != 0 && Letters[offset - Start] is var n && n < 64 && (Breaks >> n & 1) != 0;
    }

    /// <summary>Whether a character is part of a word.</summary>
    public static bool InWord(ShapedText t, int i)
    {
        var c = t.Text[i];
        return char.IsLetter(c) ? t.Glyphs[i] != 0 : IsSilent(c);
    }

    /// <summary>Accents of their own, optional hyphens and joiners.</summary>
    private static bool IsSilent(char c) => c is Paragraph.SoftHyphen or '\u200C' or '\u200D' || c >= '\u0300' && CharUnicodeInfo.GetUnicodeCategory(c) == UnicodeCategory.NonSpacingMark;

    /// <summary>The word around a character.</summary>
    /// <param name="line">Where the line begins.</param>
    public Word At(ShapedText t, int i, int line)
    {
        int from = i, to = i + 1, n = t.Text.Length;
        while (from > 0 && InWord(t, from - 1)) from--;
        while (to < n && InWord(t, to)) to++;
        if (to - from > 3 * Hyphenator.Longest || _old && !BeginsText(t, from, line)) return new Word(from, to, 0, []);
        Span<char> letters = stackalloc char[to - from];
        var index = new byte[to - from];
        var count = 0;
        var small = false;
        for (var k = from; k < to; k++)
        {
            var c = t.Text[k];
            if (c == Paragraph.SoftHyphen && _old) return new Word(from, to, 0, []);
            if (!char.IsLetter(c))
            {
                if (count > 0 && c is >= '\u0300' and < '\u0370' && new string([letters[count - 1], c]).Normalize(NormalizationForm.FormC) is { Length: 1 } one) letters[count - 1] = one[0];
                index[k - from] = (byte)count;
                continue;
            }
            small |= !char.IsUpper(c);
            index[k - from] = (byte)count;
            letters[count++] = c;
        }
        // the whole word goes by the format of its first letter, in old documents of its last one
        var f = t.Pieces[t.PieceIndexAt(_old ? to - 1 : from)].Format;
        if (f.Props.NoProof == true || Settings.DoNotHyphenateCaps && (!small || f.Caps || f.SmallCaps)) return new Word(from, to, 0, []);
        var breaks = For(f.Props.Lang)?.Breaks(letters[..count]) ?? 0;
        if (!_old && count is > 2 and < 64) breaks &= ~(1UL << count - 2);
        return new Word(from, to, breaks, index);
    }

    /// <summary>Only signs stand between a word and the space before it (or the beginning of the line).</summary>
    private static bool BeginsText(ShapedText t, int from, int line)
    {
        for (var k = from - 1; k >= line && t.Text[k] is not (' ' or '\t' or '\n' or '\f' or '\v'); k--)
            if (char.IsLetterOrDigit(t.Text[k]) || t.Text[k] is '-' or Paragraph.NoBreakHyphen) return false;
        return true;
    }
}
