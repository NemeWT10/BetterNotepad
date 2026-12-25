using System.Text.RegularExpressions;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.View;

// Smart typing: quotes, dashes, lists, links, capitals. Every replacement is a step of its own: Ctrl+Z right after it gives back what
// was typed.
public sealed partial class WordView
{
    [GeneratedRegex(@"(?:^|[\s(„""«])((?:https?://|www\.)[^\s<>„”""]+[^\s<>„”"".,;:!?)]|[\w.+-]+@[\w-]+\.[\w.-]*\w)$", RegexOptions.IgnoreCase)]
    private static partial Regex LinkAtEnd();

    private void TypeSmart(string text)
    {
        var o = _options;
        if (text.Length == 1 && Editor.Selection.IsEmpty)
        {
            var at = Editor.Caret;
            var before = Document.ParagraphAt(at).Text;
            var previous = at.Offset > 0 ? before[at.Offset - 1] : '\0';
            var c = text[0];
            if (o.SmartQuotes && c is '"' or '\'' && !IsCode(at))
            {
                var opens = previous is '\0' or '(' or '[' or '{' or '–' or '—' or '/' || char.IsWhiteSpace(previous) || previous == Paragraph.Object;
                var polish = LanguageAt(at)?.StartsWith("pl", StringComparison.OrdinalIgnoreCase) ?? Labels.Polish;
                var smart = c == '"' ? opens ? polish ? "„" : "“" : "”" : opens ? polish ? "‚" : "‘" : "’";
                Editor.TypeText(text);
                Replace(1, smart);
                Corrected(CorrectionKind.Quotes, at, smart, text);
                return;
            }
            if (o.CapitalizeSentences && char.IsLower(c) && StartsSentence(before, at.Offset))
            {
                Editor.TypeText(text);
                Replace(1, char.ToUpper(c, Labels.Culture).ToString());
                Corrected(CorrectionKind.Capital, at, char.ToUpper(c, Labels.Culture).ToString(), text);
                return;
            }
            Editor.TypeText(text);
            if (c is not (' ' or '\u00A0' or '.' or ',' or ';' or ')' or ':')) return;
            Editor.Seal();
            if (c == ' ' && o.SmartLists && Editor.AutoList())
            {
                Corrected(CorrectionKind.List, Editor.Caret.At(0), "", before[..at.Offset] + " ");
                return;
            }
            if (IsCode(at)) return;
            if (o.SmartDashes) Dash(before, at.Offset, c);
            // a full stop may still be inside of an address
            if (o.SmartLinks && c is not ('.' or ':')) Link();
            return;
        }
        Editor.TypeText(text);
    }

    private void EnterParagraph()
    {
        if (_options.SmartLinks) Link(0);
        Editor.InsertParagraph();
    }

    /// <summary>Replaces the characters just before the caret: a step of its own, so that Ctrl+Z gives back what was typed.</summary>
    private void Replace(int count, string with)
    {
        var at = Editor.Caret;
        Editor.AutoCorrect(new DocRange(at.At(at.Offset - count), at), with);
    }

    /// <summary>"word -- " and "word - " become an en dash; a hyphen inside a word or number stays.</summary>
    private void Dash(string before, int offset, char typed)
    {
        // the text up to the character just typed
        var t = before.AsSpan(0, offset);
        var space = typed is ' ' or '\u00A0';
        int n;
        if (t.EndsWith("--") && !t.EndsWith("---")) n = 2;
        else if (space && t.EndsWith(" -") && t.Length > 2) n = 1;
        else if (space && t.LastIndexOf("--") is > 0 and var i && i + 2 < t.Length && !t[(i + 2)..].Contains(' ') && char.IsLetterOrDigit(t[i - 1]) && char.IsLetterOrDigit(t[i + 2]))
        {
            // "word--word ": the two hyphens lie further back
            var at = Editor.Caret;
            var place = i;
            Editor.AutoCorrect(new DocRange(at.At(place), at.At(place + 2)), "–");
            Corrected(CorrectionKind.Dash, at.At(place), "–", "--");
            return;
        }
        else return;
        if (n == 2 && t.Length > 2 && t[^3] == '-') return;
        var caret = Editor.Caret;
        Editor.AutoCorrect(new DocRange(caret.At(offset - n), caret.At(offset)), "–");
        Corrected(CorrectionKind.Dash, caret.At(offset - n), "–", n == 2 ? "--" : "-");
    }

    /// <summary>An address in front of the caret (or of the character just typed) becomes a link.</summary>
    private void Link(int behind = 1)
    {
        var at = Editor.Caret;
        if (!Editor.Selection.IsEmpty || at.Offset <= behind + 4) return;
        var text = Document.ParagraphAt(at).Text[..(at.Offset - behind)];
        if (text.AsSpan().IndexOfAny('@', '.') < 0 || LinkAtEnd().Match(text) is not { Success: true } m) return;
        var word = m.Groups[1];
        var from = at.At(word.Index);
        if (InsideLink(from) is not null) return;
        var address = word.Value.Contains('@') && !word.Value.Contains("//", StringComparison.Ordinal) ? "mailto:" + word.Value : word.Value.StartsWith("www.", StringComparison.OrdinalIgnoreCase) ? "https://" + word.Value : word.Value;
        Editor.AutoChange(() =>
        {
            Editor.Select(new DocRange(from, from.At(word.Index + word.Length)));
            Editor.SetLink(address);
            Editor.Select(at);
        });
        Corrected(CorrectionKind.Link, from, word.Value, word.Value);
    }

    private static bool StartsSentence(string text, int offset)
    {
        var i = offset - 1;
        if (i < 0) return true;
        if (!char.IsWhiteSpace(text[i])) return false;
        while (i >= 0 && char.IsWhiteSpace(text[i])) i--;
        if (i < 0) return true;
        if (text[i] is not ('.' or '!' or '?')) return false;
        // "np. ", "ul. ", "e.g. ": a short word in front of the full stop is an abbreviation
        if (text[i] != '.') return true;
        var k = i - 1;
        while (k >= 0 && char.IsLetter(text[k])) k--;
        return i - k - 1 > 3;
    }

    /// <summary>Typing in a fixed-width font is code: nothing is replaced there.</summary>
    private bool IsCode(DocPosition at)
    {
        var name = Document.Styles.Resolve(Editor.TypingFormat(at), Document.Styles.Resolve(Document.ParagraphAt(at).Props).StyleId).Ascii;
        return name is "Consolas" or "Courier New" or "Cascadia Mono" or "Cascadia Code" or "Lucida Console";
    }
}
