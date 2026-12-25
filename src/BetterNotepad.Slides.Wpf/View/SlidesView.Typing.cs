using System.Text.RegularExpressions;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View;

// Smart typing: quotes, dashes, lists, links, capitals. Every replacement is a step of its own: Ctrl+Z right after it gives back what
// was typed. In a fixed-width font nothing is replaced: that is code.
public sealed partial class SlidesView
{
    /// <summary>Fonts with letters of equal width: text in them is code.</summary>
    internal static readonly HashSet<string> CodeFonts = new(StringComparer.OrdinalIgnoreCase)
    {
        "Consolas", "Courier New", "Courier", "Cascadia Mono", "Cascadia Code", "Lucida Console", "Lucida Sans Typewriter", "JetBrains Mono", "Fira Code", "Fira Mono", "Source Code Pro", "DejaVu Sans Mono", "Menlo", "Monaco", "Roboto Mono", "Ubuntu Mono",
        "IBM Plex Mono", "SF Mono", "Hack", "Inconsolata",
    };

    [GeneratedRegex(@"(?:^|[\s(„""«])((?:https?://|www\.)[^\s<>„”""]+[^\s<>„”"".,;:!?)]|[\w.+-]+@[\w-]+\.[\w.-]*\w)$", RegexOptions.IgnoreCase)]
    private static partial Regex LinkAtEnd();

    /// <summary>Text from the keyboard, with the smart replacements that are switched on. On a selected shape it goes to the end of its text.</summary>
    public void Type(string text)
    {
        if (Editor.Selection.Text is null && Editor.Selection.Cells is { } cells && OnlyShape is TableShape table) Select(new TextRange(Input.TextWalk.Start(new TextRef(Front!.Part, table.Id, cells.FirstRow, cells.FirstColumn))));
        else if (Editor.Selection.Text is null && OnlyShape is AutoShape s) WriteIn(s.Id);
        if (Editor.Selection.Text is null) return;
        Edit(() => TypeSmart(text));
    }

    private void TypeSmart(string text)
    {
        var o = _options;
        if (text.Length != 1 || Editor.Selection.Text is not { IsEmpty: true } t || Editor.TextOf(t.Text) is not { } body || IsCode)
        {
            Editor.TypeText(text);
            return;
        }
        var at = t.Focus;
        var before = body.Paragraphs[at.Paragraph].Text;
        var previous = at.Offset > 0 ? before[at.Offset - 1] : '\0';
        var c = text[0];
        if (o.SmartQuotes && c is ('"' or '\''))
        {
            var opens = previous is '\0' or '(' or '[' or '{' or '–' or '—' or '/' || char.IsWhiteSpace(previous) || previous == TextParagraph.Object;
            var polish = (Editor.GetFormat().Language ?? Editor.Language)?.StartsWith("pl", StringComparison.OrdinalIgnoreCase) ?? Labels.Polish;
            var smart = c == '"' ? opens ? polish ? "„" : "“" : "”" : opens ? polish ? "‚" : "‘" : "’";
            Editor.TypeText(text);
            Replace(1, smart);
            return;
        }
        if (o.CapitalizeSentences && char.IsLower(c) && StartsSentence(before, at.Offset))
        {
            Editor.TypeText(text);
            Replace(1, char.ToUpper(c, Labels.Culture).ToString());
            return;
        }
        Editor.TypeText(text);
        if (c is not (' ' or '\u00A0' or '.' or ',' or ';' or ')' or ':')) return;
        Editor.Seal();
        if (c == ' ' && o.SmartLists && AutoList(before, at)) return;
        if (o.SmartDashes) Dash(before, at.Offset, c);
        // a full stop may still be inside of an address
        if (o.SmartLinks && c is not ('.' or ':')) AutoLink(1);
    }

    private void EnterParagraph()
    {
        if (_options.SmartLinks && !IsCode) AutoLink(0);
        Editor.InsertParagraph();
    }

    /// <summary>Typing in a fixed-width font is code: nothing is replaced there.</summary>
    private bool IsCode => Editor.GetFormat().Font is { } f && CodeFonts.Contains(f);

    /// <summary>Replaces the characters just before the caret.</summary>
    private void Replace(int count, string with)
    {
        if (Editor.Selection.Caret is not { } at) return;
        Editor.AutoCorrect(new TextRange(at.At(at.Offset - count), at), with);
    }

    /// <summary>"- " and "* " at the start of a paragraph without bullet begin a list, "1. " and "1) " a numbered one.</summary>
    private bool AutoList(string before, TextPosition at)
    {
        if (at.Offset is 0 or > 2 || IsInNotes) return false;
        var numbered = before.AsSpan(0, at.Offset) is "1." or "1)";
        if (!numbered && before.AsSpan(0, at.Offset) is not ("-" or "*" or "•")) return false;
        if (Editor.GetFormat().Bullet is not (null or NoBullet)) return false;
        Editor.Group(SlideEditKind.AutoCorrect, () =>
        {
            Editor.Delete(new TextRange(at.At(0), at.At(at.Offset + 1)));
            if (numbered) Editor.ToggleNumbering(before[1] == ')' ? "arabicParenR" : "arabicPeriod");
            else Editor.ToggleBullets();
        });
        return true;
    }

    /// <summary>"word -- " and "word - " become an en dash; a hyphen inside a word or number stays.</summary>
    private void Dash(string before, int offset, char typed)
    {
        // the text up to the character just typed
        var t = before.AsSpan(0, offset);
        int n;
        if (t.EndsWith("--") && !t.EndsWith("---")) n = 2;
        else if (typed is ' ' or '\u00A0' && t.EndsWith(" -") && t.Length > 2) n = 1;
        else return;
        if (Editor.Selection.Caret is { } caret) Editor.AutoCorrect(new TextRange(caret.At(offset - n), caret.At(offset)), "–");
    }

    /// <summary>An address in front of the caret (or of the character just typed) becomes a link.</summary>
    private void AutoLink(int behind)
    {
        if (!PresentationEditor.Has(nameof(Editor.SetLink))) return;
        if (Editor.Selection.Text is not { IsEmpty: true } t || t.Focus.Offset <= behind + 4 || Editor.TextOf(t.Text) is not { } body) return;
        var at = t.Focus;
        var p = body.Paragraphs[at.Paragraph];
        var text = p.Text[..(at.Offset - behind)];
        if (text.AsSpan().IndexOfAny('@', '.') < 0 || LinkAtEnd().Match(text) is not { Success: true } m) return;
        var word = m.Groups[1];
        if (p.PropsAt(word.Index).Values.Click is not null) return;
        var address = word.Value.Contains('@') && !word.Value.Contains("//", StringComparison.Ordinal) ? "mailto:" + word.Value : word.Value.StartsWith("www.", StringComparison.OrdinalIgnoreCase) ? "https://" + word.Value : word.Value;
        Editor.Group(SlideEditKind.AutoCorrect, () =>
        {
            Editor.Select(new TextRange(at.At(word.Index), at.At(word.Index + word.Length)));
            Editor.SetLink(new LinkSpec { Address = address });
            Editor.Select(at);
        });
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
}
