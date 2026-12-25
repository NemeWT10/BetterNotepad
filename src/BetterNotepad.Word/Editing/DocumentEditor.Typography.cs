using System.Text.RegularExpressions;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

// Small corrections of typed text.
public sealed partial class DocumentEditor
{
    [GeneratedRegex(@"(?<=^|[\s([{„“""«»'‚‘–—])[aiouwzAIOUWZ] (?=\S)", RegexOptions.CultureInvariant)]
    private static partial Regex PolishShortWord();

    [GeneratedRegex(@"(?<=^|[\s([{„“""«»'‚‘–—])[aAI] (?=\S)", RegexOptions.CultureInvariant)]
    private static partial Regex EnglishShortWord();

    [GeneratedRegex(@"(?<=^|[\s([{„“""«»'‚‘–—])[aiouwzAIOUWZ]\u00A0(?=\S)", RegexOptions.CultureInvariant)]
    private static partial Regex PolishBound();

    [GeneratedRegex(@"(?<=^|[\s([{„“""«»'‚‘–—])[aAI]\u00A0(?=\S)", RegexOptions.CultureInvariant)]
    private static partial Regex EnglishBound();

    /// <summary>
    /// Puts a no-break space behind words of one letter, so that none is left alone at the end of a line. Links, fields and text in a
    /// code font stay as they are. Returns how many there were.
    /// </summary>
    /// <param name="language">"pl" (i, a, o, u, w, z) or "en" (a, I); others: nothing.</param>
    /// <param name="range">Null = the whole document with its headers and notes.</param>
    public int BindShortWords(string language, DocRange? range = null) => ShortWords(language, range, true);

    /// <summary>Takes back what <see cref="BindShortWords"/> does: ordinary spaces behind words of one letter.</summary>
    public int ReleaseShortWords(string language, DocRange? range = null) => ShortWords(language, range, false);

    private int ShortWords(string language, DocRange? range, bool bind)
    {
        var polish = language.StartsWith("pl", StringComparison.OrdinalIgnoreCase);
        if (!polish && !language.StartsWith("en", StringComparison.OrdinalIgnoreCase)) return 0;
        var pattern = bind ? polish ? PolishShortWord() : EnglishShortWord() : polish ? PolishBound() : EnglishBound();
        var count = 0;
        var d = Document;
        var stories = range is { } r ? [(r.Story, Document.PartsOf(Real(r)))] : Document.AllStories().Where(s => s.NoteType is null)
            .Select(s => (s.Id, BlockTree.Paragraphs(s.Blocks, BlockPath.Root).Select(x => new RangePart(x.Path, x.Paragraph, 0, x.Paragraph.Text.Length, true)).ToList())).ToList();
        foreach (var (story, parts) in stories)
            d = Change(d, story, parts, part =>
            {
                var p = part.Paragraph;
                char[]? text = null;
                Looks? looks = null;
                foreach (var m in pattern.EnumerateMatches(p.Text))
                {
                    var space = m.Index + 1;
                    if (m.Index < part.From || space >= part.To || InField(p, space)) continue;
                    looks ??= new Looks(Document, story, part.Path, p.Props);
                    if (IsCode(looks.Value.Of(p.PropsAt(m.Index)).Ascii)) continue;
                    (text ??= p.Text.ToCharArray())[space] = bind ? '\u00A0' : ' ';
                    count++;
                }
                return text is null ? p : ParaEdit.WithSameLengthText(p, new string(text));
            });
        Apply(EditKind.Replace, d, Selection);
        return count;
    }

    /// <summary>Is a character inside of a link or the result of a field?</summary>
    private static bool InField(Paragraph p, int at)
    {
        for (var i = 0; i < p.Marks.Length && p.Marks[i].Offset <= at; i++)
            if (p.Marks[i].Mark.Kind is MarkKind.LinkStart or MarkKind.FieldStart && (ParaEdit.Partner(p.Marks, i, 0, p.Marks.Length) is var e && (e < 0 || p.Marks[e].Offset > at))) return true;
        return false;
    }

    private static readonly string[] CodeFonts = ["Courier", "Consolas", "Mono", "Cascadia", "Lucida Console", "Menlo", "Code", "Terminal", "Fixedsys"];

    private static bool IsCode(string font) => Array.Exists(CodeFonts, f => font.Contains(f, StringComparison.OrdinalIgnoreCase));

    // ───────────── automatic corrections ─────────────

    /// <summary>
    /// An automatic correction of text just typed, in front of the caret of its paragraph. It is a step of its own behind the typing:
    /// the first undo takes back only the correction, and typing afterwards begins a new step.
    /// </summary>
    public void AutoCorrect(DocRange range, string with)
    {
        range = Real(range);
        with = Clean(with);
        if (range.Start.Path != range.End.Path || range.IsEmpty) return;
        var p = Document.ParagraphAt(range.Start);
        int from = range.Start.Offset, to = range.End.Offset;
        if (p.Text[from..to] == with || InField(p, from)) return;
        var d = Document.WithBlock(range.Story, range.Start.Path, Replaced(p, from, to, with));
        var by = with.Length - (to - from);
        AutoChange(() => Apply(EditKind.AutoCorrect, d, new DocRange(Moved(Selection.Anchor), Moved(Selection.Focus))));

        DocPosition Moved(DocPosition at) => at.Story != range.Story || at.Path != range.Start.Path || at.Offset <= from ? at : at.At(at.Offset >= to ? at.Offset + by : from + with.Length);
    }

    /// <summary>Any other automatic change (a typed address becomes a link, "1st" gets a raised end) as a step of its own.</summary>
    public void AutoChange(Action operations)
    {
        var pending = _pending;
        Seal();
        Group(EditKind.AutoCorrect, operations);
        Seal();
        _pending = pending;
    }
}
