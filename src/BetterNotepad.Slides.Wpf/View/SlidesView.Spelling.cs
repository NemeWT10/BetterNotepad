using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View;

// Squiggles under misspelled words on the slide in front, suggestions in the menu, F7 through the whole presentation.
public sealed partial class SlidesView
{
    /// <summary>Errors per paragraph; an edited paragraph is a new object and so is checked again by itself.</summary>
    private readonly ConditionalWeakTable<TextParagraph, Misspelling[]> _errors = [];
    private CancellationTokenSource? _spelling;
    private (TextRange Range, string Word, string Language)? _misspelled;

    private bool ChecksSpelling => _options.Spelling && _services.Spelling is not null && !_options.Compact;

    /// <summary>Checks the paragraphs of the page that were not checked yet, in the background, a moment after the last change.</summary>
    private void StartSpelling()
    {
        StopSpelling();
        if (!ChecksSpelling || _mode is SlidesViewMode.Sorter or SlidesViewMode.Master || Front is not { } page) return;
        var work = new List<(TextParagraph Paragraph, List<(int From, int To, string Language)> Parts)>();
        foreach (var (text, body) in PresentationEditor.TextsOf(page).Concat(_notes is not null && FrontSlide?.Notes is { } notes ? PresentationEditor.TextsOf(notes) : []))
            foreach (var p in body.Paragraphs)
                if (p.Length > 1 && !_errors.TryGetValue(p, out _)) work.Add((p, Languages(text, p)));
        if (work.Count == 0) return;
        var c = _spelling = new CancellationTokenSource();
        var checker = _services.Spelling!;
        Task.Run(async () =>
        {
            await Task.Delay(260, c.Token);
            foreach (var (p, parts) in work)
            {
                c.Token.ThrowIfCancellationRequested();
                _errors.AddOrUpdate(p, Check(checker, p, parts));
            }
            await Dispatcher.InvokeAsync(() =>
            {
                if (c.IsCancellationRequested || _disposed) return;
                _surface.RedrawOver();
                _notes?.Redraw();
            }, DispatcherPriority.Background);
        }, c.Token);
    }

    private void StopSpelling()
    {
        _spelling?.Cancel();
        _spelling = null;
    }

    private static Misspelling[] Check(IDocumentSpelling checker, TextParagraph p, List<(int From, int To, string Language)> parts) =>
        [.. parts.Where(x => checker.Supports(x.Language)).SelectMany(x => checker.Check(p.Text[x.From..x.To], x.Language).Select(e => new Misspelling(x.From + e.Start, e.Length)))];

    /// <summary>Stretches of one language; text marked "no proofing" and code are left out.</summary>
    private List<(int From, int To, string Language)> Languages(TextRef text, TextParagraph p)
    {
        var list = new List<(int From, int To, string Language)>();
        var styles = Editor.StylesOf(text);
        var at = 0;
        foreach (var (end, props) in p.Spans)
        {
            var look = styles.Of(p, props);
            var skipped = props.Xml.Contains("noProof=\"1\"", StringComparison.Ordinal) || CodeFonts.Contains(look.Latin);
            if (!skipped)
            {
                var language = look.Language ?? UsualLanguage;
                if (list.Count > 0 && list[^1].To == at && list[^1].Language == language) list[^1] = list[^1] with { To = end };
                else list.Add((at, end, language));
            }
            at = end;
        }
        return list;
    }

    private string UsualLanguage => Editor.Language ?? (Labels.Polish ? "pl-PL" : "en-US");

    /// <summary>The misspelled word at a place.</summary>
    internal (TextRange Range, string Word, string Language)? MisspelledAt(TextPosition at)
    {
        if (_services.Spelling is not { } checker || Editor.TextOf(at.Text) is not { } body || at.Paragraph >= body.Paragraphs.Length) return null;
        var p = body.Paragraphs[at.Paragraph];
        if (!_errors.TryGetValue(p, out var errors)) return null;
        foreach (var e in errors)
        {
            if (at.Offset < e.Start || at.Offset > e.Start + e.Length) continue;
            var named = Languages(at.Text, p).FirstOrDefault(l => e.Start >= l.From && e.Start < l.To).Language ?? UsualLanguage;
            return (new TextRange(at.At(e.Start), at.At(e.Start + e.Length)), p.Text.Substring(e.Start, e.Length), checker.LanguageOf(SentenceAt(p.Text, e), named));
        }
        return null;
    }

    private static string SentenceAt(string text, Misspelling e)
    {
        const string ends = ".!?\n";
        int from = e.Start, to = e.Start + e.Length;
        while (from > 0 && !ends.Contains(text[from - 1])) from--;
        while (to < text.Length && !ends.Contains(text[to])) to++;
        return text[from..to];
    }

    /// <summary>F7: to the next misspelled word behind the caret, through slides and notes and around the end, with the suggestions open.</summary>
    private void NextMisspelled()
    {
        if (_services.Spelling is not { } checker) return;
        if (!_options.Spelling) Change(_options with { Spelling = true });
        var here = Editor.Selection.Text?.End;
        var pages = Document.Slides.SelectMany(static s => s.Notes is { } n ? new SlidePage[] { s, n } : [s]).ToList();
        var start = Math.Max(0, pages.FindIndex(p => p.Part == (here?.Text.Page ?? Editor.Selection.Page)));
        // the page in front is looked at twice: behind the caret first, and in front of it at the very end
        for (var i = 0; i <= pages.Count; i++)
        {
            var page = pages[(start + i) % pages.Count];
            var passed = i > 0 || here is null;
            foreach (var (text, body) in PresentationEditor.TextsOf(page))
                for (var n = 0; n < body.Paragraphs.Length; n++)
                {
                    var p = body.Paragraphs[n];
                    var from = 0;
                    if (!passed)
                    {
                        if (text != here!.Value.Text || n < here.Value.Paragraph) continue;
                        if (n == here.Value.Paragraph) from = here.Value.Offset;
                        passed = true;
                    }
                    if (!_errors.TryGetValue(p, out var errors)) _errors.AddOrUpdate(p, errors = Check(checker, p, Languages(text, p)));
                    foreach (var e in errors)
                    {
                        if (e.Start < from) continue;
                        ShowText(new TextRange(new TextPosition(text, n, e.Start), new TextPosition(text, n, e.Start + e.Length)));
                        Dispatcher.BeginInvoke(DispatcherPriority.Background, OpenContextAtSelection);
                        return;
                    }
                }
        }
        _services.Notify(Labels["spelling.done"], false);
    }

    private void PaintSpelling(DrawingContext dc)
    {
        if (!ChecksSpelling || Front is not { } page || _mode is SlidesViewMode.Sorter or SlidesViewMode.Master) return;
        var caret = _surface.IsKeyboardFocused && Editor.Selection.Text is { IsEmpty: true } t ? t.Focus : (TextPosition?)null;
        foreach (var (text, body) in PresentationEditor.TextsOf(page))
        {
            if (!body.Paragraphs.Any(p => _errors.TryGetValue(p, out var e) && e.Length > 0) || PlaceOf(text) is not { } place) continue;
            dc.PushTransform(new MatrixTransform(place.To));
            PaintErrors(dc, body, place.Flow, caret is { } c && c.Text == text ? c : null);
            dc.Pop();
        }
    }

    /// <summary>The same for the notes, in the measures of their text; the word at the caret is still being typed.</summary>
    internal void PaintErrorsOfNotes(DrawingContext dc, TextBody body, ITextFlow flow, bool focused)
    {
        if (ChecksSpelling) PaintErrors(dc, body, flow, focused && IsInNotes && Editor.Selection.Text is { IsEmpty: true } t ? t.Focus : null);
    }

    private void PaintErrors(DrawingContext dc, TextBody body, ITextFlow flow, TextPosition? caret)
    {
        for (var n = 0; n < body.Paragraphs.Length; n++)
        {
            if (!_errors.TryGetValue(body.Paragraphs[n], out var errors)) continue;
            foreach (var e in errors)
            {
                // the word being typed is not wrong yet
                if (caret is { } c && c.Paragraph == n && c.Offset == e.Start + e.Length) continue;
                foreach (var line in flow.Lines)
                {
                    if (line.Paragraph != n || e.Start >= line.End || e.Start + e.Length <= line.Start) continue;
                    foreach (var r in flow.BoxesOf(new TextPoint(n, Math.Max(e.Start, line.Start)), new TextPoint(n, Math.Min(e.Start + e.Length, line.End))))
                        if (r.Width >= 1) Squiggle.Draw(dc, r.X, line.Box.Y + line.Baseline + 1.6, r.Width);
                }
            }
        }
    }

    private void ConnectSpelling(RibbonCommands c)
    {
        c.Add("slides.spelling.next", NextMisspelled, () => _services.Spelling is not null);
        Set<string>("slides.spelling.replace", w =>
        {
            if (_misspelled is not { } m) return;
            Editor.Group(SlideEditKind.Replace, () =>
            {
                Editor.Select(m.Range);
                Editor.TypeText(w);
            });
        });
        c.Choices("slides.spelling.replace", () => _misspelled is { } m && _services.Spelling is { } s ? [.. s.Suggest(m.Word, m.Language).Take(6).Select(static w => new RibbonChoice(w, w))] : []);
        c.Add("slides.spelling.add", () => Learn(static (s, m) => s.AddToDictionary(m.Word, m.Language)), () => _misspelled is not null);
        c.Add("slides.spelling.ignore", () => Learn(static (s, m) => s.Ignore(m.Word, m.Language)), () => _misspelled is not null);

        void Learn(Action<IDocumentSpelling, (TextRange Range, string Word, string Language)> what)
        {
            if (_misspelled is not { } m || _services.Spelling is not { } s) return;
            what(s, m);
            // the word may stand anywhere
            _errors.Clear();
            StartSpelling();
            _surface.RedrawOver();
            _notes?.Redraw();
        }
    }

    private IEnumerable<RibbonPart> SpellingParts()
    {
        _misspelled = ChecksSpelling && Editor.Selection.Text is { } t ? MisspelledAt(t.Start) : null;
        return _misspelled is null ? [] : [new ChoicesPart("slides.spelling.replace", 1, 240, 28), Rows(E("slides.spelling.add", "plus"), E("slides.spelling.ignore", "hide"), Line)];
    }
}
