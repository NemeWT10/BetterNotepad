using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;

namespace BetterNotepad.Word.Wpf.View;

// Squiggles under misspelled words, and the marks for spaces, tabs and paragraph ends.
public sealed partial class WordView
{
    /// <summary>Errors per paragraph; an edited paragraph is a new object and so is checked again by itself.</summary>
    private readonly ConditionalWeakTable<Paragraph, SpellingError[]> _errors = [];
    private CancellationTokenSource? _spelling;

    private bool ChecksSpelling => _options.Spelling && _services.Spelling is not null && !_options.Compact;

    /// <summary>Checks the paragraphs in sight that were not checked yet, in the background, a moment after the last change.</summary>
    private void StartSpelling()
    {
        StopSpelling();
        if (!ChecksSpelling || Layout is not { } l || l.Document != Document) return;
        var (first, last) = _surface.Visible;
        var work = new List<(Paragraph Paragraph, List<(int From, int To, string Language)> Parts)>();
        for (var i = Math.Max(0, first - 1); i <= Math.Min(l.Pages.Count - 1, last + 1); i++)
            foreach (var box in l.Pages[i].AllParagraphs)
                if (box.Paragraph.Text.Length > 1 && !_errors.TryGetValue(box.Paragraph, out _)) work.Add((box.Paragraph, Languages(box.Paragraph, box.Format.StyleId)));
        if (work.Count == 0) return;
        var c = _spelling = new CancellationTokenSource();
        var checker = _services.Spelling!;
        Task.Run(async () =>
        {
            await Task.Delay(260, c.Token);
            foreach (var (p, parts) in work)
            {
                c.Token.ThrowIfCancellationRequested();
                var found = new List<SpellingError>();
                foreach (var (from, to, language) in parts)
                    if (checker.Supports(language))
                        foreach (var e in checker.Check(p.Text[from..to], language)) found.Add(new SpellingError(from + e.Start, e.Length));
                _errors.AddOrUpdate(p, [.. found]);
            }
            await Dispatcher.InvokeAsync(() =>
            {
                if (!c.IsCancellationRequested && !_disposed) _surface.RedrawOver();
            }, DispatcherPriority.Background);
        }, c.Token);
    }

    private void StopSpelling()
    {
        _spelling?.Cancel();
        _spelling = null;
    }

    /// <summary>Stretches of one language; text marked "no proofing" (code, names) is left out.</summary>
    private List<(int From, int To, string Language)> Languages(Paragraph p, string? style)
    {
        var list = new List<(int From, int To, string Language)>();
        var at = 0;
        foreach (var run in p.Runs)
        {
            var f = Document.Styles.Resolve(run.Props, style).Props;
            var language = f.NoProof == true || f.Hidden == true ? null : f.Lang ?? (Labels.Polish ? "pl-PL" : "en-US");
            if (language is not null)
            {
                if (list.Count > 0 && list[^1].To == at && list[^1].Language == language) list[^1] = list[^1] with { To = run.End };
                else list.Add((at, run.End, language));
            }
            at = run.End;
        }
        return list;
    }

    /// <summary>The misspelled word at a place.</summary>
    internal (DocRange Range, string Word, string Language)? MisspelledAt(DocPosition at)
    {
        if (!Document.IsValid(at)) return null;
        var p = Document.ParagraphAt(at);
        if (!_errors.TryGetValue(p, out var errors)) return null;
        foreach (var e in errors)
        {
            if (at.Offset < e.Start || at.Offset > e.Start + e.Length) continue;
            var named = LanguageAt(at.At(e.Start + 1)) ?? (Labels.Polish ? "pl-PL" : "en-US");
            return (new DocRange(at.At(e.Start), at.At(e.Start + e.Length)), p.Text.Substring(e.Start, e.Length), LanguageOf(p.Text, e, named));
        }
        return null;
    }

    /// <summary>The language of the sentence a word stands in: what the document names, unless the checker knows better.</summary>
    private string LanguageOf(string text, SpellingError e, string named)
    {
        if (_services.Spelling is not { } checker) return named;
        const string ends = ".!?\n\v\f";
        int from = e.Start, to = e.Start + e.Length;
        while (from > 0 && !ends.Contains(text[from - 1])) from--;
        while (to < text.Length && !ends.Contains(text[to])) to++;
        return checker.LanguageOf(text[from..to], named);
    }

    /// <summary>F7: to the next misspelled word after the selection, with the suggestions open.</summary>
    private void NextMisspelled()
    {
        if (_services.Spelling is null) return;
        if (!_options.Spelling) Change(_options with { Spelling = true });
        var from = Editor.Selection.End;
        var passed = false;
        // through the text, its boxes, headers and notes, from the caret on and around the end
        var stories = Document.AllStories().Where(static s => s.NoteType is null && s.Id.Kind != StoryKind.Comment).Select(static s => s.Id).ToList();
        foreach (var round in new[] { 0, 1 })
            foreach (var (story, (path, p)) in stories.SelectMany(s => Document.Paragraphs(s), static (s, x) => (s, x)))
            {
                if (round == 0 && !passed && (story != from.Story || path != from.Path)) continue;
                var here = round == 0 && !passed;
                passed = true;
                if (!_errors.TryGetValue(p, out var errors))
                {
                    var list = new List<SpellingError>();
                    foreach (var (a, b, language) in Languages(p, Document.Styles.Resolve(p.Props).StyleId))
                        if (_services.Spelling.Supports(language))
                            foreach (var e in _services.Spelling.Check(p.Text[a..b], language)) list.Add(new SpellingError(a + e.Start, e.Length));
                    _errors.AddOrUpdate(p, errors = [.. list]);
                }
                foreach (var e in errors)
                {
                    if (here && e.Start < from.Offset) continue;
                    var at = new DocPosition(story, path, e.Start);
                    GoTo(new DocRange(at, at.At(e.Start + e.Length)));
                    Dispatcher.BeginInvoke(DispatcherPriority.Background, OpenContextAtCaret);
                    return;
                }
            }
        _services.Notify(Labels["spelling.done"], false);
    }

    private void PaintSpelling(DrawingContext dc, PageLayout page)
    {
        if (!ChecksSpelling) return;
        var caret = _surface.IsKeyboardFocused && Editor.Selection.IsEmpty ? Editor.Caret : (DocPosition?)null;
        foreach (var box in page.AllParagraphs)
        {
            if (box.Repeated || !_errors.TryGetValue(box.Paragraph, out var errors) || errors.Length == 0) continue;
            In(dc, box, () => Errors(box, errors));
        }

        void Errors(ParagraphBox box, SpellingError[] errors)
        {
            foreach (var e in errors)
            {
                // the word being typed is not wrong yet
                if (caret is { } c && c.Story == box.Story && c.Path == box.Path && c.Offset == e.Start + e.Length) continue;
                foreach (var line in box.Lines)
                {
                    if (e.Start >= line.End || e.Start + e.Length <= line.Start) continue;
                    foreach (var r in line.Cover(e.Start, e.Start + e.Length))
                    {
                        if (r.Width < 1) continue;
                        var y = line.Baseline + 1.6;
                        Squiggle.Draw(dc, r.X, y, r.Width);
                    }
                }
            }
        }
    }

    // ───────────── formatting marks ─────────────

    private void PaintMarks(DrawingContext dc, PageLayout page, Skin skin)
    {
        var c = Skin.ColorOf(skin.Accent);
        var ink = Skin.Solid(Color.FromArgb(0xB4, c.R, c.G, c.B));
        var pen = new Pen(ink, 0.7) { StartLineCap = PenLineCap.Round, EndLineCap = PenLineCap.Round, LineJoin = PenLineJoin.Round };
        pen.Freeze();
        foreach (var line in page.AllLines)
        {
            if (line.Paragraph.Repeated || line.Paragraph.Story.Kind != StoryKind.Body && Document.Get(line.Paragraph.Story)?.NoteType is not null) continue;
            In(dc, line.Paragraph, () => Marks(line));
        }

        void Marks(LineBox line)
        {
            var text = line.Paragraph.Paragraph.Text;
            var size = Math.Clamp(line.Height * 0.62, 5, 16);
            var middle = line.Baseline - size * 0.3;
            for (var i = line.Start; i < line.End; i++)
                switch (text[i])
                {
                    case ' ' or '\u00A0':
                        double x = line.XOf(i), next = i + 1 <= line.CaretEnd ? line.XOf(i + 1) : x + 2.5;
                        if (text[i] == ' ') dc.DrawEllipse(ink, null, new Point((x + next) / 2, middle), 0.75, 0.75);
                        else dc.DrawEllipse(null, pen, new Point((x + next) / 2, line.Baseline - size * 0.6), 1, 1);
                        break;
                    case '\t':
                        double a = line.XOf(i) + 1, b = Math.Max(a + 4, line.XOf(Math.Min(i + 1, line.CaretEnd)) - 1);
                        b = Math.Min(b, a + 14);
                        dc.DrawLine(pen, new Point(a, middle), new Point(b, middle));
                        dc.DrawLine(pen, new Point(b - 2, middle - 1.8), new Point(b, middle));
                        dc.DrawLine(pen, new Point(b - 2, middle + 1.8), new Point(b, middle));
                        break;
                    case '\n':
                        double l = line.XOf(i) + 2;
                        dc.DrawLine(pen, new Point(l + 6, middle - 2.5), new Point(l + 6, middle + 0.5));
                        dc.DrawLine(pen, new Point(l + 6, middle + 0.5), new Point(l, middle + 0.5));
                        dc.DrawLine(pen, new Point(l + 2, middle - 1.5), new Point(l, middle + 0.5));
                        dc.DrawLine(pen, new Point(l + 2, middle + 2.5), new Point(l, middle + 0.5));
                        break;
                    case '\f' or '\v': Break(line, line.XOf(i) + 3, Labels[text[i] == '\f' ? "marks.page" : "marks.column"]); break;
                }
            if (!line.IsLast) return;
            if (line.Paragraph.Paragraph.Section is not null) Break(line, line.XOf(line.CaretEnd) + 3, Labels["marks.section"]);
            else Pilcrow(line.XOf(line.CaretEnd) + 1.2, line.Baseline, size);
        }

        void Pilcrow(double x, double baseline, double size)
        {
            double top = baseline - size * 0.72, w = size * 0.42;
            var g = new StreamGeometry();
            using (var s = g.Open())
            {
                s.BeginFigure(new Point(x + w * 0.72, top), true, true);
                s.LineTo(new Point(x + w * 0.5, top), false, false);
                s.ArcTo(new Point(x + w * 0.5, top + size * 0.4), new Size(w * 0.5, size * 0.2), 0, false, SweepDirection.Counterclockwise, false, false);
                s.LineTo(new Point(x + w * 0.72, top + size * 0.4), false, false);
            }
            g.Freeze();
            dc.DrawGeometry(ink, null, g);
            dc.DrawLine(pen, new Point(x + w * 0.7, top + 0.3), new Point(x + w * 0.7, baseline + size * 0.1));
            dc.DrawLine(pen, new Point(x + w * 1.08, top + 0.3), new Point(x + w * 1.08, baseline + size * 0.1));
            dc.DrawLine(pen, new Point(x + w * 0.5, top + 0.35), new Point(x + w * 1.25, top + 0.35));
        }

        void Break(LineBox line, double from, string text)
        {
            var to = line.Paragraph.ColumnLeft + line.Paragraph.ColumnWidth;
            if (to - from < 30) to = from + 30;
            var t = Txt.Make(text, 7, ink, new TextScale(_surface.Scale, TextFormattingMode.Ideal));
            double y = line.Baseline - line.Height * 0.25, middle = (from + to) / 2, room = t.Width / 2 + 4;
            var dots = new Pen(ink, 0.6) { DashStyle = new DashStyle([1.5, 2], 0) };
            dots.Freeze();
            if (to - from > t.Width + 20)
            {
                dc.DrawLine(dots, new Point(from, y), new Point(middle - room, y));
                dc.DrawLine(dots, new Point(middle + room, y), new Point(to, y));
                dc.DrawText(t, new Point(middle - t.Width / 2, y - t.Height / 2));
            }
            else dc.DrawLine(dots, new Point(from, y), new Point(to, y));
        }
    }
}
