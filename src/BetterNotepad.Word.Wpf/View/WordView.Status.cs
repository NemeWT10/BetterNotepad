using System.Windows.Threading;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.View;

// Page, words, language and zoom for the status bar.
public sealed partial class WordView
{
    private int _words = -1;
    private CancellationTokenSource? _counting;
    private bool _statusPending;
    private WordViewStatus? _status;

    public WordViewStatus Status => _status ??= MakeStatus();

    private WordViewStatus MakeStatus()
    {
        var pages = _host.Pages.Count;
        var s = Editor.Selection;
        var language = Document.IsValid(s.Focus) ? LanguageAt(s.Focus) : null;
        return new WordViewStatus(pages == 0 ? 0 : CurrentPage + 1, pages, _words, s.IsEmpty ? 0 : Document.PartsOf(s).Sum(static p => CountWords(p.Paragraph.Text.AsSpan(p.From, p.To - p.From))), language, _surface.Zoom);
    }

    private string? LanguageAt(DocPosition at)
    {
        var p = Document.ParagraphAt(at);
        return Document.Styles.Resolve(p.PropsAt(Math.Max(0, at.Offset - 1)), Document.Styles.Resolve(p.Props).StyleId).Props.Lang;
    }

    private void RaiseStatus()
    {
        if (_statusPending) return;
        _statusPending = true;
        Dispatcher.BeginInvoke(DispatcherPriority.Background, () =>
        {
            _statusPending = false;
            if (_disposed) return;
            if (_words < 0 && _counting is null) CountWords();
            var now = MakeStatus();
            if (now == _status) return;
            _status = now;
            StatusChanged?.Invoke();
        });
    }

    /// <summary>Counts in the background; after an edit once typing has paused.</summary>
    private void CountWords()
    {
        _counting?.Cancel();
        var c = _counting = new CancellationTokenSource();
        var first = _words < 0;
        var d = Document;
        Task.Run(async () =>
        {
            if (!first) await Task.Delay(400, c.Token);
            var n = Count(d, c.Token).Words;
            await Dispatcher.InvokeAsync(() =>
            {
                if (c.IsCancellationRequested || _disposed) return;
                _words = n;
                RaiseStatus();
            }, DispatcherPriority.Background);
        }, c.Token);
    }

    /// <summary>What the word count dialog shows. Text boxes and footnotes count, headers and comments do not (as in Word).</summary>
    internal static (int Words, int Characters, int WithSpaces, int Paragraphs) Count(WordDocument d, CancellationToken cancel = default)
    {
        int words = 0, characters = 0, spaces = 0, paragraphs = 0;
        foreach (var story in d.AllStories())
        {
            if (d.Outside(story.Id).Kind is not (StoryKind.Body or StoryKind.Footnote or StoryKind.Endnote) || story.NoteType is not null) continue;
            foreach (var (_, p) in BlockTree.Paragraphs(story.Blocks, BlockPath.Root))
            {
                cancel.ThrowIfCancellationRequested();
                if (p.Text.Length == 0) continue;
                var any = false;
                words += CountWords(p.Text);
                foreach (var ch in p.Text)
                    if (ch is ' ' or '\u00A0') spaces++;
                    else if (ch >= ' ' && ch != Paragraph.Object)
                    {
                        characters++;
                        any = true;
                    }
                if (any) paragraphs++;
            }
        }
        return (words, characters, characters + spaces, paragraphs);
    }

    internal static int CountWords(ReadOnlySpan<char> text)
    {
        var n = 0;
        var inside = false;
        foreach (var c in text)
        {
            var gap = char.IsWhiteSpace(c) || c == Paragraph.Object;
            if (!gap && !inside) n++;
            inside = !gap;
        }
        return n;
    }
}
