using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Wpf.Printing;

/// <summary>What was noticed about the slides that are printed.</summary>
/// <param name="Dark">So many have a dark background.</param>
/// <param name="Hidden">Hidden slides among those chosen.</param>
/// <param name="Silent">Slides without notes, asked for when notes are printed.</param>
/// <param name="Smallest">The size of the smallest writing that matters, in points on the paper; 0 = none.</param>
/// <param name="Better">Fewer slides per page with writing that can be read: how many, the size then, the pages.</param>
/// <param name="Turn">Turned the other way slides are larger by this share.</param>
internal sealed record PrintFacts(int Dark, IReadOnlyList<int> Hidden, IReadOnlyList<int> Silent, double Smallest, (int PerPage, double Size, int Pages)? Better, double Turn)
{
    /// <summary>Points on paper below which a slide's text cannot be read.</summary>
    private const double Readable = 5;

    public static PrintFacts Of(PrintSource source, SlidesPrintOptions o, IReadOnlyList<int> slides, IReadOnlyList<int> hidden, IReadOnlyList<int> silent, CancellationToken ct)
    {
        if (slides.Count == 0) return new PrintFacts(0, hidden, silent, 0, null, 0);
        var dark = 0;
        if (o.Layout != PrintedLayout.Outline && o.Ink != PrintInk.BlackAndWhite && !o.WhiteBackground)
            foreach (var i in slides)
            {
                ct.ThrowIfCancellationRequested();
                if (source.IsDark(source.Presentation.Slides[i])) dark++;
            }
        double smallest = 0, turn = 0;
        (int, double, int)? better = null;
        if (o.Layout is PrintedLayout.Slides or PrintedLayout.Handouts)
        {
            var lies = SheetBuilder.IsLandscape(o, source);
            double now = SheetBuilder.SlideWidth(o, source, lies), other = SheetBuilder.SlideWidth(o, source, !lies);
            turn = other / now - 1;
            if (o is { Layout: PrintedLayout.Handouts, PerPage: > 1 })
            {
                var size = slides.Select(i => TextSize(source, source.Presentation.Slides[i])).Where(static v => v > 0).DefaultIfEmpty(0).Min();
                smallest = size * now / source.SlideSize.Width;
                if (smallest is > 0 and < Readable)
                    foreach (var n in SlidesPrintOptions.Counts.Where(n => n < o.PerPage && n != 3).Reverse())
                    {
                        var fewer = o with { PerPage = n, Landscape = null };
                        var then = size * SheetBuilder.SlideWidth(fewer, source, SheetBuilder.IsLandscape(fewer, source)) / source.SlideSize.Width;
                        if (then < smallest * 1.1) continue;
                        better = (n, then, (slides.Count + n - 1) / n);
                        if (then >= Readable) break;
                    }
            }
        }
        return new PrintFacts(dark, hidden, silent, smallest, better, turn);
    }

    /// <summary>The smallest size of at least a few words on a slide; small print of the footers does not count.</summary>
    private static double TextSize(PrintSource source, Slide slide)
    {
        var look = PageResolver.Of(source.Presentation, slide);
        var letters = new SortedDictionary<double, int>();
        foreach (var shape in slide.AllShapes().OfType<AutoShape>())
        {
            if (shape.Hidden || shape.Placeholder is { IsFooter: true } || shape.Text is not { IsEmpty: false } text) continue;
            var styles = look.StylesOf(shape);
            var body = look.BodyOf(shape);
            var scale = body.Autofit == AutofitKind.Shrink ? body.FontScale : 1;
            foreach (var p in text.Paragraphs)
            {
                var from = 0;
                foreach (var span in p.Spans)
                {
                    var size = Math.Round(styles.Of(p, span.Props).Size * scale, 1);
                    letters[size] = letters.GetValueOrDefault(size) + span.End - from;
                    from = span.End;
                }
            }
        }
        var seen = 0;
        foreach (var (size, count) in letters)
            if ((seen += count) >= 12) return size;
        return 0;
    }
}

public sealed partial class SlidesPrintModel
{
    /// <summary>What the user may not have meant, the most costly first, each with the button that puts it right.</summary>
    private List<PrintNote> Remarks(Result r)
    {
        var (l, f, notes) = (Labels, r.Facts, new List<PrintNote>());
        if (f.Dark > 0)
            notes.Add(new PrintNote(f.Dark == r.Slides.Count ? L("dark.all") : l.Count("slides.dark", f.Dark), L("dark.why"), L("dark.fix"), () => Options = _options with { WhiteBackground = true }));
        if (f.Smallest is > 0 and < 5 && f.Better is var (count, size, pages))
            notes.Add(new PrintNote(l.Format("slides.small", l.Points(f.Smallest)), l.Format("slides.small.why", count, l.Points(size), l.Count("pages", pages)), l.Format("slides.small.fix", count), () => Options = _options with { PerPage = count, Landscape = null }));
        if (f.Turn > 0.15 && _options.Landscape is not null)
        {
            var to = r.Landscape ? "turn.portrait" : "turn.landscape";
            notes.Add(new PrintNote(L("turn"), l.Format("slides." + to, Math.Round(f.Turn * 100)), L(to + ".fix"), () => Options = _options with { Landscape = null }));
        }
        if (_options.Layout == PrintedLayout.Notes && f.Silent.Count > 0)
        {
            if (f.Silent.Count >= r.Slides.Count && r.Slides.All(f.Silent.Contains)) notes.Add(new PrintNote(L("nonotes.all"), L("nonotes.all.why"), L("nonotes.all.fix"), () => Options = _options with { Layout = PrintedLayout.Slides, Landscape = null }));
            else if (_options.OnlyWithNotes) notes.Add(new PrintNote(l.Count("slides.nonotes.left", f.Silent.Count), Numbers(f.Silent), L("nonotes.left.fix"), () => Options = _options with { OnlyWithNotes = false }) { Quiet = true });
            else notes.Add(new PrintNote(l.Count("slides.nonotes", f.Silent.Count), L("nonotes.why"), L("nonotes.fix"), () => Options = _options with { OnlyWithNotes = true }));
        }
        if (f.Hidden.Count > 0 && !_options.Hidden) notes.Add(new PrintNote(l.Count("slides.hidden", f.Hidden.Count), Numbers(f.Hidden), L("hidden.fix"), () => Options = _options with { Hidden = true }) { Quiet = true });
        return notes;

        string Numbers(IReadOnlyList<int> slides) => l.Format("slides.hidden.why", PageRanges.Show([.. slides.Select(i => Presentation.NumberOf(i) - 1)]));
    }
}
