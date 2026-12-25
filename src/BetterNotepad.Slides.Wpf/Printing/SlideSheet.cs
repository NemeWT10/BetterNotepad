using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.Rendering;

namespace BetterNotepad.Slides.Wpf.Printing;

/// <summary>A slide on a page: which one (its place in the presentation) and where.</summary>
internal readonly record struct PlacedSlide(int Index, Rect At);

/// <summary>Some lines of a text on a page.</summary>
/// <param name="At">Where the text's own (0, 0) lands.</param>
/// <param name="From">The stretch of the text that is shown, in its own measures.</param>
internal readonly record struct PlacedLines(ITextFlow Flow, Point At, double From, double To);

/// <summary>The notes of a slide on a page of their own size.</summary>
/// <param name="ToPage">From the notes page's measures to the paper's.</param>
/// <param name="From">The stretch of the notes that is shown, in the measures of the notes page; null = there is only one page of them.</param>
/// <param name="Up">How far a continued text moves up.</param>
internal sealed record PlacedNotes(NotesPage Page, Matrix ToPage, (double From, double To)? Lines, double Up, bool First);

/// <summary>One page of the print as data: where the slides are, what is written besides. It is drawn when it is needed, on any thread.</summary>
internal sealed class SlideSheet(PrintSource source, SlidesPrintOptions options, double width, double height)
{
    private static readonly Pen FramePen = new Pen(Brushes.Black, 0.5).Frozen(), RulePen = new Pen(new SolidColorBrush(Color.FromRgb(0x9A, 0x9A, 0x9A)).Frozen(), 0.5).Frozen();

    public double Width => width;
    public double Height => height;

    public List<PlacedSlide> Slides { get; } = [];
    public List<PlacedLines> Texts { get; } = [];
    public PlacedNotes? Notes { get; set; }

    /// <summary>Lines to write on.</summary>
    public List<(Point From, Point To)> Rules { get; } = [];

    /// <summary>Slides whose words stand here (outline, comments), and how far down they begin.</summary>
    public List<(int Index, double Top)> Words { get; } = [];

    /// <summary>The page belongs to a slide shown before: no bookmark leads here.</summary>
    public bool Continues { get; set; }

    public void Draw(DrawingContext dc)
    {
        if (Notes is { } n)
        {
            // the paper of the notes page lies under the slide
            if (options.Ink == PrintInk.Color && !IsWhite) Draw(dc, n);
            else dc.DrawDrawing(InkPainter.OnWhite(d => Draw(d, n), options.Ink));
        }
        foreach (var s in Slides) Draw(dc, s);
        foreach (var (a, b) in Rules) dc.DrawLine(RulePen, a, b);
        if (Texts.Count == 0) return;
        // formulas in the outline keep the colors they have on the slide
        if (options.Layout == PrintedLayout.Outline) dc.DrawDrawing(InkPainter.OnWhite(Written, options.Ink));
        else Written(dc);

        void Written(DrawingContext to)
        {
            foreach (var t in Texts)
            {
                to.PushClip(new RectangleGeometry(new Rect(-20, t.At.Y + t.From - 0.5, width + 40, Math.Max(0, t.To - t.From + 1))).Frozen());
                to.PushTransform(new TranslateTransform(t.At.X, t.At.Y).Frozen());
                t.Flow.Draw(to);
                to.Pop();
                to.Pop();
            }
        }
    }

    private bool IsWhite => options.WhiteBackground || options.Ink == PrintInk.BlackAndWhite;

    private void Draw(DrawingContext dc, PlacedSlide placed)
    {
        var slide = source.Presentation.Slides[placed.Index];
        var k = placed.At.Width / source.SlideSize.Width;
        using (PrintScope.IsOn ? PrintScope.Enter(PrintScope.PixelsPerPoint!.Value * 72 * k) : null)
        {
            var scene = source.Scene(slide, PrintScope.IsOn ? 1 : k);
            dc.PushTransform(new MatrixTransform(k, 0, 0, k, placed.At.X, placed.At.Y).Frozen());
            InkPainter.Draw(dc, scene, options.Ink, IsWhite, IsWhite && source.IsDark(slide), source.Hold);
            if (options.Comments) CommentPages.DrawMarks(dc, source, slide, options.Ink);
            dc.Pop();
        }
        if (options.HasFrame) dc.DrawRectangle(null, FramePen, placed.At);
    }

    private void Draw(DrawingContext dc, PlacedNotes notes)
    {
        var scene = source.Scene(notes.Page);
        dc.PushTransform(new MatrixTransform(notes.ToPage).Frozen());
        if (notes.First && scene.Backdrop is BackdropPiece backdrop)
        {
            if (!IsWhite) backdrop.DrawPaint(dc);
            SlideScene.Draw(dc, backdrop.Shapes);
        }
        foreach (var piece in scene.Shapes)
        {
            // the slide stands on the page already, and header and footer are those of the print
            if (piece.Shape.Placeholder is { } p && (p.Type == "sldImg" || p.IsFooter)) continue;
            var isBody = piece.Shape.Placeholder?.Type == "body" && piece.Text is not null;
            if (!isBody && !notes.First) continue;
            if (!isBody || notes.Lines is not var (from, to))
            {
                Put(piece.Draw);
                continue;
            }
            if (notes.First) Put(piece.DrawWithoutText);
            dc.PushTransform(new TranslateTransform(0, -notes.Up).Frozen());
            dc.PushClip(new RectangleGeometry(new Rect(-1000, from - 0.5, 10000, to - from + 1)).Frozen());
            Put(d =>
            {
                d.PushTransform(new MatrixTransform(piece.TextToShape).Frozen());
                piece.Text!.Draw(d);
                d.Pop();
            });
            dc.Pop();
            dc.Pop();

            void Put(Action<DrawingContext> draw)
            {
                dc.PushTransform(new MatrixTransform(piece.ToPage).Frozen());
                draw(dc);
                dc.Pop();
            }
        }
        dc.Pop();
    }
}

/// <summary>Texts below each other on as many pages as they need. A heading never stands alone at the end of a page.</summary>
internal sealed class TextColumn(double top, double bottom)
{
    /// <summary>What the current page has taken so far.</summary>
    private double _used;

    /// <summary>What ends up where: the page, the lines on it, and whether the text begins there.</summary>
    public List<(int Page, PlacedLines Lines, bool Begins)> Placed { get; } = [];

    public int Page { get; private set; }

    /// <param name="keep">So many first lines stay with the one after them.</param>
    public void Add(ITextFlow flow, double left, double before, int keep = 0)
    {
        if (_used > 0) _used += before;
        var lines = flow.Lines;
        // what is short stays together
        if (_used > 0 && flow.NeededHeight < (bottom - top) * 0.3 && top + _used + flow.NeededHeight > bottom) Turn();
        var first = 0;
        while (first < lines.Count)
        {
            var from = first == 0 ? 0 : lines[first].Box.Top;
            var last = first;
            while (last < lines.Count && top + _used + lines[last].Box.Bottom - from <= bottom) last++;
            // a text that would only begin here waits for the next page; one line is always taken
            if (last < lines.Count && (last == first || first == 0 && last <= keep) && _used > 0)
            {
                Turn();
                continue;
            }
            last = Math.Max(last, first + 1);
            var to = last == lines.Count ? Math.Max(flow.NeededHeight, lines[last - 1].Box.Bottom) : lines[last].Box.Top;
            Placed.Add((Page, new PlacedLines(flow, new Point(left, top + _used - from), from, last == lines.Count ? to : lines[last - 1].Box.Bottom), first == 0));
            _used += to - from;
            first = last;
            if (first < lines.Count) Turn();
        }
    }

    private void Turn()
    {
        Page++;
        _used = 0;
    }
}
