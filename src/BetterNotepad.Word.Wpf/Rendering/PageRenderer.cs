using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;

namespace BetterNotepad.Word.Wpf.Rendering;

/// <summary>What a page is drawn like. Records compare by value: a drawing recorded with equal options can be kept.</summary>
public sealed record PageRenderOptions
{
    public static readonly PageRenderOptions Default = new();

    /// <summary>Changes every color of text, lines and fills (a dark page); pictures stay as they are. Null = as in the file.</summary>
    public Func<Color, Color>? Recolor { get; init; }

    /// <summary>The color of the paper under a page with <see cref="Recolor"/>: drawings change only what cannot be seen on it.</summary>
    public Color Paper { get; init; } = Colors.White;

    /// <summary>What automatic text is drawn with.</summary>
    public Color Text { get; init; } = Colors.Black;

    /// <summary>Strength of headers and footers while the body is edited (Word shows them paler); 1 = as they print.</summary>
    public double HeaderOpacity { get; init; } = 1;

    /// <summary>Strength of the body while a header or footer is edited.</summary>
    public double BodyOpacity { get; init; } = 1;
}

/// <summary>
/// Records a page as frozen drawing content. In points: the caller puts one transform (96/72 × zoom) around it. Works on any thread,
/// so the next pages can be recorded in the background; keep recordings only for visible pages.
/// </summary>
public static class PageRenderer
{
    /// <summary>Everything on the page except the paper itself.</summary>
    public static DrawingGroup Record(PageLayout page, PageRenderOptions? options = null)
    {
        var g = new DrawingGroup();
        using (var dc = g.Open()) Draw(page, dc, options);
        g.Freeze();
        return g;
    }

    public static void Draw(PageLayout page, DrawingContext dc, PageRenderOptions? options = null)
    {
        options ??= PageRenderOptions.Default;
        var text = new TextPainter(dc, options) { Theme = page.Theme };
        var lines = new BorderPainter(dc, text);
        if (options is { HeaderOpacity: 1, BodyOpacity: 1 })
        {
            Layer(null);
            return;
        }
        dc.PushOpacity(options.HeaderOpacity);
        Layer(true);
        dc.Pop();
        dc.PushOpacity(options.BodyOpacity);
        Layer(false);
        dc.Pop();

        // from back to front: drawings behind the text, fills, borders, text, drawings in front
        void Layer(bool? edges)
        {
            foreach (var f in page.Floats)
                if (f.BehindText && Mine(f.Anchor.Story)) Float(f);
            foreach (var t in page.Tables)
                if (Mine(t.Story)) lines.Table(t);
            foreach (var p in page.Paragraphs)
                if (Mine(p.Story)) Turned(p, () => lines.Paragraph(p));
            if (edges != true)
            {
                foreach (var d in page.Decorations) lines.Draw(d);
                foreach (var n in page.Numbers) text.Draw(n);
            }
            // the header first: programs that read a PDF take the text in the order it was drawn
            Text(true);
            Text(false);
            foreach (var f in page.Floats)
                if (!f.BehindText && Mine(f.Anchor.Story)) Float(f);

            void Text(bool header)
            {
                foreach (var p in page.Paragraphs)
                    if (Mine(p.Story) && p.Story.Kind == StoryKind.Header == header)
                        Turned(p, () =>
                        {
                            foreach (var line in p.Lines)
                            {
                                text.KeepsColors = options.Recolor is not null && p.Map is null && IsOverDrawing(page, Middle(line));
                                text.Draw(line);
                            }
                            text.KeepsColors = false;
                        });
            }

            bool Mine(StoryId s) => edges is null || edges == s.Kind is StoryKind.Header or StoryKind.Footer;
        }

        void Float(FloatBox f)
        {
            dc.PushTransform(new TranslateTransform(f.Bounds.X, f.Bounds.Y));
            text.KeepsColors = options.Recolor is not null && IsOverDrawing(page, new Point(f.Bounds.X + f.Bounds.Width / 2, f.Bounds.Y + f.Bounds.Height / 2), f);
            text.Draw(f.Piece);
            text.KeepsColors = false;
            dc.Pop();
        }

        void Turned(ParagraphBox p, Action draw)
        {
            // text higher than its row of exact height is cut at the row's edge
            var cut = p.Cell is { } c && p.Map is null && p.Bounds.Bottom > c.Bounds.Bottom + 0.5;
            if (cut)
            {
                var edge = new RectangleGeometry(p.Cell!.Bounds);
                edge.Freeze();
                dc.PushClip(edge);
            }
            if (p.Map is { } map) dc.PushTransform(new MatrixTransform(map));
            draw();
            if (p.Map is not null) dc.Pop();
            if (cut) dc.Pop();
        }
    }

    private static Point Middle(LineBox line) => new((line.XOf(line.Start) + line.XOf(line.CaretEnd)) / 2, line.Baseline - line.Height * 0.25);

    /// <summary>Whether a drawing with a fill or a picture lies there: behind the text, or below another drawing.</summary>
    private static bool IsOverDrawing(PageLayout page, Point at, FloatBox? below = null)
    {
        foreach (var f in page.Floats)
        {
            if (ReferenceEquals(f, below)) return false;
            if ((f.BehindText || below is { BehindText: false }) && f.Bounds.Contains(at) && DarkPaper.IsGround(f.Piece, new Point(at.X - f.Bounds.X, at.Y - f.Bounds.Y))) return true;
        }
        return false;
    }
}
