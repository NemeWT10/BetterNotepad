using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.Rendering;

namespace BetterNotepad.Slides.Wpf.Printing;

/// <summary>What can be clicked on a slide, in its own measures: an address, or another slide (its place in the presentation).</summary>
internal readonly record struct SlideLink(Rect Area, string? Url, int Slide);

/// <summary>Finds the links of shapes, pictures, texts and table cells, those of the layout and master too.</summary>
internal static class SlideLinks
{
    public static List<SlideLink> Of(ISlideScene scene, Presentation presentation, OfficePackage package, int index)
    {
        var found = new List<SlideLink>();
        var page = new Rect(0, 0, scene.Width, scene.Height);
        if (scene.Backdrop is BackdropPiece backdrop)
            foreach (var p in backdrop.Shapes) Shape(p, p.Key.Look.Part);
        foreach (var p in scene.Shapes) Shape(p, scene.Page.Part);
        return found;

        void Shape(IShapePiece piece, string part)
        {
            if (piece.Shape.Click is { } click) Add(new Rect(0, 0, piece.Width, piece.Height), piece.ToPage, click, part);
            if (piece.Text is { } flow && piece.Shape is AutoShape { Text: { } text }) Text(flow, text, piece.TextToShape * piece.ToPage, part);
            if (piece.Table is { } table && piece.Shape is TableShape { Table: var cells })
                for (var r = 0; r < cells.Rows.Length; r++)
                    for (var c = 0; c < cells.Rows[r].Cells.Length; c++)
                    {
                        if (cells[r, c].IsCovered) continue;
                        var box = table.CellBox(r, c);
                        Text(table.CellText(r, c), cells[r, c].Text, new Matrix(1, 0, 0, 1, box.X, box.Y) * piece.ToPage, part);
                    }
            foreach (var child in piece.Children) Shape(child, part);
        }

        void Text(ITextFlow flow, TextBody text, Matrix toPage, string part)
        {
            for (var i = 0; i < text.Paragraphs.Length; i++)
            {
                var from = 0;
                LinkTarget? link = null;
                foreach (var span in text.Paragraphs[i].Spans)
                {
                    var own = span.Props.Values.Click;
                    var start = from;
                    from = span.End;
                    if (own is null) continue;
                    link = own;
                    foreach (var box in flow.BoxesOf(new TextPoint(i, start), new TextPoint(i, span.End))) Add(box, toPage, link, part);
                }
            }
        }

        void Add(Rect area, Matrix toPage, LinkTarget link, string part)
        {
            var (url, slide) = Target(link, part);
            if (url is null && slide < 0) return;
            var seen = Rect.Intersect(Rect.Transform(area, toPage), page);
            if (seen.IsEmpty || seen.Width < 0.5 || seen.Height < 0.5) return;
            // a link of several runs stays one
            if (found.Count > 0 && found[^1] is var last && last.Url == url && last.Slide == slide && Math.Abs(last.Area.Y - seen.Y) < 1 && Math.Abs(last.Area.Height - seen.Height) < 1 && Math.Abs(last.Area.Right - seen.X) < 1.5) found[^1] = last with { Area = Rect.Union(last.Area, seen) };
            else found.Add(new SlideLink(seen, url, slide));
        }

        (string? Url, int Slide) Target(LinkTarget link, string part)
        {
            var action = link.Action ?? "";
            var count = presentation.Slides.Length;
            if (action.StartsWith("ppaction://hlinkshowjump", StringComparison.OrdinalIgnoreCase))
            {
                var to = action[(action.IndexOf("jump=", StringComparison.OrdinalIgnoreCase) + 5)..].ToLowerInvariant() switch { "firstslide" => 0, "lastslide" => count - 1, "nextslide" => index + 1, "previousslide" => index - 1, _ => -1 };
                return (null, to < count ? to : -1);
            }
            if (package.RelById(part, link.RelId) is not { } rel) return (null, -1);
            if (!rel.External) return (null, rel.Kind == "slide" ? presentation.IndexOf(rel.Target) : -1);
            return action.Length == 0 && rel.Target.Length > 0 && rel.Target[0] != '#' ? (rel.Target, -1) : (null, -1);
        }
    }
}
