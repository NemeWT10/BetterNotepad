using System.Text;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Wpf;
using BetterNotepad.Slides.Wpf.Typesetting;

namespace SlidesCompare;

/// <summary>One text of a slide as we lay it out, with the way from its measures to the slide.</summary>
internal sealed record PlacedText(int Shape, int Row, int Column, TextFlow Flow, Matrix ToSlide, double Rotation)
{
    public IEnumerable<string> Lines()
    {
        foreach (var l in Flow.Lines)
        {
            var t = Flow.Paragraphs[l.Paragraph].Shaped;
            var sb = new StringBuilder();
            for (var i = l.Start; i < l.End; i++)
                sb.Append(t.Text[i] switch { TextParagraph.LineBreak => "", TextParagraph.Object => t.PieceAt(i).Shown?.Text ?? "\uFFFC", var c => c.ToString() });
            yield return sb.ToString();
        }
    }
}

/// <summary>Lays out all texts of a slide the way the drawing code does: groups, text areas of shapes, tables with rows that grow.</summary>
internal static class SlideTexts
{
    public static List<PlacedText> Of(OfficePackage package, Presentation deck, int index, TextLayouter layouter)
    {
        var slide = deck.Slides[index];
        var resolver = PageResolver.Of(deck, slide);
        var list = new List<PlacedText>();
        foreach (var s in slide.Shapes) Add(s, Matrix.Identity, 0, false);
        return list;

        // text is never mirrored, but turned upside down with what is flipped from top to bottom
        void Add(Shape shape, Matrix toSlide, double turned, bool upside)
        {
            var box = resolver.BoxOf(shape);
            switch (shape)
            {
                case GroupShape g:
                    var child = g.ChildBox;
                    var m = Matrix.Identity;
                    m.Translate(-child.X, -child.Y);
                    m.Scale(child.Width == 0 ? 1 : (double)box.Width / child.Width, child.Height == 0 ? 1 : (double)box.Height / child.Height);
                    m.Translate(box.X, box.Y);
                    if (box.FlipH || box.FlipV) m.ScaleAt(box.FlipH ? -1 : 1, box.FlipV ? -1 : 1, box.CenterX, box.CenterY);
                    if (box.Rotation != 0) m.RotateAt(box.Rotation, box.CenterX, box.CenterY);
                    foreach (var c in g.Children) Add(c, m * toSlide, turned + box.Rotation, upside != box.FlipV);
                    break;
                case AutoShape { Text: { } text } auto:
                    // the shape's box on the slide, its size with the scale of the groups
                    double w = Units.EmuToPt(box.Width) * Length(toSlide, 1, 0), h = Units.EmuToPt(box.Height) * Length(toSlide, 0, 1);
                    var look = resolver.LookOf(shape);
                    var area = look.Geometry.Compute(w, h, look.Adjusts).Text;
                    var center = toSlide.Transform(new Point(box.CenterX, box.CenterY));
                    var rotation = turned + box.Rotation + (box.FlipV != upside ? 180 : 0);
                    var room = new Size(Math.Max(0, area.Width), Math.Max(0, area.Height));
                    var flow = layouter.Make(new TextRequest(text, resolver.StylesOf(auto), resolver.BodyOf(auto), room)
                    {
                        Package = package, Part = slide.Part, SlideNumber = deck.NumberOf(index), Now = DateTime.Now, ShapeRotation = turned + box.Rotation, IsTitle = shape.Placeholder?.IsTitle == true,
                    });
                    var place = Matrix.Identity;
                    place.Translate((box.FlipH != box.FlipV ? w - area.Right : area.Left) - w / 2, area.Top - h / 2);
                    place.Rotate(rotation);
                    place.Translate(Units.EmuToPt(1) * center.X, Units.EmuToPt(1) * center.Y);
                    list.Add(new PlacedText(shape.Id, 0, 0, flow, place, rotation));
                    break;
                case TableShape table: AddTable(table, box, toSlide); break;
            }
        }

        void AddTable(TableShape shape, ShapeBox box, Matrix toSlide)
        {
            var table = shape.Table;
            var look = resolver.LookOf(table);
            var origin = toSlide.Transform(new Point(box.X, box.Y));
            double y = Units.EmuToPt(1) * origin.Y;
            for (var r = 0; r < table.Rows.Length; r++)
            {
                var height = Units.EmuToPt(table.Rows[r].Height);
                for (var pass = 0; pass < 2; pass++)
                {
                    var x = Units.EmuToPt(1) * origin.X;
                    for (var c = 0; c < table.Columns.Length && c < table.Rows[r].Cells.Length; c++)
                    {
                        var cell = table.Rows[r].Cells[c];
                        double width = 0, all = height;
                        for (var k = c; k < Math.Min(table.Columns.Length, c + cell.ColumnSpan); k++) width += Units.EmuToPt(table.Columns[k].Width);
                        for (var k = r + 1; k < Math.Min(table.Rows.Length, r + cell.RowSpan); k++) all += Units.EmuToPt(table.Rows[k].Height);
                        if (!cell.IsCovered)
                        {
                            var cl = look[r, c];
                            var vertical = cl.Body.Direction != "horz";
                            var flow = layouter.Make(new TextRequest(cell.Text, cl.Styles, cl.Body, new Size(width, pass == 0 && !vertical ? double.PositiveInfinity : all)) { Package = package, Part = slide.Part, SlideNumber = deck.NumberOf(index), Now = DateTime.Now });
                            if (pass == 0)
                            {
                                if (!vertical && cell.RowSpan == 1) height = Math.Max(height, flow.NeededHeight);
                            }
                            else list.Add(new PlacedText(shape.Id, r + 1, c + 1, flow, new Matrix(1, 0, 0, 1, x, y), 0));
                        }
                        x += Units.EmuToPt(table.Columns[c].Width);
                    }
                }
                y += height;
            }
        }

        static double Length(Matrix m, double x, double y) => m.Transform(new Vector(x, y)).Length;
    }
}
