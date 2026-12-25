using System.Windows;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.Layout;

/// <summary>Text that does not lie straight on the page: turned (vertical text, turned boxes), and where it is cut off.</summary>
/// <param name="Map">From the measures its boxes are given in to the page; null = they are those of the page.</param>
/// <param name="Cut">What can be seen, in the measures of the boxes.</param>
internal readonly record struct Placing(System.Windows.Media.Matrix? Map, Rect? Cut)
{
    /// <summary>Text turned around a point inside of this.</summary>
    public Placing Turned(double angle, Point around)
    {
        var m = System.Windows.Media.Matrix.Identity;
        m.RotateAt(angle, around.X, around.Y);
        return new Placing(Map is { } outer ? m * outer : m, null);
    }
}

/// <summary>Collects what stands on one page and turns filled areas into boxes with places on the page.</summary>
internal sealed class PageBuilder
{
    public List<LineBox> Lines { get; } = [];
    public List<ParagraphBox> Paragraphs { get; } = [];
    public List<TableBox> Tables { get; } = [];
    public List<Decoration> Decorations { get; } = [];
    public List<MarginText> Numbers { get; } = [];
    private readonly List<(FloatBox Box, long Order)> _ordered = [];

    /// <summary>Where the blocks of an area belong in the document.</summary>
    /// <param name="Of">Story and path of a block by its index in the filled list.</param>
    public readonly record struct Home(Func<int, (StoryId Story, BlockPath Path)> Of)
    {
        public static Home InStory(StoryId story) => new(b => (story, BlockPath.Of(b)));

        public static Home InCell(StoryId story, BlockPath cell) => new(b => (story, cell.Block(b)));
    }

    public void Add(FillResult r, double x, double y, Home home, Placing placing = default, bool repeated = false) => Add(r, x, y, home, null, repeated, placing);

    private void Add(FillResult r, double x, double y, Home home, CellBox? cell, bool repeated, Placing turning)
    {
        foreach (var f in r.Frames)
            Add(f.Content, x + f.Bounds.X, y + f.Bounds.Y, home, cell, repeated, turning);
        foreach (var item in r.Items)
        {
            var (story, path) = home.Of(item.Block);
            if (item is PlacedParagraph p) AddParagraph(p, x, y, story, path, cell, repeated, turning);
            else if (item is PlacedTable t) AddTable(t, x, y, story, path, repeated, turning);
        }
        foreach (var f in r.Floats)
        {
            var (story, path) = home.Of(f.Block);
            _ordered.Add((new FloatBox
            {
                Anchor = new DocPosition(story, path, f.Offset), Object = f.Object, Piece = f.Piece, Bounds = Rect.Offset(f.Bounds, x, y), BehindText = f.Place.Behind, Wrap = f.Place.Wrap,
                Origin = new Point(f.Origin.X + x, f.Origin.Y + y),
            }, f.Place.Order));
        }
    }

    private void AddParagraph(PlacedParagraph p, double x, double y, StoryId story, BlockPath path, CellBox? cell, bool repeated, Placing turning)
    {
        if (p.Lines.Count == 0) return;
        var f = p.Text.Format;
        double left = Math.Min(f.IndentStart, f.IndentStart + f.IndentFirst), top = p.Lines[0].Top, bottom = p.Lines[^1].Top + p.Lines[^1].Line.Height;
        if (f.RightToLeft) left = f.IndentEnd;
        var right = f.RightToLeft ? Math.Min(f.IndentStart, f.IndentStart + f.IndentFirst) : f.IndentEnd;
        var first = p.Lines[0].Line;
        var label = first.First && p.Text.Label is { } l ? new Rect(x + first.LabelLeft, y + top, l.Width, first.Height) : Rect.Empty;
        var box = new ParagraphBox
        {
            Story = story, Path = path, Paragraph = p.Text.Paragraph, Format = f, Shaped = p.Text, ColumnLeft = x, ColumnWidth = p.Width, Cell = cell, Repeated = repeated,
            Bounds = new Rect(x + left, y + top, Math.Max(0, p.Width - left - right), Math.Max(0, bottom - top)), Label = p.Text.Label?.Text, LabelBounds = label, HasStart = p.HasStart, HasEnd = p.HasEnd,
            BorderTop = p.BorderTop, BorderBottom = p.HasEnd ? p.BorderBottom : null, BorderBetween = p.BorderBetween, JoinedBelow = p.JoinedBelow, Collapsed = p.Collapsed, Map = turning.Map, Cut = turning.Cut,
        };
        var lines = new LineBox[p.Lines.Count];
        for (var i = 0; i < lines.Length; i++)
        {
            lines[i] = new LineBox(box, p.Lines[i].Line, x, y + p.Lines[i].Top);
            if (p.Lines[i].Line.SameRow) box.HasSplitRows = true;
        }
        box.Lines = lines;
        Paragraphs.Add(box);
        Lines.AddRange(lines);
    }

    private void AddTable(PlacedTable t, double x, double y, StoryId story, BlockPath path, bool repeated, Placing turning)
    {
        double left = x + t.Left, top = y + t.Top;
        var plan = t.Plan;
        var rows = new RowBox[t.Rows.Count];
        var edges = new double[plan.Edges.Length];
        for (var i = 0; i < edges.Length; i++) edges[i] = left + plan.Edges[i];
        var box = new TableBox
        {
            Story = story, Path = path, Table = plan.Table, Bounds = new Rect(left, top, plan.Width, Math.Max(0, t.Height)), ColumnEdges = edges, Rows = rows, Floating = t.Floating, Placed = t, Origin = new Point(left, top), Map = turning.Map,
        };
        Tables.Add(box);
        for (var i = 0; i < rows.Length; i++)
        {
            var r = t.Rows[i];
            var rowTop = top + r.Top;
            var row = rows[i] = new RowBox { Row = r.Row, Top = rowTop, Bottom = rowTop + r.Height, Repeated = r.Repeated, HasStart = r.HasStart, HasEnd = r.HasEnd };
            var cells = new List<CellBox>(r.Cells.Count);
            foreach (var c in r.Cells)
            {
                var at = c.Cell.At;
                var height = r.Height;
                // a merged cell reaches down over the rows that are on this page too
                for (var k = i + 1; k < rows.Length && t.Rows[k].Row < at.TopRow + at.Rows; k++) height += t.Rows[k].Height;
                var inset = plan.Spacing > 0 ? r.BorderTop : 0;
                var bounds = new Rect(left + c.Cell.X, rowTop + inset, c.Cell.Width, Math.Max(0, height - inset));
                double contentTop = c.ContentTop;
                if (at.Rows > 1 && c.Turn == 0)
                {
                    var free = height - c.ContentTop - c.Cell.MarginBottom - TableFiller.HeightOf(c.Content);
                    if (free > 0) contentTop += c.Cell.Props.VAlign switch { CellAlign.Center => free / 2, CellAlign.Bottom => free, _ => 0 };
                }
                var content = new Rect(bounds.X + c.Cell.MarginLeft, rowTop + contentTop, c.Cell.InnerWidth, Math.Max(0, bounds.Bottom - c.Cell.MarginBottom - rowTop - contentTop));
                var cell = new CellBox { Table = box, Row = at.Row, Cell = at.Cell, Column = at.Column, Span = at.Span, Rows = at.Rows, Bounds = bounds, Content = content };
                cells.Add(cell);
                var home = Home.InCell(story, path.CellOf(at.Row, at.Cell));
                var again = repeated || r.Repeated;
                switch (c.Turn)
                {
                    case 90:
                    {
                        var spare = Math.Max(0, content.Width - c.Content.Height) * (c.Cell.Props.VAlign switch { CellAlign.Center => 0.5, CellAlign.Bottom => 1, _ => 0 });
                        var o = new Point(content.Right - spare, content.Top);
                        Add(c.Content, o.X, o.Y, home, cell, again, turning.Turned(90, o));
                        break;
                    }
                    case 270:
                    {
                        var spare = Math.Max(0, content.Width - c.Content.Height) * (c.Cell.Props.VAlign switch { CellAlign.Center => 0.5, CellAlign.Bottom => 1, _ => 0 });
                        var o = new Point(content.Left + spare, bounds.Bottom - c.Cell.MarginBottom);
                        Add(c.Content, o.X, o.Y, home, cell, again, turning.Turned(270, o));
                        break;
                    }
                    default: Add(c.Content, content.X, content.Y, home, cell, again, turning); break;
                }
            }
            row.Cells = cells;
        }
    }

    public void Fill(Rect area, Rgba color) => Decorations.Add(new Decoration(area, color, Decoration.Fill, true));

    /// <summary>Only what was collected, as a page of the given size: the text of a shape.</summary>
    public PageLayout Alone(double width, double height, WordDocument document) => Alone(width, height, document.LastSection, document.Theme);

    public PageLayout Alone(double width, double height, SectionProps section, Theme theme) => new()
    {
        Index = 0, Number = 1, NumberText = "1", Width = width, Height = height, Section = section, SectionIndex = 0, Body = new Rect(0, 0, width, Math.Max(0, height)), HeaderArea = default, FooterArea = default,
        Lines = [.. Lines], Paragraphs = [.. Paragraphs], Tables = [.. Tables], Floats = FloatsInOrder(), Decorations = [.. Decorations], Picture = this, Theme = theme,
    };

    /// <summary>Drawings in their stacking order: those behind the text first.</summary>
    public FloatBox[] FloatsInOrder()
    {
        return [.. _ordered.OrderBy(f => f.Box.BehindText ? 0 : 1).ThenBy(f => f.Box.InHeaderOrFooter ? 0 : 1).ThenBy(f => f.Order).Select(f => f.Box)];
    }

}
