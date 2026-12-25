using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Office.Wpf.Ribbon;

namespace BetterNotepad.Office.Wpf.Controls;

/// <summary>An equation drawn by the code that draws it on the page, in the text color of the theme; smaller when the cell is.</summary>
public sealed record EquationLook(MathRow Content, double Size = 17) : ChoiceLook
{
    private static readonly MathFactory Factory = new();
    private (MathPiece Piece, Color Color)? _made;

    internal MathPiece Piece(Color color)
    {
        if (_made is { } m && m.Color == color) return m.Piece;
        var piece = Factory.Create(new MathEquation(Content), Size, color, true, double.PositiveInfinity);
        _made = (piece, color);
        return piece;
    }

    public override void Draw(DrawingContext dc, string label, Rect box, Skin skin, TextScale scale)
    {
        var p = Piece(Skin.ColorOf(skin.Text));
        if (p.Width <= 0 || p.Height <= 0) return;
        var k = Math.Min(1, Math.Min(box.Width / p.Width, box.Height / p.Height));
        dc.PushTransform(new MatrixTransform(k, 0, 0, k, scale.Snap(box.X + (box.Width - p.Width * k) / 2), scale.Snap(box.Y + (box.Height - p.Height * k) / 2)));
        p.Draw(dc);
        dc.Pop();
    }
}

/// <summary>The equation galleries as grids, one per captioned part, with cells as big as the part's biggest equation needs.</summary>
internal static class EquationCells
{
    private const double PanelWidth = 372;

    /// <summary>The parts of a category ("math.frac"), or with "" the ready equations.</summary>
    public static IEnumerable<(string? Heading, FrameworkElement Grid)> Of(EquationsPart part, MenuHost host, Color ink)
    {
        if (part.Category.Length == 0)
        {
            yield return (null, Grid(MathGallery.Equations, 540)); // whole equations are long: a wider panel, so few have to shrink
            yield break;
        }
        foreach (var g in MathGallery.Structures.First(c => c.Key == part.Category).Groups) yield return (host.Labels.Of(g.Key, g.Name), Grid(g.Items, PanelWidth));

        CellGrid Grid(IReadOnlyList<MathGalleryItem> items, double width)
        {
            double w = 52, h = 44;
            var choices = new List<RibbonChoice>(items.Count);
            foreach (var i in items)
            {
                var look = new EquationLook(i.Content);
                var piece = look.Piece(ink);
                (w, h) = (Math.Max(w, piece.Width + 26), Math.Max(h, piece.Height + 20));
                choices.Add(new RibbonChoice(i, host.Labels.Of(i.Key, i.Name), look));
            }
            // a very tall or wide one is drawn smaller rather than making every cell huge
            var columns = Math.Clamp((int)(width / Math.Min(w, width / 2)), 2, 6);
            return new CellGrid(host, part.Command, choices, columns, Math.Floor(width / columns), Math.Min(h, 84));
        }
    }

    /// <summary>All symbols for equations; the tooltip says what can be typed instead ("\alpha").</summary>
    public static IEnumerable<(string? Heading, FrameworkElement Grid)> Symbols(MathSymbolsPart part, MenuHost host)
    {
        foreach (var g in MathGallery.Symbols)
            yield return (host.Labels.Of(g.Key, g.Name), new CellGrid(host, part.Command, [.. g.Symbols.Select(static s => new RibbonChoice(s, MathSymbolGroup.Command(s) is { } c ? s + "   " + c : s, new SymbolLook(s)))], 11, 34, 34));
    }

    /// <summary>One symbol in the font of equations.</summary>
    private sealed record SymbolLook(string Symbol) : ChoiceLook
    {
        private static readonly Typeface Face = new(new FontFamily("Cambria Math, Segoe UI Symbol, Segoe UI"), FontStyles.Normal, FontWeights.Normal, FontStretches.Normal);

        public override void Draw(DrawingContext dc, string label, Rect box, Skin skin, TextScale scale)
        {
            var t = Txt.Make(Symbol, Face, 17, skin.Text, scale);
            // the font of equations has very tall lines: the glyph itself goes to the middle
            Txt.Line(dc, t, box.X + (box.Width - t.Width) / 2, box.Y + box.Height / 2, scale);
        }
    }
}

/// <summary>Captioned parts below each other, to scroll as one.</summary>
internal sealed class PartColumn : FrameworkElement
{
    private readonly List<FrameworkElement> _parts = [];

    public PartColumn(IEnumerable<(string? Heading, FrameworkElement Part)> parts)
    {
        foreach (var (heading, part) in parts)
        {
            if (heading is not null) Add(new HeadingLine(heading));
            Add(part);
        }
    }

    private void Add(FrameworkElement el)
    {
        _parts.Add(el);
        AddVisualChild(el);
    }

    protected override int VisualChildrenCount => _parts.Count;

    protected override Visual GetVisualChild(int index) => _parts[index];

    protected override Size MeasureOverride(Size availableSize)
    {
        double w = 0, h = 0;
        foreach (var p in _parts)
        {
            p.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
            (w, h) = (Math.Max(w, p.DesiredSize.Width), h + p.DesiredSize.Height);
        }
        return new Size(w, h);
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        double y = 0;
        foreach (var p in _parts)
        {
            p.Arrange(new Rect(0, y, finalSize.Width, p.DesiredSize.Height));
            y += p.DesiredSize.Height;
        }
        return finalSize;
    }
}
