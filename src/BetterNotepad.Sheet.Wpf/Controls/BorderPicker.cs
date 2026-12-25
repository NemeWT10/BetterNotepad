using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Sheet.Wpf.Drawing;

namespace BetterNotepad.Sheet.Wpf.Controls;

/// <summary>Borders of cells: a kind of line and a color at the left, a picture of the cells at the right whose edges are switched with a click.</summary>
internal sealed class BorderPicker : StackPanel
{
    private static readonly LineKind[] Lines = [LineKind.Hair, LineKind.Dotted, LineKind.DashDotDot, LineKind.DashDot, LineKind.Dashed, LineKind.Thin, LineKind.MediumDashDotDot,
        LineKind.SlantDashDot, LineKind.MediumDashDot, LineKind.MediumDashed, LineKind.Medium, LineKind.Thick, LineKind.Double];
    private readonly Dictionary<BorderEdges, BorderLine> _start, _now;
    private readonly ListBox _lines;
    private readonly Preview _preview;
    private readonly Func<SheetColor> _color;

    /// <param name="edges">The lines as they are; the inner edges are only there when several cells are selected.</param>
    /// <param name="color">What the color field holds.</param>
    public BorderPicker(SheetLabels labels, IReadOnlyDictionary<BorderEdges, BorderLine> edges, UIElement colorField, Func<SheetColor> color, Func<SheetColor, Rgba> resolve)
    {
        (_start, _now, _color) = (new(edges), new(edges), color);
        Orientation = Orientation.Horizontal;
        _lines = FormFields.List(Lines.Select(static k => (object)new LineSample(k)), Array.IndexOf(Lines, LineKind.Thin), 130, 190);
        AutomationProperties.SetName(_lines, labels["border.line"]);
        for (var i = 0; i < Lines.Length; i++) AutomationProperties.SetName((LineSample)_lines.Items[i], labels["line." + Lines[i]]);
        var left = new StackPanel();
        left.Children.Add(_lines);
        left.Children.Add(new Border { Height = 8 });
        left.Children.Add(colorField);
        Children.Add(left);

        _preview = new Preview(this, resolve);
        AutomationProperties.SetName(_preview, labels["border.preview"]);
        var right = new StackPanel { Margin = new Thickness(16, 0, 0, 0) };
        var sets = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 0, 10) };
        foreach (var (id, set) in new (string, BorderEdges)[] { ("none", BorderEdges.None), ("outline", BorderEdges.Outline), ("inside", BorderEdges.InsideHorizontal | BorderEdges.InsideVertical) })
        {
            if (id == "inside" && !_now.ContainsKey(BorderEdges.InsideHorizontal) && !_now.ContainsKey(BorderEdges.InsideVertical)) continue;
            var b = Kit.Secondary(labels["border." + id], () => Set(set));
            (b.MinWidth, b.Margin) = (60, new Thickness(0, 0, 6, 0));
            sets.Children.Add(b);
        }
        right.Children.Add(sets);
        right.Children.Add(_preview);
        var single = new WrapPanel { Margin = new Thickness(0, 10, 0, 0), Width = 230 };
        foreach (var e in _now.Keys)
        {
            var b = Kit.Flat(Kit.Label(labels["border.edge." + e], size: 12), labels["border.edge." + e], () => Toggle(e));
            (b.Focusable, b.Padding) = (true, new Thickness(6, 0, 6, 0));
            single.Children.Add(b);
        }
        right.Children.Add(single);
        Children.Add(right);
    }

    /// <summary>Edges that are to have another line than before.</summary>
    public IEnumerable<(BorderEdges Edge, BorderLine Line)> Changes => _now.Where(e => _start[e.Key] != e.Value).Select(static e => (e.Key, e.Value));

    internal ListBox LineList => _lines;

    private BorderLine Line => new(Lines[Math.Max(0, _lines.SelectedIndex)], _color());

    /// <summary>All edges off, or some of them on.</summary>
    internal void Set(BorderEdges edges)
    {
        foreach (var e in _now.Keys.ToArray())
            if (edges == BorderEdges.None) _now[e] = default;
            else if (edges.HasFlag(e)) _now[e] = Line;
        _preview.InvalidateVisual();
    }

    /// <summary>The line of an edge goes when it is the chosen one already, else the edge gets it.</summary>
    internal void Toggle(BorderEdges edge)
    {
        if (!_now.TryGetValue(edge, out var old)) return;
        _now[edge] = old == Line ? default : Line;
        _preview.InvalidateVisual();
    }

    private sealed class LineSample : FrameworkElement
    {
        private readonly LineKind _kind;

        public LineSample(LineKind kind)
        {
            (_kind, Height, MinWidth) = (kind, 14, 96);
            Office.Wpf.Controls.Skin.Follow(this);
        }

        protected override void OnRender(DrawingContext dc)
        {
            var ink = (TryFindResource("Brush.Text") as SolidColorBrush)?.Color ?? Colors.Black;
            LinePainter.Draw(dc, _kind, Rgba.From(ink.A, ink.R, ink.G, ink.B), true, 7, 0, ActualWidth, 1, 0);
        }
    }

    /// <summary>Two by two cells (or one) on white paper with their lines.</summary>
    private sealed class Preview : FrameworkElement
    {
        private static readonly Rect Box = new(18, 14, 164, 92);
        private readonly BorderPicker _of;
        private readonly Func<SheetColor, Rgba> _resolve;

        public Preview(BorderPicker of, Func<SheetColor, Rgba> resolve)
        {
            (_of, _resolve, Width, Height, HorizontalAlignment, Cursor) = (of, resolve, 200, 120, HorizontalAlignment.Left, Cursors.Hand);
            SnapsToDevicePixels = true;
        }

        private static double Cx => Box.X + Box.Width / 2;

        private static double Cy => Box.Y + Box.Height / 2;

        protected override void OnRender(DrawingContext dc)
        {
            var rim = new Pen(TryFindResource("Brush.BorderStrong") as Brush ?? Brushes.Silver, 1);
            dc.DrawRoundedRectangle(Brushes.White, rim, new Rect(0.5, 0.5, Width - 1, Height - 1), 6, 6);
            // where lines can be: the cells stay visible without any
            var faint = Ink.Brush(Rgba.From(0xFF, 0xDD, 0xE0, 0xE8));
            dc.DrawRectangle(faint, null, new Rect(Box.X, Box.Y, Box.Width, 1));
            dc.DrawRectangle(faint, null, new Rect(Box.X, Box.Bottom - 1, Box.Width, 1));
            dc.DrawRectangle(faint, null, new Rect(Box.X, Box.Y, 1, Box.Height));
            dc.DrawRectangle(faint, null, new Rect(Box.Right - 1, Box.Y, 1, Box.Height));
            if (_of._now.ContainsKey(BorderEdges.InsideHorizontal)) dc.DrawRectangle(faint, null, new Rect(Box.X, Cy - 1, Box.Width, 1));
            if (_of._now.ContainsKey(BorderEdges.InsideVertical)) dc.DrawRectangle(faint, null, new Rect(Cx - 1, Box.Y, 1, Box.Height));
            var text = Ink.Brush(Rgba.From(0xFF, 0xC8, 0xCC, 0xD6));
            bool rows = _of._now.ContainsKey(BorderEdges.InsideHorizontal), columns = _of._now.ContainsKey(BorderEdges.InsideVertical);
            foreach (var x in columns ? new[] { Box.X + Box.Width / 4, Box.X + Box.Width * 3 / 4 } : [Cx])
                foreach (var y in rows ? new[] { Box.Y + Box.Height / 4, Box.Y + Box.Height * 3 / 4 } : [Cy]) dc.DrawRoundedRectangle(text, null, new Rect(x - 16, y - 3, 32, 6), 3, 3);
            foreach (var (edge, line) in _of._now)
            {
                if (!line.IsSet) continue;
                var c = _resolve(line.Color);
                switch (edge)
                {
                    case BorderEdges.Top: Across(Box.Y); break;
                    case BorderEdges.Bottom: Across(Box.Bottom); break;
                    case BorderEdges.InsideHorizontal: Across(Cy); break;
                    case BorderEdges.Left: Down(Box.X); break;
                    case BorderEdges.Right: Down(Box.Right); break;
                    case BorderEdges.InsideVertical: Down(Cx); break;
                    case BorderEdges.DiagonalDown: LinePainter.Diagonal(dc, line.Kind, c, Box.TopLeft, Box.BottomRight, 1); break;
                    case BorderEdges.DiagonalUp: LinePainter.Diagonal(dc, line.Kind, c, Box.BottomLeft, Box.TopRight, 1); break;
                }

                void Across(double y) => LinePainter.Draw(dc, line.Kind, c, true, y, Box.X, Box.Right, 1, 0);
                void Down(double x) => LinePainter.Draw(dc, line.Kind, c, false, x, Box.Y, Box.Bottom, 1, 0);
            }
        }

        protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
        {
            var p = e.GetPosition(this);
            var near = new (BorderEdges Edge, double Far)[]
            {
                (BorderEdges.Top, Math.Abs(p.Y - Box.Y)), (BorderEdges.Bottom, Math.Abs(p.Y - Box.Bottom)), (BorderEdges.Left, Math.Abs(p.X - Box.X)), (BorderEdges.Right, Math.Abs(p.X - Box.Right)),
                (BorderEdges.InsideHorizontal, Math.Abs(p.Y - Cy)), (BorderEdges.InsideVertical, Math.Abs(p.X - Cx)),
            }.Where(x => _of._now.ContainsKey(x.Edge)).MinBy(static x => x.Far);
            if (near.Far < 14) _of.Toggle(near.Edge);
            e.Handled = true;
        }
    }
}
