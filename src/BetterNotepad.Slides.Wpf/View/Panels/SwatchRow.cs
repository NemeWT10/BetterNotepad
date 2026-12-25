using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Slides.Wpf.View.Panels;

/// <summary>A few colors to choose one from, for a field of a form (the palette would close the form it is opened from).</summary>
internal sealed class SwatchRow : FrameworkElement
{
    private const double Side = 26;

    private readonly List<Swatch> _items = [];

    public SwatchRow(IReadOnlyList<(Rgba Color, string Name)> colors, int selected)
    {
        Selected = selected;
        for (var i = 0; i < colors.Count; i++)
        {
            var index = i;
            var s = new Swatch(colors[i].Color, colors[i].Name, () => Selected == index, () =>
            {
                Selected = index;
                foreach (var x in _items) x.InvalidateVisual();
            });
            _items.Add(s);
            AddVisualChild(s);
        }
    }

    public int Selected { get; set; }

    protected override int VisualChildrenCount => _items.Count;

    protected override Visual GetVisualChild(int index) => _items[index];

    protected override Size MeasureOverride(Size availableSize)
    {
        foreach (var s in _items) s.Measure(new Size(Side, Side));
        return new Size(_items.Count * Side, Side);
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        for (var i = 0; i < _items.Count; i++) _items[i].Arrange(new Rect(i * Side, 0, Side, Side));
        return finalSize;
    }

    private sealed class Swatch : PressElement
    {
        private readonly Rgba _color;
        private readonly Func<bool> _on;
        private readonly Action _pick;

        public Swatch(Rgba color, string name, Func<bool> on, Action pick)
        {
            Label = name;
            (_color, _on, _pick) = (color, on, pick);
        }

        protected override (bool Can, bool? On) ToggleState => (true, _on());
        protected override AutomationControlType ControlType => AutomationControlType.RadioButton;
        protected override object? BuildTip() => Label;
        protected override Size MeasureOverride(Size availableSize) => new(Side, Side);
        protected override void Press(int part) => _pick();

        protected override void OnRender(DrawingContext dc)
        {
            var middle = new Point(Side / 2, Side / 2);
            dc.DrawRectangle(Brushes.Transparent, null, new Rect(RenderSize));
            dc.DrawEllipse(Skin.Solid(Color.FromRgb(_color.R, _color.G, _color.B)), Skin.Pen(Skin.BorderStrong, 1), middle, 7.5, 7.5);
            if (_on()) dc.DrawEllipse(null, Skin.Pen(Skin.Accent, 2), middle, 11, 11);
            else if (IsOver) dc.DrawEllipse(null, Skin.Pen(Skin.Dim, 1), middle, 11, 11);
            DrawFocus(dc, new Rect(RenderSize), 13);
        }
    }
}
