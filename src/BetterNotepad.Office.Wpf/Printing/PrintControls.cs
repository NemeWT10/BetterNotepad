using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Icons;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>A field that shows a choice and opens the list of them.</summary>
internal sealed class DropField : PressElement
{
    private readonly Func<string> _text;
    private readonly Action<DropField> _open;

    public DropField(string label, Func<string> text, Action<DropField> open)
    {
        Label = label;
        (_text, _open) = (text, open);
        Height = 32;
    }

    protected override bool Expands => true;
    protected override AutomationControlType ControlType => AutomationControlType.ComboBox;
    protected override bool ActsOnDown(int part) => true;
    protected override void Press(int part) => _open(this);
    protected override object? BuildTip() => Txt.Width(_text(), Txt.Label, Scale) > ActualWidth - 36 ? _text() : null;
    protected override Size MeasureOverride(Size availableSize) => new(double.IsInfinity(availableSize.Width) ? 160 : availableSize.Width, 32);

    protected override void OnRender(DrawingContext dc)
    {
        var (skin, scale) = (Skin, Scale);
        if (!IsEnabled) dc.PushOpacity(0.38);
        dc.DrawRoundedRectangle(skin.Field, skin.Pen(IsOpen ? skin.Accent : skin.BorderStrong, 1), new Rect(0.5, 0.5, ActualWidth - 1, ActualHeight - 1), 8, 8);
        if (IsOver && !IsOpen) dc.DrawRoundedRectangle(skin.Hover, null, new Rect(RenderSize), 8, 8);
        Txt.Line(dc, Txt.Make(_text(), Txt.Label, skin.Text, scale, maxWidth: ActualWidth - 36), 10, ActualHeight / 2, scale);
        DrawChevron(dc, skin, skin.Dim, new Point(ActualWidth - 15, ActualHeight / 2 + 0.5), scale);
        DrawFocus(dc, new Rect(RenderSize), 8);
        if (!IsEnabled) dc.Pop();
    }
}

/// <summary>A small square button with an icon or a sign.</summary>
internal sealed class SignButton : PressElement
{
    private readonly Action _run;
    private readonly string _sign;

    /// <param name="sign">"minus", "plus", "left", "right", or the name of an icon.</param>
    public SignButton(string label, string sign, Action run, double size = 28)
    {
        Label = label;
        (_sign, _run, Width, Height) = (sign, run, size, size);
    }

    protected override void Press(int part) => _run();

    protected override void OnRender(DrawingContext dc)
    {
        var (skin, scale) = (Skin, Scale);
        if (!IsEnabled) dc.PushOpacity(0.32);
        if (IsOver && IsEnabled) dc.DrawRoundedRectangle(DownPart >= 0 ? skin.Pressed : skin.Hover, null, new Rect(RenderSize), 7, 7);
        double x = scale.Snap(ActualWidth / 2), y = scale.Snap(ActualHeight / 2);
        var pen = skin.Pen(skin.Text, 1.4);
        switch (_sign)
        {
            case "minus" or "plus":
                dc.DrawLine(pen, new Point(x - 4.5, y), new Point(x + 4.5, y));
                if (_sign == "plus") dc.DrawLine(pen, new Point(x, y - 4.5), new Point(x, y + 4.5));
                break;
            case "left" or "right":
                var d = _sign == "left" ? 1 : -1;
                dc.DrawLine(pen, new Point(x + 2.25 * d, y - 4.5), new Point(x - 2.25 * d, y));
                dc.DrawLine(pen, new Point(x - 2.25 * d, y), new Point(x + 2.25 * d, y + 4.5));
                break;
            default: IconArt.Draw(dc, _sign, new Point(x - 8, y - 8), 16, skin, scale.Dpi); break;
        }
        DrawFocus(dc, new Rect(RenderSize), 7);
        if (!IsEnabled) dc.Pop();
    }
}

/// <summary>A whole number between two signs, typed or stepped.</summary>
internal sealed class CountField : FrameworkElement
{
    private readonly TextBox _box = Fields.Bare();
    private readonly SignButton _less, _more;
    private readonly int _min, _max, _step;
    private readonly string _unit;
    private readonly Func<int> _value;
    private readonly Action<int> _set;

    public CountField(string label, string less, string more, string unit, int min, int max, int step, Func<int> value, Action<int> set)
    {
        (_unit, _min, _max, _step, _value, _set) = (unit, min, max, step, value, set);
        _less = new SignButton(less, "minus", () => Step(-1));
        _more = new SignButton(more, "plus", () => Step(1));
        _box.TextAlignment = TextAlignment.Center;
        System.Windows.Automation.AutomationProperties.SetName(_box, label);
        foreach (var c in new FrameworkElement[] { _less, _box, _more }) AddVisualChild(c);
        _box.LostKeyboardFocus += (_, _) => Take();
        _box.GotKeyboardFocus += (_, _) =>
        {
            _box.Text = _value().ToString(System.Globalization.CultureInfo.InvariantCulture);
            _box.SelectAll();
            InvalidateVisual();
        };
        _box.PreviewKeyDown += (_, e) =>
        {
            if (e.Key is Key.Up or Key.Down)
            {
                Take();
                Step(e.Key == Key.Up ? 1 : -1);
                e.Handled = true;
            }
            else if (e.Key == Key.Enter)
            {
                Take();
                _box.SelectAll();
                e.Handled = true;
            }
        };
        Height = 32;
        Refresh();
    }

    protected override int VisualChildrenCount => 3;
    protected override Visual GetVisualChild(int index) => index switch { 0 => _less, 1 => _box, _ => _more };

    public void Refresh()
    {
        if (!_box.IsKeyboardFocused) _box.Text = _value().ToString(System.Globalization.CultureInfo.InvariantCulture) + _unit;
        _less.IsEnabled = _value() > _min;
        _more.IsEnabled = _value() < _max;
    }

    private void Step(int by)
    {
        // to the next whole step: 87 % becomes 90 or 85
        var v = _value();
        var next = _step <= 1 ? v + by : by > 0 ? (v / _step + 1) * _step : (v - 1) / _step * _step;
        _set(Math.Clamp(next, _min, _max));
        if (_box.IsKeyboardFocused) _box.Text = _value().ToString(System.Globalization.CultureInfo.InvariantCulture);
        Refresh();
    }

    private void Take()
    {
        if (int.TryParse(_box.Text.Trim().TrimEnd('%').Trim(), out var v) && Math.Clamp(v, _min, _max) is var to && to != _value()) _set(to);
        Refresh();
        InvalidateVisual();
    }

    protected override void OnMouseWheel(MouseWheelEventArgs e)
    {
        if (!_box.IsKeyboardFocused) return; // the panel scrolls
        Step(Math.Sign(e.Delta));
        e.Handled = true;
    }

    protected override Size MeasureOverride(Size availableSize)
    {
        _less.Measure(availableSize);
        _more.Measure(availableSize);
        _box.Measure(new Size(60, 30));
        return new Size(double.IsInfinity(availableSize.Width) ? 120 : Math.Min(availableSize.Width, 124), 32);
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        _less.Arrange(new Rect(2, 2, 28, 28));
        _more.Arrange(new Rect(finalSize.Width - 30, 2, 28, 28));
        _box.Arrange(new Rect(30, 1, Math.Max(10, finalSize.Width - 60), 30));
        return finalSize;
    }

    protected override void OnRender(DrawingContext dc)
    {
        var skin = Skin.Of(this);
        dc.DrawRoundedRectangle(skin.Field, skin.Pen(_box.IsKeyboardFocused ? skin.Accent : skin.BorderStrong, 1), new Rect(0.5, 0.5, ActualWidth - 1, ActualHeight - 1), 8, 8);
    }
}

/// <summary>How large the print is, as small drawings: a table on a page, on one page, at full size, at a scale of one's own.</summary>
internal sealed class SizeTiles : FrameworkElement
{
    private const double High = 82;

    private readonly List<Tile> _tiles = [];

    public SizeTiles(TilesRow row)
    {
        for (var i = 0; i < row.Tiles.Count; i++)
        {
            var index = i;
            var t = new Tile(row.Tiles[i], () => row.Set(index), () => row.Selected() == index);
            _tiles.Add(t);
            AddVisualChild(t);
        }
        Height = High;
    }

    protected override int VisualChildrenCount => _tiles.Count;
    protected override Visual GetVisualChild(int index) => _tiles[index];

    public void Refresh()
    {
        foreach (var t in _tiles) t.InvalidateVisual();
    }

    protected override Size MeasureOverride(Size availableSize)
    {
        foreach (var t in _tiles) t.Measure(new Size(80, High));
        return new Size(double.IsInfinity(availableSize.Width) ? 320 : availableSize.Width, High);
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        double gap = 6, w = (finalSize.Width - gap * (_tiles.Count - 1)) / _tiles.Count;
        for (var i = 0; i < _tiles.Count; i++) _tiles[i].Arrange(new Rect(i * (w + gap), 0, w, High));
        return finalSize;
    }

    private sealed class Tile : PressElement
    {
        private readonly PrintTile _tile;
        private readonly Action _pick;
        private readonly Func<bool> _on;

        public Tile(PrintTile tile, Action pick, Func<bool> on)
        {
            Label = tile.Name;
            (_tile, _pick, _on) = (tile, pick, on);
        }

        protected override (bool Can, bool? On) ToggleState => (true, _on());
        protected override AutomationControlType ControlType => AutomationControlType.RadioButton;
        protected override void Press(int part) => _pick();
        protected override object? BuildTip() => _tile.Tip is null ? null : Tips.Make(_tile.Name, null, _tile.Tip);

        protected override void OnRender(DrawingContext dc)
        {
            var (skin, scale, on) = (Skin, Scale, _on());
            var box = new Rect(0.5, 0.5, ActualWidth - 1, ActualHeight - 1);
            dc.DrawRoundedRectangle(on ? skin.AccentSoft : skin.Field, skin.Pen(on ? skin.Accent : skin.BorderStrong, on ? 1.4 : 1), box, 9, 9);
            if (IsOver && !on) dc.DrawRoundedRectangle(DownPart >= 0 ? skin.Pressed : skin.Hover, null, box, 9, 9);
            Art(dc, skin, scale, scale.Snap(ActualWidth / 2), on);
            var (first, second) = Txt.TwoLines(_tile.Name, Txt.Small, scale);
            if (second is not null && Txt.Width(_tile.Name, Txt.Small, scale) <= ActualWidth - 8) (first, second) = (_tile.Name, null);
            var ink = on ? skin.Text : skin.Dim;
            var y = second is null ? 62 : 56;
            foreach (var line in new[] { first, second })
            {
                if (line is null) continue;
                var t = Txt.Make(line, Txt.Small, ink, scale, maxWidth: ActualWidth - 4, align: TextAlignment.Center);
                Txt.Line(dc, t, 2, y, scale);
                y += 13;
            }
            DrawFocus(dc, new Rect(RenderSize), 9);
        }

        /// <summary>A page with a table on it.</summary>
        private void Art(DrawingContext dc, Skin skin, TextScale scale, double x, bool on)
        {
            Brush line = on ? skin.AccentText : skin.Dim, soft = on ? skin.AccentSoft : skin.Hover;
            var pen = skin.Pen(line, 1.2);
            const double top = 11.5;
            switch (_tile.Art)
            {
                case "width": // as wide as the page, going on on the next one
                    dc.DrawRoundedRectangle(null, pen, new Rect(x - 11.5, top, 23, 29), 2.5, 2.5);
                    Table(x - 8.5, top + 4, 17, 25, 3, 5);
                    break;
                case "page": // everything small on one page
                    dc.DrawRoundedRectangle(null, pen, new Rect(x - 11.5, top, 23, 29), 2.5, 2.5);
                    Table(x - 8.5, top + 4, 17, 15, 4, 4);
                    break;
                case "full": // larger than the page
                    dc.DrawRoundedRectangle(null, pen, new Rect(x - 13.5, top, 23, 29), 2.5, 2.5);
                    Table(x - 10.5, top + 4, 24, 25, 3, 3);
                    break;
                case "slide": // one slide on a wide page
                    dc.DrawRoundedRectangle(null, pen, new Rect(x - 16.5, top + 3, 33, 23), 2.5, 2.5);
                    Slide(x - 12.5, top + 7, 25, 15);
                    break;
                case "handout": // several on one page
                    dc.DrawRoundedRectangle(null, pen, new Rect(x - 11.5, top, 23, 29), 2.5, 2.5);
                    for (var i = 0; i < 6; i++) Slide(x - 8.5 + 9.5 * (i % 2), top + 4 + 8 * (i / 2), 7.5, 5);
                    break;
                case "notes": // a slide with text below
                    dc.DrawRoundedRectangle(null, pen, new Rect(x - 11.5, top, 23, 29), 2.5, 2.5);
                    Slide(x - 8, top + 4, 16, 9.5);
                    for (var i = 0; i < 3; i++) dc.DrawRectangle(line, null, new Rect(x - 8, scale.Snap(top + 17 + 3.5 * i), i == 2 ? 9 : 16, 1));
                    break;
                case "outline": // only words
                    dc.DrawRoundedRectangle(null, pen, new Rect(x - 11.5, top, 23, 29), 2.5, 2.5);
                    for (var i = 0; i < 6; i++) dc.DrawRectangle(line, null, new Rect(i % 3 == 0 ? x - 8 : x - 4.5, scale.Snap(top + 5 + 3.6 * i), i % 3 == 0 ? 12 : 11, i % 3 == 0 ? 1.8 : 0.9));
                    break;
                default: // a slider
                    dc.DrawLine(pen, new Point(x - 13, top + 9), new Point(x + 13, top + 9));
                    dc.DrawLine(pen, new Point(x - 13, top + 20), new Point(x + 13, top + 20));
                    dc.DrawEllipse(skin.Field, pen, new Point(x + 4, top + 9), 3.6, 3.6);
                    dc.DrawEllipse(skin.Field, pen, new Point(x - 5, top + 20), 3.6, 3.6);
                    break;
            }

            void Slide(double left, double t, double w, double h) => dc.DrawRoundedRectangle(soft, skin.Pen(line, 0.9), new Rect(left, t, w, h), 1, 1);

            void Table(double left, double t, double w, double h, int columns, int rows)
            {
                dc.DrawRectangle(soft, null, new Rect(left, t, w, h));
                for (var i = 0; i <= rows; i++) dc.DrawRectangle(line, null, new Rect(left, scale.Snap(t + i * h / rows), w, i == 0 ? 1.6 : 0.7));
                for (var i = 1; i < columns; i++) dc.DrawRectangle(line, null, new Rect(scale.Snap(left + i * w / columns), t, 0.7, h));
            }
        }
    }
}

/// <summary>A remark with its button: a quiet card with a colored edge.</summary>
internal sealed class NoteCard : FrameworkElement
{
    private readonly PrintNote _note;
    private readonly TextButton? _fix;
    private readonly TextBlock _title, _detail;

    public NoteCard(PrintNote note)
    {
        _note = note;
        _title = Text(note.Title, Txt.Label, "Brush.Text");
        _title.FontWeight = FontWeights.SemiBold;
        _detail = Text(note.Detail ?? "", Txt.Small, "Brush.TextDim");
        _detail.LineHeight = 15;
        AddVisualChild(_title);
        AddVisualChild(_detail);
        if (note is { Button: { } b, Fix: { } f }) AddVisualChild(_fix = new TextButton(b, TextButton.Look.Secondary, f));
        Focusable = false;

        static TextBlock Text(string s, double size, string brush)
        {
            var t = new TextBlock { Text = s, FontFamily = Txt.Ui, FontSize = size, TextWrapping = TextWrapping.Wrap };
            t.SetResourceReference(TextBlock.ForegroundProperty, brush);
            return t;
        }
    }

    public PrintNote Note => _note;

    protected override int VisualChildrenCount => _fix is null ? 2 : 3;
    protected override Visual GetVisualChild(int index) => index switch { 0 => _title, 1 => _detail, _ => _fix! };

    protected override Size MeasureOverride(Size availableSize)
    {
        var w = (double.IsInfinity(availableSize.Width) ? 320 : availableSize.Width) - 50;
        _title.Measure(new Size(w, double.PositiveInfinity));
        _detail.Measure(new Size(w, double.PositiveInfinity));
        _fix?.Measure(new Size(w, 32));
        return new Size(w + 50, 12 + _title.DesiredSize.Height + (_note.Detail is null ? 0 : 3 + _detail.DesiredSize.Height) + (_fix is null ? 0 : 42) + 12);
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        var w = finalSize.Width - 50;
        double y = 12;
        _title.Arrange(new Rect(38, y, w, _title.DesiredSize.Height));
        y += _title.DesiredSize.Height + 3;
        _detail.Arrange(new Rect(38, y, w, _note.Detail is null ? 0 : _detail.DesiredSize.Height));
        _fix?.Arrange(new Rect(38, finalSize.Height - 12 - 32, Math.Min(w, _fix.DesiredSize.Width), 32));
        return finalSize;
    }

    protected override void OnRender(DrawingContext dc)
    {
        var skin = Skin.Of(this);
        var scale = TextScale.Of(this);
        dc.DrawRoundedRectangle(skin.Surface, skin.Pen(skin.Border, 1), new Rect(0.5, 0.5, ActualWidth - 1, ActualHeight - 1), 10, 10);
        IconArt.Draw(dc, _note.Quiet ? "info" : "warning", new Point(12, 12), 16, skin, scale.Dpi, _note.Quiet ? skin.Dim : skin.Warning);
    }
}
