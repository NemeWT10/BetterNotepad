using System.Globalization;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Ribbon;

namespace BetterNotepad.Office.Wpf.Controls;

/// <summary>
/// The palette: automatic / none, the theme's colors with lighter and darker steps, standard and recent colors, and on a second page any
/// color by field, hue bar or hex. Picks run the command with a <see cref="RibbonColor"/>.
/// </summary>
internal sealed class ColorPanel : FrameworkElement, IFocusTarget
{
    private const double Pitch = 25, Dot = 20, PanelWidth = Pitch * 10;
    private static readonly string[] Slots = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"];
    private static readonly (string Name, uint Rgb)[] Standard =
    [
        ("darkred", 0xC00000), ("red", 0xFF0000), ("orange", 0xFFC000), ("yellow", 0xFFFF00), ("lightgreen", 0x92D050), ("green", 0x00B050), ("lightblue", 0x00B0F0), ("blue", 0x0070C0), ("darkblue", 0x002060), ("purple", 0x7030A0),
    ];
    private readonly MenuHost _host;
    private readonly string _command, _empty;
    private readonly RibbonColor? _now;
    private readonly List<(FrameworkElement El, Rect At)> _children = [];
    private readonly Dictionary<double, string> _headings = [];
    private double _height;

    public ColorPanel(ColorsPart part, MenuHost host)
    {
        (_host, _command, _empty) = (host, part.Command, part.Empty);
        _now = host.Commands.State(part.Command).Value as RibbonColor;
        ShowPalette();
    }

    internal static bool IsStandard(Rgba c) => Standard.Any(s => (s.Rgb | 0xFF000000) == c.Value);

    private void ShowPalette()
    {
        var l = _host.Labels;
        Clear();
        double y = 0;
        Put(new TextButton(l[_empty], TextButton.Look.Link, () => Pick(RibbonColor.None), _empty == "color.auto" ? "font" : "eraser") { Left = true }, new Rect(-2, y, PanelWidth + 2, 32));
        y += 34;
        Heading("color.theme");
        for (var c = 0; c < Slots.Length; c++)
        {
            var slot = Slots[c];
            var rgb = _host.Theme.Color(slot) ?? Rgba.Black;
            var name = l["color." + slot];
            Add(new RibbonColor(rgb, slot), name, c, y);
            var tints = Tints(rgb);
            for (var r = 0; r < tints.Length; r++)
                Add(new RibbonColor(ColorMath.ExcelTint(rgb, tints[r]), slot, tints[r]), string.Format(CultureInfo.CurrentCulture, l[tints[r] > 0 ? "color.lighter" : "color.darker"], name, Math.Round(Math.Abs(tints[r]) * 100)), c, y + Pitch + 5 + r * Pitch);
        }
        y += 6 * Pitch + 5;
        Heading("color.standard");
        for (var c = 0; c < Standard.Length; c++) Add(new RibbonColor(new Rgba(Standard[c].Rgb | 0xFF000000)), l["color." + Standard[c].Name], c, y);
        y += Pitch;
        if (_host.Memory.Colors.Count > 0)
        {
            Heading("color.recent");
            for (var c = 0; c < Math.Min(10, _host.Memory.Colors.Count); c++) Add(new RibbonColor(_host.Memory.Colors[c]), "#" + _host.Memory.Colors[c].Hex, c, y);
            y += Pitch;
        }
        y += 4;
        Put(new TextButton(l["color.custom"], TextButton.Look.Link, ShowMixer, "palette") { Left = true }, new Rect(-2, y, PanelWidth + 2, 32));
        _height = y + 32;
        Changed();

        void Heading(string key)
        {
            _headings[y] = l[key];
            y += 24;
        }

        void Add(RibbonColor color, string name, int column, double top)
        {
            var marked = _now is { Color: not null } && _now.Color == color.Color && _now.ThemeSlot == color.ThemeSlot;
            Put(new Swatch(color, name, marked, Pick, v => _host.Commands.Preview(_command, v)), new Rect(column * Pitch, top, Pitch, Pitch));
        }
    }

    /// <summary>The second page: any color.</summary>
    internal void ShowMixer()
    {
        Clear();
        var start = _now?.Color ?? (_host.Memory.Last.GetValueOrDefault(_command) as RibbonColor)?.Color ?? new Rgba(0xFF4472C4);
        var mixer = new ColorMixer(start, _host.Labels, c => Pick(new RibbonColor(c)), ShowPalette);
        Put(mixer, new Rect(0, 0, PanelWidth, ColorMixer.TotalHeight));
        _height = ColorMixer.TotalHeight;
        Changed();
    }

    /// <summary>The five steps Office shows under a theme color, as changes of lightness.</summary>
    internal static double[] Tints(Rgba c) => ColorMath.ToHsl(c).L switch
    {
        < 0.001 => [0.5, 0.35, 0.25, 0.15, 0.05],
        < 0.2 => [0.9, 0.75, 0.5, 0.25, 0.1],
        > 0.999 => [-0.05, -0.15, -0.25, -0.35, -0.5],
        > 0.8 => [-0.1, -0.25, -0.5, -0.75, -0.9],
        _ => [0.8, 0.6, 0.4, -0.25, -0.5],
    };

    private void Pick(RibbonColor color) => _host.Run(_command, color);

    private void Put(FrameworkElement el, Rect at)
    {
        _children.Add((el, at));
        AddVisualChild(el);
    }

    private void Clear()
    {
        foreach (var (el, _) in _children)
        {
            RemoveVisualChild(el);
        }
        _children.Clear();
        _headings.Clear();
    }

    private void Changed()
    {
        InvalidateMeasure();
        InvalidateVisual();
        if (IsLoaded) Dispatcher.BeginInvoke(DispatcherPriority.Input, TakeFocus);
    }

    protected override int VisualChildrenCount => _children.Count;

    protected override Visual GetVisualChild(int index) => _children[index].El;

    protected override Size MeasureOverride(Size availableSize)
    {
        foreach (var (el, at) in _children) el.Measure(at.Size);
        return new Size(PanelWidth, _height);
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        foreach (var (el, at) in _children) el.Arrange(at);
        return finalSize;
    }

    protected override void OnRender(DrawingContext dc)
    {
        var (skin, scale) = (Skin.Of(this), TextScale.Of(this));
        foreach (var (y, text) in _headings) Txt.Line(dc, Txt.Make(text, Txt.Small, skin.Dim, scale, semi: true), 3, y + 12, scale);
    }

    public void TakeFocus()
    {
        var el = _children.FirstOrDefault(static c => c.El is Swatch { IsMarked: true }).El ?? _children[0].El;
        if (el is ColorMixer m) m.TakeFocus();
        else el.Focus();
    }

    /// <summary>One color of the palette: a rounded square that grows a little under the pointer.</summary>
    private sealed class Swatch : PressElement
    {
        private readonly RibbonColor _color;
        private readonly Action<RibbonColor> _pick;
        private readonly Action<RibbonColor?> _preview;

        public Swatch(RibbonColor color, string name, bool marked, Action<RibbonColor> pick, Action<RibbonColor?> preview)
        {
            Label = name;
            IsMarked = marked;
            (_color, _pick, _preview) = (color, pick, preview);
        }

        public bool IsMarked { get; }

        protected override AutomationControlType ControlType => AutomationControlType.ListItem;
        protected override Size MeasureOverride(Size availableSize) => new(Pitch, Pitch);
        protected override void Press(int part) => _pick(_color);

        protected override void HoverChanged(bool over)
        {
            if (over) Focus();
            _preview(over ? _color : null);
        }

        protected override void OnRender(DrawingContext dc)
        {
            var (skin, scale) = (Skin, Scale);
            var rgb = _color.Color ?? Rgba.White;
            var active = IsOver || IsKeyboardFocused;
            var size = active ? Dot + 2 : Dot;
            var at = scale.Snap((Pitch - size) / 2);
            var box = new Rect(at, at, size, size);
            dc.DrawRoundedRectangle(Skin.Solid(Color.FromRgb(rgb.R, rgb.G, rgb.B)), null, box, 5, 5);
            // a hairline keeps white visible on a light panel and black on a dark one
            dc.DrawRoundedRectangle(null, skin.Pen(skin.PanelBorder, 1), new Rect(box.X + 0.5, box.Y + 0.5, box.Width - 1, box.Height - 1), 4.5, 4.5);
            if (active || IsMarked) dc.DrawRoundedRectangle(null, skin.Pen(skin.Text, 1.5), new Rect(box.X - 0.75, box.Y - 0.75, box.Width + 1.5, box.Height + 1.5), 5.75, 5.75);
        }
    }
}

/// <summary>Any color: saturation × brightness field, hue bar, hex, before and after.</summary>
internal sealed class ColorMixer : FrameworkElement
{
    private const double Top = 36, FieldHeight = 136, BarHeight = 14;
    public const double TotalHeight = Top + FieldHeight + 10 + BarHeight + 12 + 32;
    private readonly Rgba _before;
    private readonly Action<Rgba> _pick;
    private readonly TextBox _hex = Fields.Framed(92);
    private readonly TextButton _ok, _back;
    private readonly Handle _field, _bar;
    private readonly FrameworkElement[] _children;
    private double _h, _s, _v;
    private bool _typing;

    public ColorMixer(Rgba start, RibbonLabels labels, Action<Rgba> pick, Action back)
    {
        (_before, _pick) = (start, pick);
        (_h, _s, _v) = ToHsv(start);
        _ok = new TextButton(labels["ok"], TextButton.Look.Primary, Accept);
        _back = new TextButton(labels["color.back"], TextButton.Look.Link, back, "undo") { Left = true };
        _field = new Handle(labels["color.field"], (x, y) => Set(_h, x, 1 - y), () => (_s, 1 - _v), DrawField);
        _bar = new Handle(labels["color.hue"], (x, _) => Set(Math.Min(x, 0.9999), _s, _v), () => (_h, 0.5), DrawBar);
        AutomationProperties.SetName(_hex, labels["color.hex"]);
        _hex.Text = "#" + start.Hex;
        _hex.MaxLength = 7;
        _hex.TextChanged += (_, _) => Typed();
        _hex.PreviewKeyDown += (_, e) =>
        {
            if (e.Key != Key.Enter) return;
            e.Handled = true;
            Accept();
        };
        _children = [_back, _field, _bar, _hex, _ok];
        foreach (var c in _children)
        {
            AddVisualChild(c);
        }
    }

    private Rgba Mixed => FromHsv(_h, _s, _v);

    private void Accept()
    {
        if (_hex.Tag is null) _pick(Mixed);
    }

    private void Typed()
    {
        if (_typing) return;
        var text = _hex.Text.Trim().TrimStart('#');
        var c = text.Length == 6 ? Rgba.Parse(text) : null;
        _hex.Tag = c is null ? "error" : null;
        if (c is not { } rgb) return;
        (_h, _s, _v) = ToHsv(rgb);
        Repaint();
    }

    private void Set(double h, double s, double v)
    {
        (_h, _s, _v) = (Math.Clamp(h, 0, 1), Math.Clamp(s, 0, 1), Math.Clamp(v, 0, 1));
        _typing = true;
        _hex.Text = "#" + Mixed.Hex;
        _hex.Tag = null;
        _typing = false;
        Repaint();
    }

    private void Repaint()
    {
        _field.InvalidateVisual();
        _bar.InvalidateVisual();
        InvalidateVisual();
    }

    public void TakeFocus()
    {
        _hex.Focus();
        _hex.SelectAll();
    }

    protected override int VisualChildrenCount => _children.Length;

    protected override Visual GetVisualChild(int index) => _children[index];

    protected override Size MeasureOverride(Size availableSize)
    {
        foreach (var c in _children) c.Measure(availableSize);
        return new Size(double.IsInfinity(availableSize.Width) ? 250 : availableSize.Width, TotalHeight);
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        double w = finalSize.Width, y = Top;
        _back.Arrange(new Rect(-2, 0, w + 2, 32));
        _field.Arrange(new Rect(0, y, w, FieldHeight));
        y += FieldHeight + 10;
        _bar.Arrange(new Rect(0, y, w, BarHeight));
        y += BarHeight + 12;
        _hex.Arrange(new Rect(58, y, 92, 32));
        _ok.Arrange(new Rect(w - _ok.DesiredSize.Width, y, _ok.DesiredSize.Width, 32));
        return finalSize;
    }

    protected override void OnRender(DrawingContext dc)
    {
        // the color before on the left half, the new one on the right
        var skin = Skin.Of(this);
        var box = new Rect(0, ActualHeight - 32, 48, 32);
        dc.PushClip(new RectangleGeometry(box, 8, 8));
        dc.DrawRectangle(Skin.Solid(ToColor(_before)), null, new Rect(0, box.Y, 24, 32));
        dc.DrawRectangle(Skin.Solid(ToColor(Mixed)), null, new Rect(24, box.Y, 24, 32));
        dc.Pop();
        dc.DrawRoundedRectangle(null, skin.Pen(skin.BorderStrong, 1), new Rect(0.5, box.Y + 0.5, 47, 31), 7.5, 7.5);
    }

    private static Color ToColor(Rgba c) => Color.FromRgb(c.R, c.G, c.B);

    private void DrawField(DrawingContext dc, Size size)
    {
        dc.DrawRoundedRectangle(new LinearGradientBrush(Colors.White, ToColor(FromHsv(_h, 1, 1)), 0), null, new Rect(size), 8, 8);
        dc.DrawRoundedRectangle(new LinearGradientBrush(Color.FromArgb(0, 0, 0, 0), Colors.Black, 90), null, new Rect(size), 8, 8);
    }

    private static void DrawBar(DrawingContext dc, Size size)
    {
        var g = new LinearGradientBrush { EndPoint = new Point(1, 0) };
        for (var i = 0; i <= 6; i++) g.GradientStops.Add(new GradientStop(ToColor(FromHsv(i / 6.0 % 1, 1, 1)), i / 6.0));
        dc.DrawRoundedRectangle(g, null, new Rect(size), size.Height / 2, size.Height / 2);
    }

    internal static (double H, double S, double V) ToHsv(Rgba c)
    {
        double r = c.R / 255.0, g = c.G / 255.0, b = c.B / 255.0, max = Math.Max(r, Math.Max(g, b)), d = max - Math.Min(r, Math.Min(g, b));
        var h = d == 0 ? 0 : max == r ? ((g - b) / d + 6) % 6 : max == g ? (b - r) / d + 2 : (r - g) / d + 4;
        return (h / 6, max == 0 ? 0 : d / max, max);
    }

    internal static Rgba FromHsv(double h, double s, double v)
    {
        return Rgba.From(F(5), F(3), F(1));

        double F(double n)
        {
            var k = (n + h * 6) % 6;
            return v - v * s * Math.Max(0, Math.Min(Math.Min(k, 4 - k), 1));
        }
    }

    /// <summary>An area with a round grip that is dragged, or moved with the arrow keys (Ctrl = bigger steps).</summary>
    private sealed class Handle : FrameworkElement
    {
        private static readonly Pen Shade = Frozen(new Pen(Skin.Solid(Color.FromArgb(90, 0, 0, 0)), 3.5)), Ring = Frozen(new Pen(Brushes.White, 2));
        private readonly string _name;
        private readonly Action<double, double> _set;
        private readonly Func<(double X, double Y)> _get;
        private readonly Action<DrawingContext, Size> _draw;

        public Handle(string name, Action<double, double> set, Func<(double X, double Y)> get, Action<DrawingContext, Size> draw)
        {
            (_name, _set, _get, _draw) = (name, set, get, draw);
            Focusable = true;
            FocusVisualStyle = null;
            Cursor = Cursors.Hand;
        }

        private static Pen Frozen(Pen p)
        {
            p.Freeze();
            return p;
        }

        protected override void OnRender(DrawingContext dc)
        {
            _draw(dc, RenderSize);
            var (x, y) = _get();
            var r = Math.Min(8, ActualHeight / 2 + 1);
            var at = new Point(Math.Clamp(x * ActualWidth, r - 2, Math.Max(r - 2, ActualWidth - r + 2)), ActualHeight < 20 ? ActualHeight / 2 : Math.Clamp(y * ActualHeight, r - 2, ActualHeight - r + 2));
            dc.DrawEllipse(null, Shade, at, r - 1.5, r - 1.5);
            dc.DrawEllipse(null, Ring, at, r - 1.5, r - 1.5);
            if (IsKeyboardFocused) dc.DrawEllipse(null, Skin.Of(this).Pen(Skin.Of(this).AccentText, 1.5), at, r + 1, r + 1);
        }

        private void At(MouseEventArgs e)
        {
            var p = e.GetPosition(this);
            _set(p.X / ActualWidth, p.Y / ActualHeight);
        }

        protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
        {
            e.Handled = true;
            Focus();
            CaptureMouse();
            At(e);
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            if (IsMouseCaptured) At(e);
        }

        protected override void OnMouseLeftButtonUp(MouseButtonEventArgs e) => ReleaseMouseCapture();

        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (Spatial.Of(e.Key) is not { } dir) return;
            e.Handled = true;
            var (x, y) = _get();
            var step = (Keyboard.Modifiers & ModifierKeys.Control) != 0 ? 0.1 : 0.01;
            _set(x + (dir == FocusNavigationDirection.Right ? step : dir == FocusNavigationDirection.Left ? -step : 0), y + (dir == FocusNavigationDirection.Down ? step : dir == FocusNavigationDirection.Up ? -step : 0));
        }

        protected override void OnGotKeyboardFocus(KeyboardFocusChangedEventArgs e) => InvalidateVisual();

        protected override void OnLostKeyboardFocus(KeyboardFocusChangedEventArgs e) => InvalidateVisual();

        protected override AutomationPeer OnCreateAutomationPeer() => new NamedPeer(this, AutomationControlType.Slider, _name);
    }
}
