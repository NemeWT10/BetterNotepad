using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Wpf.Icons;

namespace BetterNotepad.Slides.Wpf.Show.Windows;

/// <summary>A round button of the show: white on a dark veil over the slide, or in the colors of the theme in the presenter view.</summary>
internal sealed class ShowButton : PressElement
{
    private static readonly Brush Veil = Paint.Solid(new(0x9A101218)), VeilOver = Paint.Solid(new(0xD0282C38)), VeilDown = Paint.Solid(new(0xE8404658)), VeilOn = Paint.Solid(new(0xE0F2F3F8)), Ink = Paint.Solid(new(0xFFF2F3F8)), InkOn = Paint.Solid(new(0xFF14161D));

    private readonly Action _run;
    private readonly string? _keys;
    private readonly bool _overSlide;
    private string _icon;
    private bool _on;
    private Color? _dot;

    public ShowButton(string icon, string label, string? keys, Action run, bool overSlide = false, double size = 38)
    {
        (_icon, _keys, _run, _overSlide) = (icon, keys, run, overSlide);
        Label = label;
        (Width, Height) = (size, size);
        // keys belong to the show, not to the button that was clicked last
        Focusable = false;
        VerticalAlignment = VerticalAlignment.Center;
    }

    public string Icon
    {
        get => _icon;
        set
        {
            if (_icon == value) return;
            _icon = value;
            InvalidateVisual();
        }
    }

    public bool IsOn
    {
        get => _on;
        set
        {
            if (_on == value) return;
            _on = value;
            InvalidateVisual();
        }
    }

    /// <summary>A small spot in the color of the pen.</summary>
    public Color? Dot
    {
        get => _dot;
        set
        {
            if (_dot == value) return;
            _dot = value;
            InvalidateVisual();
        }
    }

    public void Rename(string label) => Label = label;

    protected override (bool Can, bool? On) ToggleState => (true, _on);

    protected override void Press(int part) => _run();

    protected override object? BuildTip() => Tips.Make(Label, _keys, null);

    protected override void OnRender(DrawingContext dc)
    {
        double r = Math.Min(ActualWidth, ActualHeight) / 2, icon = Math.Round(r * 1.05 / 2) * 2;
        var middle = new Point(ActualWidth / 2, ActualHeight / 2);
        var skin = Skin;
        var ground = _overSlide ? _on ? VeilOn : DownPart >= 0 ? VeilDown : IsOver ? VeilOver : Veil : _on ? skin.AccentFill : DownPart >= 0 ? skin.Pressed : IsOver ? skin.Hover : skin.Surface;
        if (!IsEnabled) dc.PushOpacity(0.4);
        dc.DrawEllipse(ground, _overSlide ? null : skin.Pen(_on ? skin.AccentFill : skin.Border, 1), middle, r - 0.5, r - 0.5);
        var at = new Point(Scale.Snap(middle.X - icon / 2), Scale.Snap(middle.Y - icon / 2));
        IconArt.Draw(dc, _icon, at, icon, skin, Scale.Dpi, _overSlide ? _on ? InkOn : Ink : _on ? skin.OnAccent : null);
        if (_dot is { } dot) dc.DrawEllipse(new SolidColorBrush(dot).Frozen(), new Pen(_overSlide ? Veil : skin.Surface, 1.5).Frozen(), new Point(middle.X + r * 0.52, middle.Y + r * 0.52), r * 0.2, r * 0.2);
        if (!IsEnabled) dc.Pop();
    }
}

/// <summary>A spot of color to choose for the pen.</summary>
internal sealed class ColorSpot : PressElement
{
    private readonly Action _run;
    private readonly Color _color;
    private readonly bool _on;

    public ColorSpot(Color color, string label, bool on, Action run)
    {
        (_color, _on, _run) = (color, on, run);
        Label = label;
        (Width, Height) = (26, 26);
        Focusable = false;
    }

    protected override void Press(int part) => _run();

    protected override void OnRender(DrawingContext dc)
    {
        var middle = new Point(ActualWidth / 2, ActualHeight / 2);
        dc.DrawEllipse(Brushes.Transparent, _on ? Skin.Pen(Skin.AccentText, 1.6) : IsOver ? Skin.Pen(Skin.BorderStrong, 1.2) : null, middle, 11, 11);
        dc.DrawEllipse(new SolidColorBrush(_color).Frozen(), Skin.Pen(Skin.Border, 1), middle, 8, 8);
    }
}
