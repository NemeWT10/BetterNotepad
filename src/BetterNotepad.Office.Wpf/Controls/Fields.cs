using System.Globalization;
using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Markup;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Icons;
using BetterNotepad.Office.Wpf.Ribbon;

namespace BetterNotepad.Office.Wpf.Controls;

/// <summary>Text boxes in the app's look; the bare one goes into the frames the ribbon paints itself.</summary>
internal static class Fields
{
    private static ControlTemplate? _bare, _framed;

    /// <summary>No frame, no padding: only text and caret.</summary>
    public static TextBox Bare() => Style(new TextBox
    {
        Template = _bare ??= Templates.Parse("""
<ControlTemplate xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" TargetType="TextBox">
  <ScrollViewer x:Name="PART_ContentHost" Focusable="False" HorizontalScrollBarVisibility="Hidden" VerticalScrollBarVisibility="Hidden" VerticalAlignment="Center"/>
</ControlTemplate>
"""),
    });

    /// <summary>A field of a form.</summary>
    public static TextBox Framed(double width) => Style(new TextBox
    {
        Width = width,
        Height = 32,
        Template = _framed ??= Templates.Parse("""
<ControlTemplate xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" TargetType="TextBox">
  <Border x:Name="Bd" CornerRadius="8" Background="{DynamicResource Brush.BgAlt}" BorderBrush="{DynamicResource Brush.BorderStrong}" BorderThickness="1">
    <ScrollViewer x:Name="PART_ContentHost" Focusable="False" Margin="8,0" VerticalAlignment="Center"/>
  </Border>
  <ControlTemplate.Triggers>
    <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource Brush.Accent}"/></Trigger>
    <Trigger Property="Tag" Value="error"><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource Brush.Danger}"/></Trigger>
    <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
  </ControlTemplate.Triggers>
</ControlTemplate>
"""),
    });

    private static TextBox Style(TextBox t)
    {
        t.FontFamily = Txt.Ui;
        t.FontSize = Txt.Tab;
        t.Background = null;
        t.BorderThickness = default;
        t.Padding = default;
        t.FocusVisualStyle = null;
        t.SelectionOpacity = 0.45;
        t.VerticalContentAlignment = VerticalAlignment.Center;
        t.SetResourceReference(Control.ForegroundProperty, "Brush.Text");
        t.SetResourceReference(TextBoxBase.CaretBrushProperty, "Brush.Text");
        t.SetResourceReference(TextBoxBase.SelectionBrushProperty, "Brush.Accent");
        t.SetResourceReference(TextBoxBase.SelectionTextBrushProperty, "Brush.Text");
        return t;
    }
}

/// <summary>Numbers with units as people type them: "1,5 cm", "12", "3 mm", "50%", with comma or point.</summary>
public static class Measures
{
    private const double PointsPerCm = 72 / 2.54;

    /// <summary>What a field shows for points (or percent).</summary>
    public static string Show(double points, RibbonUnit unit, RibbonLabels labels) => unit switch
    {
        RibbonUnit.Centimeters => (points / PointsPerCm).ToString("0.##", labels.Culture) + " " + labels["unit.cm"],
        RibbonUnit.Points => points.ToString("0.##", labels.Culture) + " " + labels["unit.pt"],
        RibbonUnit.Percent => points.ToString("0.#", labels.Culture) + "%",
        RibbonUnit.Seconds => points.ToString("0.##", labels.Culture) + " " + labels["unit.s"],
        _ => points.ToString("0.##", labels.Culture),
    };

    /// <summary>Typed text → points (or percent); a number without a unit has the field's. Null = not a number.</summary>
    public static double? Parse(string text, RibbonUnit unit)
    {
        text = text.Trim();
        var end = 0;
        while (end < text.Length && (char.IsAsciiDigit(text[end]) || text[end] is ',' or '.' or '-' or '+' or '−')) end++;
        if (!double.TryParse(text[..end].Replace(',', '.').Replace('−', '-'), NumberStyles.Float, CultureInfo.InvariantCulture, out var v) || !double.IsFinite(v)) return null;
        var suffix = text[end..].Trim().ToLowerInvariant();
        if (unit is RibbonUnit.Percent or RibbonUnit.None) return suffix is "" or "%" ? v : null;
        if (unit == RibbonUnit.Seconds) return suffix switch { "" or "s" or "s." or "sek" or "sek." or "sec" => v, "ms" => v / 1000, "min" or "min." => v * 60, _ => Clock(text) };
        return suffix switch
        {
            "" => ToPoints(v, unit),
            "cm" => v * PointsPerCm,
            "mm" => v * PointsPerCm / 10,
            "pt" or "pkt" or "pkt." => v,
            "in" or "\"" or "″" or "cal" or "cale" or "cala" => v * 72,
            _ => null,
        };
    }

    /// <summary>"1:30" → 90 seconds.</summary>
    private static double? Clock(string text) => text.Split(':') is [var m, var s] && uint.TryParse(m, NumberStyles.None, CultureInfo.InvariantCulture, out var minutes)
        && double.TryParse(s.Replace(',', '.'), NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var seconds) && seconds < 60 ? minutes * 60 + seconds : null;

    /// <summary>A value in the unit of the field → points.</summary>
    public static double ToPoints(double v, RibbonUnit unit) => unit == RibbonUnit.Centimeters ? v * PointsPerCm : v;

    public static double FromPoints(double v, RibbonUnit unit) => unit == RibbonUnit.Centimeters ? v / PointsPerCm : v;
}

/// <summary>A button with a text for popups: accent fill (the one to press), quiet frame, or only text with an icon.</summary>
internal sealed class TextButton : PressElement
{
    public enum Look { Primary, Secondary, Link }

    private readonly Look _look;
    private readonly string? _icon;
    private readonly Action _run;

    public TextButton(string label, Look look, Action run, string? icon = null)
    {
        Label = label;
        (_look, _run, _icon) = (look, run, icon);
    }

    /// <summary>Text starts at the left edge (a row of a palette) instead of being centered.</summary>
    public bool Left { get; init; }

    protected override object? BuildTip() => null;

    protected override Size MeasureOverride(Size availableSize)
    {
        var w = Txt.Width(Label, Txt.Tab, Scale, _look == Look.Primary) + (_icon is null ? 0 : 24) + (_look == Look.Link ? 16 : 32);
        return new Size(_look == Look.Link ? w : Math.Max(84, w), 32);
    }

    protected override void OnRender(DrawingContext dc)
    {
        var (skin, scale) = (Skin, Scale);
        var box = new Rect(RenderSize);
        if (!IsEnabled) dc.PushOpacity(0.38);
        var ink = _look == Look.Primary ? skin.OnAccent : skin.Text;
        if (_look == Look.Primary) dc.DrawRoundedRectangle(skin.AccentFill, null, box, 8, 8);
        else if (_look == Look.Secondary) dc.DrawRoundedRectangle(skin.Surface, skin.Pen(skin.BorderStrong, 1), new Rect(0.5, 0.5, box.Width - 1, box.Height - 1), 8, 8);
        if (IsOver || IsKeyboardFocused && _look == Look.Link) dc.DrawRoundedRectangle(DownPart >= 0 ? skin.Pressed : skin.Hover, null, box, 8, 8);
        var text = Txt.Make(Label, Txt.Tab, ink, scale, semi: _look == Look.Primary);
        var width = text.Width + (_icon is null ? 0 : 24);
        var x = Left ? 8 : (box.Width - width) / 2;
        if (_icon is not null)
        {
            IconArt.Draw(dc, _icon, new Point(scale.Snap(x), scale.Snap(box.Height / 2 - 8)), 16, skin, scale.Dpi, _look == Look.Primary ? ink : null);
            x += 24;
        }
        Txt.Line(dc, text, x, box.Height / 2, scale);
        if (_look != Look.Link) DrawFocus(dc, box, 8);
        if (!IsEnabled) dc.Pop();
    }

    protected override void Press(int part) => _run();
}

/// <summary>A check box with its text, painted like the app's quiet controls.</summary>
internal sealed class CheckLine : PressElement
{
    private readonly Action<bool> _changed;
    private bool? _on;

    public CheckLine(string label, bool? on, Action<bool> changed)
    {
        Label = label;
        (_on, _changed) = (on, changed);
    }

    /// <summary>Shows a state that was changed elsewhere.</summary>
    public void Set(bool? on)
    {
        if (_on == on) return;
        _on = on;
        InvalidateVisual();
    }

    protected override (bool Can, bool? On) ToggleState => (true, _on);
    protected override AutomationControlType ControlType => AutomationControlType.CheckBox;
    protected override object? BuildTip() => null;
    protected override Size MeasureOverride(Size availableSize) => new(Txt.Width(Label, Txt.Label, Scale) + 30, 26);

    protected override void OnRender(DrawingContext dc)
    {
        if (!IsEnabled) dc.PushOpacity(0.38);
        DrawBox(dc, Skin, Scale, new Point(2, ActualHeight / 2 - 8), _on, IsOver, DownPart >= 0);
        Txt.Line(dc, Txt.Make(Label, Txt.Label, Skin.Text, Scale), 26, ActualHeight / 2, Scale);
        DrawFocus(dc, new Rect(RenderSize), 6);
        if (!IsEnabled) dc.Pop();
    }

    /// <summary>The 16 px box: empty, checked on the accent fill, or a bar for "partly".</summary>
    internal static void DrawBox(DrawingContext dc, Skin skin, TextScale scale, Point at, bool? on, bool over, bool down)
    {
        var box = new Rect(scale.Snap(at.X) + 0.5, scale.Snap(at.Y) + 0.5, 15, 15);
        if (on == false)
        {
            dc.DrawRoundedRectangle(down ? skin.Pressed : over ? skin.Hover : null, skin.Pen(over ? skin.Dim : skin.Faint, 1), box, 4, 4);
            return;
        }
        dc.DrawRoundedRectangle(skin.AccentFill, null, new Rect(box.X - 0.5, box.Y - 0.5, 16, 16), 4.5, 4.5);
        var pen = skin.Pen(skin.OnAccent, 1.6);
        double x = box.X, y = box.Y;
        if (on is null) dc.DrawLine(pen, new Point(x + 4, y + 7.5), new Point(x + 11, y + 7.5));
        else
        {
            dc.DrawLine(pen, new Point(x + 3.7, y + 7.9), new Point(x + 6.4, y + 10.6));
            dc.DrawLine(pen, new Point(x + 6.4, y + 10.6), new Point(x + 11.4, y + 4.9));
        }
    }

    protected override void Press(int part)
    {
        _on = _on != true;
        InvalidateVisual();
        _changed(_on == true);
    }
}

/// <summary>One of a few choices in a row, for forms.</summary>
internal sealed class Segments : FrameworkElement
{
    private readonly List<Segment> _items = [];
    private readonly Action<int> _changed;
    private int _selected;

    public Segments(IReadOnlyList<string> labels, int selected, Action<int> changed)
    {
        (_selected, _changed) = (selected, changed);
        for (var i = 0; i < labels.Count; i++)
        {
            var index = i;
            var s = new Segment(labels[i], () => Select(index), () => _selected == index);
            _items.Add(s);
            AddVisualChild(s);
        }
    }

    /// <summary>Shows a choice that was made elsewhere; -1 = none.</summary>
    public void Show(int index)
    {
        if (_selected == index) return;
        _selected = index;
        foreach (var x in _items) x.InvalidateVisual();
    }

    /// <summary>As if the user picked it.</summary>
    public void Select(int index)
    {
        _selected = index;
        foreach (var x in _items) x.InvalidateVisual();
        _changed(index);
    }

    protected override int VisualChildrenCount => _items.Count;

    protected override Visual GetVisualChild(int index) => _items[index];

    protected override Size MeasureOverride(Size availableSize)
    {
        double w = 4;
        foreach (var s in _items)
        {
            s.Measure(availableSize);
            w += s.DesiredSize.Width;
        }
        return new Size(w, 32);
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        double x = 2, extra = Math.Max(0, (finalSize.Width - DesiredSize.Width) / _items.Count);
        foreach (var s in _items)
        {
            s.Arrange(new Rect(x, 2, s.DesiredSize.Width + extra, 28));
            x += s.DesiredSize.Width + extra;
        }
        return finalSize;
    }

    protected override void OnRender(DrawingContext dc)
    {
        var skin = Skin.Of(this);
        dc.DrawRoundedRectangle(skin.Field, skin.Pen(skin.BorderStrong, 1), new Rect(0.5, 0.5, ActualWidth - 1, ActualHeight - 1), 8, 8);
    }

    private sealed class Segment : PressElement
    {
        private readonly Action _pick;
        private readonly Func<bool> _on;

        public Segment(string label, Action pick, Func<bool> on)
        {
            Label = label;
            (_pick, _on) = (pick, on);
        }

        protected override (bool Can, bool? On) ToggleState => (true, _on());
        protected override AutomationControlType ControlType => AutomationControlType.RadioButton;
        protected override object? BuildTip() => null;
        protected override Size MeasureOverride(Size availableSize) => new(Txt.Width(Label, Txt.Label, Scale) + 20, 28);
        protected override void Press(int part) => _pick();

        protected override void OnRender(DrawingContext dc)
        {
            var on = _on();
            if (on) dc.DrawRoundedRectangle(Skin.AccentFill, null, new Rect(RenderSize), 6.5, 6.5);
            else if (IsOver) dc.DrawRoundedRectangle(Skin.Hover, null, new Rect(RenderSize), 6.5, 6.5);
            var t = Txt.Make(Label, Txt.Label, on ? Skin.OnAccent : Skin.Text, Scale);
            Txt.Line(dc, t, (ActualWidth - t.Width) / 2, ActualHeight / 2, Scale);
            DrawFocus(dc, new Rect(RenderSize), 6.5);
        }
    }
}
