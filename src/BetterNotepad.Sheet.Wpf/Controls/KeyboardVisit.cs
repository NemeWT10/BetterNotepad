using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Sheet.Wpf.Controls;

/// <summary>
/// Lets the keyboard into something that normally leaves it where it is (a note over the sheet, a card beside a cell): its buttons take
/// the focus only for this visit, so a click with the mouse still never does.
/// </summary>
internal sealed class KeyboardVisit
{
    internal static readonly Style Ring = MakeRing();
    private readonly FrameworkElement _place;
    private readonly List<Button> _buttons;
    private readonly Action<Key> _left;

    private KeyboardVisit(FrameworkElement place, List<Button> buttons, Action<Key> left) => (_place, _buttons, _left) = (place, buttons, left);

    /// <summary>Which button has the keyboard.</summary>
    public int At { get; private set; }

    /// <summary>Goes in to the first button; null = there is nothing to click.</summary>
    /// <param name="left">Esc or F6 was pressed.</param>
    public static KeyboardVisit? Begin(FrameworkElement place, Action<Key> left)
    {
        var buttons = Buttons(place).ToList();
        if (buttons.Count == 0) return null;
        var v = new KeyboardVisit(place, buttons, left);
        foreach (var b in buttons) (b.Focusable, b.FocusVisualStyle) = (true, Ring);
        place.PreviewKeyDown += v.OnKey;
        place.IsKeyboardFocusWithinChanged += v.OnFocus;
        buttons[0].Focus();
        return v;
    }

    private static IEnumerable<Button> Buttons(DependencyObject d)
    {
        // the logical tree is there even before anything was laid out
        foreach (var c in LogicalTreeHelper.GetChildren(d).OfType<DependencyObject>())
            if (c is Button { IsEnabled: true } b) yield return b;
            else
                foreach (var x in Buttons(c)) yield return x;
    }

    private void OnKey(object sender, KeyEventArgs e) => e.Handled = Press(e.Key == Key.System ? e.SystemKey : e.Key, Keyboard.Modifiers.HasFlag(ModifierKeys.Shift));

    internal bool Press(Key key, bool shift = false)
    {
        switch (key)
        {
            case Key.Left or Key.Up: Go(-1); return true;
            case Key.Right or Key.Down: Go(1); return true;
            case Key.Tab: Go(shift ? -1 : 1); return true;
            case Key.Enter or Key.Space:
                End();
                _buttons[At].RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent));
                return true;
            case Key.Escape or Key.F6:
                End();
                _left(key);
                return true;
            default: return false;
        }
    }

    private void Go(int step)
    {
        At = (At + step + _buttons.Count) % _buttons.Count;
        _buttons[At].Focus();
    }

    private void OnFocus(object sender, DependencyPropertyChangedEventArgs e)
    {
        if (e.NewValue is false) End();
    }

    private void End()
    {
        _place.PreviewKeyDown -= OnKey;
        _place.IsKeyboardFocusWithinChanged -= OnFocus;
        foreach (var b in _buttons) b.Focusable = false;
    }

    private static Style MakeRing()
    {
        var s = new Style(typeof(Control));
        s.Setters.Add(new Setter(Control.TemplateProperty, Kit.Template("""
            <ControlTemplate TargetType="Control"><Border BorderBrush="{DynamicResource Brush.Accent}" BorderThickness="1.5" CornerRadius="5" SnapsToDevicePixels="True"/></ControlTemplate>
            """)));
        s.Seal();
        return s;
    }
}
