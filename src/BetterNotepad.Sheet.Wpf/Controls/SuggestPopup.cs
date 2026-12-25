using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;

namespace BetterNotepad.Sheet.Wpf.Controls;

/// <summary>An entry of a <see cref="SuggestPopup"/>.</summary>
/// <param name="Icon">Name in the ribbon's icon set, null = none.</param>
internal sealed record Suggestion(string Text, string? Detail = null, string? Icon = null, object? Tag = null);

/// <summary>
/// The list under a cell or the formula being typed: functions and names, values of a validation list. Never takes the keyboard:
/// the editor hands it Up, Down and Tab.
/// </summary>
internal sealed class SuggestPopup
{
    private readonly Popup _popup;
    private readonly ListBox _list = new() { BorderThickness = default, Background = Brushes.Transparent, MaxHeight = 264, Focusable = false };
    private readonly TextBlock _detail = new() { TextWrapping = TextWrapping.Wrap, Margin = new Thickness(8, 4, 8, 4), MaxWidth = 300, FontSize = 11.5, LineHeight = 16 };
    private IReadOnlyList<Suggestion> _items = [];

    public SuggestPopup(UIElement target)
    {
        _list.SetValue(ScrollViewer.HorizontalScrollBarVisibilityProperty, ScrollBarVisibility.Disabled);
        _list.SetValue(VirtualizingPanel.IsVirtualizingProperty, true);
        _list.SetValue(VirtualizingPanel.VirtualizationModeProperty, VirtualizationMode.Recycling);
        _list.SetResourceReference(Control.ForegroundProperty, "Brush.Text");
        _list.ItemContainerStyle = ItemStyle();
        _list.ItemTemplate = ItemTemplate();
        _detail.SetResourceReference(TextBlock.ForegroundProperty, "Brush.TextDim");
        var stack = new StackPanel { MinWidth = 160 };
        stack.Children.Add(_list);
        stack.Children.Add(_detail);
        _popup = Kit.Popup(stack, target, staysOpen: true);
        _list.SelectionChanged += (_, _) =>
        {
            ShowDetail();
            if (_list.SelectedItem is not null) _list.ScrollIntoView(_list.SelectedItem);
        };
        _list.PreviewMouseLeftButtonUp += (_, e) =>
        {
            if (ItemsControl.ContainerFromElement(_list, (DependencyObject)e.OriginalSource) is not ListBoxItem { Content: Suggestion s }) return;
            _list.SelectedItem = s;
            Chosen?.Invoke(s);
            e.Handled = true;
        };
    }

    /// <summary>An entry was clicked.</summary>
    public event Action<Suggestion>? Chosen;

    public bool IsOpen => _popup.IsOpen;

    internal Popup Window => _popup;

    /// <summary>The user went through the list with the arrow keys: now Enter means the marked entry.</summary>
    public bool WasMoved { get; private set; }

    public Suggestion? Selected => _list.SelectedItem as Suggestion;

    public IReadOnlyList<Suggestion> Items => _items;

    /// <param name="place">In the target's coordinates; the list opens below it.</param>
    public void Show(IReadOnlyList<Suggestion> items, Rect place, double minWidth = 0, int selected = 0)
    {
        if (items.Count == 0)
        {
            Close();
            return;
        }
        if (!_items.SequenceEqual(items))
        {
            _items = items;
            _list.ItemsSource = items;
        }
        _list.MinWidth = minWidth;
        _list.SelectedIndex = Math.Clamp(selected, -1, items.Count - 1);
        WasMoved = false;
        ShowDetail();
        _popup.PlacementRectangle = place;
        _popup.Placement = PlacementMode.Bottom;
        _popup.HorizontalOffset = -10; // the shadow's room
        _popup.IsOpen = true;
    }

    public void Close()
    {
        _popup.IsOpen = false;
        WasMoved = false;
    }

    /// <summary>Arrow and page keys; false when the key is not for the list.</summary>
    public bool Move(Key key)
    {
        if (!IsOpen) return false;
        var step = key switch { Key.Down => 1, Key.Up => -1, Key.PageDown => 8, Key.PageUp => -8, _ => 0 };
        if (step == 0) return false;
        _list.SelectedIndex = Math.Clamp(_list.SelectedIndex + step, 0, _items.Count - 1);
        WasMoved = true;
        return true;
    }

    private void ShowDetail()
    {
        var d = Selected?.Detail;
        _detail.Text = d ?? "";
        _detail.Visibility = string.IsNullOrEmpty(d) ? Visibility.Collapsed : Visibility.Visible;
    }

    private static DataTemplate ItemTemplate()
    {
        var row = new FrameworkElementFactory(typeof(StackPanel));
        row.SetValue(StackPanel.OrientationProperty, Orientation.Horizontal);
        var icon = new FrameworkElementFactory(typeof(TextBlock));
        icon.SetValue(TextBlock.FontStyleProperty, FontStyles.Italic);
        icon.SetValue(TextBlock.FontSizeProperty, 11.0);
        icon.SetValue(FrameworkElement.MarginProperty, new Thickness(0, 0, 6, 0));
        icon.SetValue(FrameworkElement.VerticalAlignmentProperty, VerticalAlignment.Center);
        icon.SetResourceReference(TextBlock.ForegroundProperty, "Brush.AccentText");
        icon.SetBinding(TextBlock.TextProperty, new System.Windows.Data.Binding(nameof(Suggestion.Icon)));
        var text = new FrameworkElementFactory(typeof(TextBlock));
        text.SetBinding(TextBlock.TextProperty, new System.Windows.Data.Binding(nameof(Suggestion.Text)));
        text.SetValue(TextBlock.TextTrimmingProperty, TextTrimming.CharacterEllipsis);
        row.AppendChild(icon);
        row.AppendChild(text);
        return new DataTemplate(typeof(Suggestion)) { VisualTree = row };
    }

    private static Style ItemStyle()
    {
        var s = new Style(typeof(ListBoxItem));
        s.Setters.Add(new Setter(UIElement.FocusableProperty, false));
        s.Setters.Add(new Setter(Control.TemplateProperty, Kit.Template("""
            <ControlTemplate TargetType="ListBoxItem">
                <Border x:Name="B" CornerRadius="5" Padding="8,3" Background="Transparent"><ContentPresenter/></Border>
                <ControlTemplate.Triggers>
                    <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{DynamicResource Brush.SurfaceHover}"/></Trigger>
                    <Trigger Property="IsSelected" Value="True"><Setter TargetName="B" Property="Background" Value="{DynamicResource Brush.AccentSoft}"/></Trigger>
                </ControlTemplate.Triggers>
            </ControlTemplate>
            """)));
        return s;
    }
}
