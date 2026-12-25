using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Threading;

namespace BetterNotepad.Sheet.Wpf.Controls;

/// <summary>Find and replace in one small bar over the upper right corner of the sheet; results are counted while typing.</summary>
internal sealed class FindBar : Border
{
    private readonly TextBox _find = Kit.Field(), _with = Kit.Field();
    private readonly TextBlock _count = Kit.Label("", "TextDim", 11.5);
    private readonly ToggleButton _case, _whole, _formulas, _book;
    private readonly FrameworkElement _second;
    private readonly DispatcherTimer _pause = new(DispatcherPriority.Background) { Interval = TimeSpan.FromMilliseconds(180) };

    /// <param name="step">To the next (1) or previous (-1) result.</param>
    /// <param name="replace">false = the result in view, true = all.</param>
    public FindBar(SheetLabels labels, Action<int> step, Action<bool> replace, Action close)
    {
        (_find.Width, _with.Width, _count.MinWidth, _count.TextAlignment) = (210, 210, 74, TextAlignment.Center);
        AutomationProperties.SetName(_find, labels["find.what"]);
        AutomationProperties.SetName(_with, labels["find.with"]);
        AutomationProperties.SetLiveSetting(_count, AutomationLiveSetting.Polite);
        _case = Option("Aa", labels["find.case"]);
        _whole = Option("[ ]", labels["find.whole"]);
        _formulas = Option("ƒx", labels["find.formulas"]);
        _book = Option("▤", labels["find.book"]);
        var first = new StackPanel { Orientation = Orientation.Horizontal };
        foreach (var x in new UIElement[] { _find, Space(6), _case, _whole, _formulas, _book, _count, Kit.Flat("↑", labels["find.previous"], () => step(-1), 28),
            Kit.Flat("↓", labels["find.next"], () => step(1), 28), Kit.Flat("✕", labels["find.close"], close, 28) }) first.Children.Add(x);
        var second = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 6, 0, 0) };
        foreach (var x in new UIElement[] { _with, Space(6), Kit.Secondary(labels["find.replace"], () => replace(false)), Space(6),
            Kit.Secondary(labels["find.replaceAll"], () => replace(true)) }) second.Children.Add(x);
        _second = second;
        var all = new StackPanel();
        all.Children.Add(first);
        all.Children.Add(second);
        Child = Kit.Panel(all, 8);
        (HorizontalAlignment, VerticalAlignment) = (HorizontalAlignment.Right, VerticalAlignment.Top);
        _pause.Tick += (_, _) => Now();
        _find.TextChanged += (_, _) =>
        {
            _pause.Stop();
            _pause.Start();
        };
        PreviewKeyDown += (_, e) =>
        {
            switch (e.Key)
            {
                case Key.Escape: close(); break;
                case Key.Enter when _with.IsKeyboardFocused: replace(Keyboard.Modifiers.HasFlag(ModifierKeys.Control)); break;
                case Key.Enter or Key.F3:
                    if (_pause.IsEnabled) Now();
                    step(Keyboard.Modifiers.HasFlag(ModifierKeys.Shift) ? -1 : 1);
                    break;
                default: return;
            }
            e.Handled = true;
        };

        ToggleButton Option(string text, string tip)
        {
            var b = new ToggleButton { Content = text, ToolTip = tip, Width = 28, Height = 26, Focusable = false, FontFamily = Kit.Ui, FontSize = 11.5, Template = OptionTemplate };
            b.SetResourceReference(Control.ForegroundProperty, "Brush.TextDim");
            AutomationProperties.SetName(b, tip);
            b.Click += (_, _) => Now();
            return b;
        }

        static FrameworkElement Space(double w) => new() { Width = w };
    }

    /// <summary>The text or an option is another one.</summary>
    public event Action? Changed;

    public string Pattern
    {
        get => _find.Text;
        set => _find.Text = value;
    }

    public string With
    {
        get => _with.Text;
        set => _with.Text = value;
    }

    public bool MatchCase
    {
        get => _case.IsChecked == true;
        set => _case.IsChecked = value;
    }

    /// <summary>The whole content of a cell has to match.</summary>
    public bool WholeCell
    {
        get => _whole.IsChecked == true;
        set => _whole.IsChecked = value;
    }

    /// <summary>Looks into formulas instead of what the cells show.</summary>
    public bool InFormulas
    {
        get => _formulas.IsChecked == true;
        set => _formulas.IsChecked = value;
    }

    public bool WholeBook
    {
        get => _book.IsChecked == true;
        set => _book.IsChecked = value;
    }

    /// <summary>What is typed counts at once.</summary>
    public void Now()
    {
        _pause.Stop();
        Changed?.Invoke();
    }

    public void Open(bool replace)
    {
        _second.Visibility = replace ? Visibility.Visible : Visibility.Collapsed;
        _find.Focus();
        _find.SelectAll();
    }

    public void ShowCount(string text, bool bad)
    {
        _count.Text = text;
        _count.SetResourceReference(TextBlock.ForegroundProperty, bad ? "Brush.Danger" : "Brush.TextDim");
    }

    internal string Count => _count.Text;

    public void Stop() => _pause.Stop();

    private static readonly ControlTemplate OptionTemplate = Kit.Template("""
        <ControlTemplate TargetType="ToggleButton">
            <Border x:Name="B" CornerRadius="5" Background="Transparent"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
            <ControlTemplate.Triggers>
                <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{DynamicResource Brush.SurfaceHover}"/></Trigger>
                <Trigger Property="IsChecked" Value="True"><Setter TargetName="B" Property="Background" Value="{DynamicResource Brush.AccentSoft}"/>
                <Setter Property="Foreground" Value="{DynamicResource Brush.AccentText}"/></Trigger>
            </ControlTemplate.Triggers>
        </ControlTemplate>
        """);
}
