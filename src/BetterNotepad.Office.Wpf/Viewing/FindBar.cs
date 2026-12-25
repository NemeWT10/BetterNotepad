using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Office.Wpf.Viewing;

/// <summary>Find and replace in one small bar at the upper right corner; results update while typing.</summary>
internal sealed class FindBar : Border
{
    private readonly TextBox _find, _with;
    private readonly TextBlock _count;
    private readonly ToolButton _case, _word, _regex;
    private readonly FrameworkElement _second;
    private readonly DispatcherTimer _pause = new(DispatcherPriority.Background) { Interval = TimeSpan.FromMilliseconds(160) };

    public FindBar(ViewLabels labels, Action<int> step, Action<bool> replace, Action close, bool canEdit)
    {
        _find = Look.Field("", labels["find.placeholder"]);
        _with = Look.Field("", labels["find.with"]);
        _find.Width = _with.Width = 226;
        _count = Look.Text("", Txt.Small, "Brush.TextDim");
        _count.MinWidth = 66;
        _count.TextAlignment = TextAlignment.Center;
        _case = Option("Aa", "find.case");
        _word = Option("ab|", "find.word");
        _regex = Option(".*", "find.regex");
        var first = new StackPanel { Orientation = Orientation.Horizontal };
        foreach (var x in new UIElement[]
        {
            _find, Space(6), _case, _word, _regex, _count, Look.Tool("section.prev", labels["find.previous"], () => step(-1), 28, "Shift+Enter"), Look.Tool("section.next", labels["find.next"], () => step(1), 28, "Enter"), Look.Tool("close", labels["close"], close, 28, "Esc"),
        }) first.Children.Add(x);
        var second = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 6, 0, 0) };
        second.Children.Add(_with);
        second.Children.Add(Space(8));
        second.Children.Add(Look.Button(labels["find.replace"], () => replace(false)));
        second.Children.Add(Space(6));
        second.Children.Add(Look.Button(labels["find.replaceAll"], () => replace(true)));
        _second = second;
        second.IsEnabled = canEdit;
        var all = new StackPanel();
        all.Children.Add(first);
        all.Children.Add(second);
        Child = Look.Panel(all, 7);
        _pause.Tick += (_, _) =>
        {
            _pause.Stop();
            Changed?.Invoke();
        };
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
                    if (_pause.IsEnabled)
                    {
                        _pause.Stop();
                        Changed?.Invoke();
                    }
                    step(Keyboard.Modifiers.HasFlag(ModifierKeys.Shift) ? -1 : 1);
                    break;
                default: return;
            }
            e.Handled = true;
        };

        ToolButton Option(string text, string tip)
        {
            ToolButton b = null!;
            b = Look.Tool("", labels[tip], () =>
            {
                b.IsChecked = b.IsChecked != true;
                Changed?.Invoke();
            }, 28);
            b.Content = Look.Text(text, 11.5, "Brush.TextDim", semi: true);
            return b;
        }

        static FrameworkElement Space(double w) => new() { Width = w };
    }

    /// <summary>The pattern or an option is another one.</summary>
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

    public bool MatchCase => _case.IsChecked == true;
    public bool WholeWords => _word.IsChecked == true;
    public bool Regex => _regex.IsChecked == true;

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

    public void Stop() => _pause.Stop();
}
