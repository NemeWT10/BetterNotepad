using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;

namespace BetterNotepad.Sheet.Wpf.Controls;

/// <summary>
/// Goal seeking as a small panel over the corner of the sheet, not a window: the sheet stays in reach, so cells can be clicked while it is
/// open. First it asks for the two cells and the goal, then it shows how the search goes and what came out.
/// </summary>
internal sealed class GoalSeekPanel : Border
{
    public enum Stage { Asking, Seeking, Done }

    private readonly SheetLabels _l;
    private readonly TextBlock _title, _say = Kit.Label("");
    private readonly Grid _fields = new(), _state = new();
    private readonly TextBlock _goalValue = Value(), _nowLabel = Kit.Label("", "TextDim"), _nowValue = Value(), _byLabel = Kit.Label("", "TextDim"), _byValue = Value();
    private readonly Button _ok, _cancel, _pause, _step;
    private readonly TranslateTransform _moved = new();
    private Point? _grabbed;
    private TextBox _last;
    private bool _writing;

    public GoalSeekPanel(SheetLabels labels, Action accept, Action cancel, Action pause, Action step)
    {
        _l = labels;
        _title = Kit.Label(labels["goal.title"], size: 13);
        _title.FontWeight = FontWeights.SemiBold;
        _title.Margin = new Thickness(0, 0, 0, 10);
        _say.TextWrapping = TextWrapping.Wrap;
        _say.TextTrimming = TextTrimming.None;
        _say.Margin = new Thickness(0, 0, 0, 10);
        AutomationProperties.SetLiveSetting(_say, AutomationLiveSetting.Polite);
        SetCell = Cell("goal.set", 0);
        Goal = Field("goal.value", 1);
        ByCell = Cell("goal.by", 2);
        _last = SetCell;
        Line(_state, 0, Kit.Label(labels["goal.target"], "TextDim"), _goalValue);
        Line(_state, 1, _nowLabel, _nowValue);
        Line(_state, 2, _byLabel, _byValue);
        (_ok, _cancel) = (Kit.Primary(labels["ok"], accept), Kit.Secondary(labels["goal.cancel"], cancel));
        (_pause, _step) = (Kit.Secondary(labels["goal.pause"], pause), Kit.Secondary(labels["goal.step"], step));
        // the four keep their places while the search begins and ends
        var buttons = new Grid { Margin = new Thickness(0, 4, 0, 0) };
        foreach (var (b, i) in new[] { (_step, 0), (_pause, 1), (_cancel, 3), (_ok, 4) })
        {
            while (buttons.ColumnDefinitions.Count <= i) buttons.ColumnDefinitions.Add(new ColumnDefinition { Width = buttons.ColumnDefinitions.Count == 2 ? new GridLength(1, GridUnitType.Star) : GridLength.Auto });
            Grid.SetColumn(b, i);
            b.Margin = new Thickness(i is 1 or 4 ? 8 : 0, 0, 0, 0);
            buttons.Children.Add(b);
        }
        var all = new StackPanel { Width = 340, Children = { _title, _say, _fields, _state, buttons } };
        Child = Kit.Panel(all, 14);
        (HorizontalAlignment, VerticalAlignment, RenderTransform) = (HorizontalAlignment.Right, VerticalAlignment.Top, _moved);
        KeyboardNavigation.SetTabNavigation(this, KeyboardNavigationMode.Cycle);
        AutomationProperties.SetName(this, labels["goal.title"]);
        PreviewKeyDown += (_, e) =>
        {
            if (e.Key == Key.Escape) cancel();
            else if (e.Key == Key.Enter && Keyboard.FocusedElement is not Button) accept();
            else return;
            e.Handled = true;
        };
        // out of the way of the cells below it
        MouseLeftButtonDown += (_, e) =>
        {
            e.Handled = true;
            _grabbed = e.GetPosition(Parent as IInputElement) - new Vector(_moved.X, _moved.Y);
            CaptureMouse();
        };
        MouseMove += (_, e) =>
        {
            if (_grabbed is not { } from || Parent is not FrameworkElement room) return;
            var at = e.GetPosition(room) - from;
            _moved.X = Math.Clamp(at.X, Math.Min(0, ActualWidth - room.ActualWidth), 0);
            _moved.Y = Math.Clamp(at.Y, 0, Math.Max(0, room.ActualHeight - ActualHeight));
        };
        MouseLeftButtonUp += (_, _) => ReleaseMouseCapture();
        LostMouseCapture += (_, _) => _grabbed = null;
        Ask(null);
    }

    public TextBox SetCell { get; }
    public TextBox Goal { get; }
    public TextBox ByCell { get; }
    public Stage Now { get; private set; }

    /// <summary>What the sentence says (tests).</summary>
    internal string Says => _say.Visibility == Visibility.Visible ? _say.Text : "";

    internal (string Goal, string Now, string By) Shown => (_goalValue.Text, _nowValue.Text, _byValue.Text);

    /// <summary>The text of a cell field is another one: the sheet marks what is meant.</summary>
    public event Action? CellsChanged;

    /// <summary>An arrow key in a cell field while it points at the sheet: down, right.</summary>
    public event Action<int, int>? Walk;

    /// <summary>A click on the sheet is meant for the panel: always while it asks.</summary>
    public bool TakesCells => Now == Stage.Asking;

    /// <summary>The cell field used last gets an address; a click while the goal is typed is for the empty field.</summary>
    public void Take(string address)
    {
        if (Goal.IsKeyboardFocused && ByCell.Text.Length == 0) _last = ByCell;
        _writing = true;
        _last.Text = address;
        _writing = false;
        _last.Focus();
        _last.SelectAll();
        CellsChanged?.Invoke();
    }

    /// <summary>The address the arrow keys walk on from.</summary>
    public string Pointed => _last.Text;

    private static TextBlock Value()
    {
        var t = Kit.Label("");
        t.FontWeight = FontWeights.SemiBold;
        return t;
    }

    private static void Line(Grid grid, int row, FrameworkElement label, FrameworkElement content)
    {
        if (row == 0)
        {
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(150) });
            grid.ColumnDefinitions.Add(new ColumnDefinition());
        }
        grid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        foreach (var (el, column) in new[] { (label, 0), (content, 1) })
        {
            el.Margin = new Thickness(0, 0, 0, 8);
            Grid.SetRow(el, row);
            Grid.SetColumn(el, column);
            grid.Children.Add(el);
        }
    }

    private TextBox Field(string label, int row)
    {
        var box = Kit.Field();
        AutomationProperties.SetName(box, _l[label]);
        Line(_fields, row, Kit.Label(_l[label], "TextDim"), box);
        box.GotKeyboardFocus += static (s, _) => ((TextBox)s).SelectAll();
        box.TextChanged += (_, _) => Complain(null);
        return box;
    }

    private TextBox Cell(string label, int row)
    {
        var box = Field(label, row);
        // like in Excel: arrows point at cells until something is typed, F2 changes between both
        var points = true;
        box.GotKeyboardFocus += (_, _) => (_last, points) = (box, true);
        box.TextChanged += (_, _) =>
        {
            if (_writing) return;
            points = false;
            CellsChanged?.Invoke();
        };
        box.PreviewKeyDown += (_, e) =>
        {
            if (e.Key == Key.F2) points = !points;
            else if (points && Keyboard.Modifiers == ModifierKeys.None && e.Key is Key.Up or Key.Down or Key.Left or Key.Right)
                Walk?.Invoke(e.Key == Key.Up ? -1 : e.Key == Key.Down ? 1 : 0, e.Key == Key.Left ? -1 : e.Key == Key.Right ? 1 : 0);
            else return;
            e.Handled = true;
        };
        return box;
    }

    /// <summary>Asks for cells and goal; <paramref name="problem"/> says what is wrong with them.</summary>
    public void Ask(string? problem, TextBox? at = null)
    {
        Now = Stage.Asking;
        _title.Text = _l["goal.title"];
        (_fields.Visibility, _state.Visibility) = (Visibility.Visible, Visibility.Collapsed);
        _pause.Visibility = _step.Visibility = Visibility.Collapsed;
        _ok.IsEnabled = true;
        Complain(problem);
        if (at is null) return;
        _last = ReferenceEquals(at, Goal) ? ByCell : at;
        at.Focus();
        at.SelectAll();
    }

    private void Complain(string? problem)
    {
        if (Now != Stage.Asking) return;
        Say(problem ?? "", "Danger");
    }

    private void Say(string text, string brush)
    {
        _say.Text = text;
        _say.Visibility = text.Length == 0 ? Visibility.Collapsed : Visibility.Visible;
        _say.SetResourceReference(TextBlock.ForegroundProperty, "Brush." + brush);
    }

    public void Seek(string set, string goal, string by)
    {
        Now = Stage.Seeking;
        _title.Text = _l["goal.status"];
        (_fields.Visibility, _state.Visibility) = (Visibility.Collapsed, Visibility.Visible);
        _pause.Visibility = _step.Visibility = Visibility.Visible;
        _goalValue.Text = goal;
        _nowLabel.Text = _l.Format("goal.now", set);
        _byLabel.Text = _l.Format("goal.input", by);
        Paused(false);
        _pause.Focus();
    }

    /// <summary>While it waits, one number after the other can be tried, or the nearest one so far taken.</summary>
    public void Paused(bool on)
    {
        _pause.Content = _l[on ? "goal.resume" : "goal.pause"];
        _step.IsEnabled = _ok.IsEnabled = on;
    }

    public void Progress(string text, string now, string by)
    {
        Say(text, "Text");
        (_nowValue.Text, _byValue.Text) = (now, by);
    }

    public void Finish(string text, bool found, string now, string by)
    {
        Now = Stage.Done;
        Say(text, found ? "Text" : "Danger");
        (_nowValue.Text, _byValue.Text) = (now, by);
        _pause.Visibility = _step.Visibility = Visibility.Collapsed;
        _ok.IsEnabled = true;
        _ok.Focus();
    }
}
