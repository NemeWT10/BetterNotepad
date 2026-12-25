using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Sheet.Wpf.Editing;

namespace BetterNotepad.Sheet.Wpf.Controls;

/// <summary>Name box, cancel / enter / insert function, and the content of the active cell, which can be pulled open for long formulas.</summary>
internal sealed class FormulaBar : Grid
{
    private const double Closed = 26, Open = 104;

    private readonly TextBox _name;
    private readonly Button _cancel, _accept, _expand;
    private readonly Border _frame;
    private readonly SheetLabels _l;
    private bool _open, _editing, _byHand;

    public FormulaBar(SheetLabels labels)
    {
        _l = labels;
        Margin = new Thickness(6, 4, 6, 4);
        ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(104), MinWidth = 64, MaxWidth = 320 });
        ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        ColumnDefinitions.Add(new ColumnDefinition());

        _name = Kit.Field();
        _name.Height = Closed;
        _name.Padding = new Thickness(6, 0, 22, 0);
        _name.VerticalAlignment = VerticalAlignment.Top;
        _name.ToolTip = _l["namebox"];
        AutomationProperties.SetName(_name, _l["namebox"]);
        _name.GotKeyboardFocus += (_, _) => _name.Dispatcher.BeginInvoke(_name.SelectAll);
        _name.PreviewKeyDown += OnNameKey;
        _name.LostKeyboardFocus += (_, _) => _name.Text = _shownName;
        Children.Add(_name);
        var names = Kit.Flat(new IconView("chevron.down", 10), _l["namebox.list"], () => NamesRequested?.Invoke(_name), 20, 20);
        names.HorizontalAlignment = HorizontalAlignment.Right;
        names.VerticalAlignment = VerticalAlignment.Top;
        names.Margin = new Thickness(0, 3, 3, 0);
        names.Content = Chevron();
        Children.Add(names);

        var grip = new GridSplitter { Width = 8, Focusable = false, HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Stretch, Template = Kit.Template("""
            <ControlTemplate TargetType="GridSplitter"><Border Background="Transparent"/></ControlTemplate>
            """) };
        SetColumn(grip, 1);
        Children.Add(grip);

        var buttons = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Top, Height = Closed, Margin = new Thickness(0, 0, 6, 0) };
        _cancel = Kit.Flat(new IconView("close", 14), _l["cancel"], () => Cancelled?.Invoke(), 26, 24);
        _accept = Kit.Flat(new IconView("check", 14), _l["accept"], () => Accepted?.Invoke(), 26, 24);
        var function = Kit.Flat(new IconView("fx", 16), _l["function"], () => FunctionRequested?.Invoke(), 28, 24);
        foreach (var b in new[] { _cancel, _accept, function }) buttons.Children.Add(b);
        SetColumn(buttons, 2);
        Children.Add(buttons);

        Box = new FormulaBox { TextWrapping = TextWrapping.Wrap, FontFamily = Kit.Ui, FontSize = 13, Padding = new Thickness(5, 3, 2, 3), VerticalScrollBarVisibility = ScrollBarVisibility.Hidden };
        Box.SetResourceReference(ForegroundWatch, "Brush.Text");
        AutomationProperties.SetName(Box, _l["formulabar"]);
        _expand = Kit.Flat(Chevron(), _l["expand"], () =>
        {
            _byHand = true;
            IsOpen = !IsOpen;
        }, 22, 22);
        _expand.VerticalAlignment = VerticalAlignment.Top;
        _expand.HorizontalAlignment = HorizontalAlignment.Right;
        _expand.Margin = new Thickness(0, 1, 1, 0);
        var inner = new Grid();
        inner.ColumnDefinitions.Add(new ColumnDefinition());
        inner.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        inner.Children.Add(Box);
        SetColumn(_expand, 1);
        inner.Children.Add(_expand);
        _frame = new Border { CornerRadius = new CornerRadius(5), BorderThickness = new Thickness(1), Height = Closed, Child = inner, VerticalAlignment = VerticalAlignment.Top };
        _frame.SetResourceReference(Border.BackgroundProperty, "Brush.Bg");
        _frame.SetResourceReference(Border.BorderBrushProperty, "Brush.BorderStrong");
        Box.IsKeyboardFocusedChanged += (_, _) => _frame.SetResourceReference(Border.BorderBrushProperty, Box.IsKeyboardFocused ? "Brush.Accent" : "Brush.BorderStrong");
        SetColumn(_frame, 3);
        Children.Add(_frame);
        IsEditing = false;
    }

    /// <summary>The formula box paints its own letters: it has to hear of the theme's text color.</summary>
    private static readonly DependencyProperty ForegroundWatch = DependencyProperty.RegisterAttached("Ink", typeof(Brush), typeof(FormulaBar), new PropertyMetadata(null, static (d, e) =>
    {
        if (d is FormulaBox b && e.NewValue is Brush brush) b.Ink = brush;
    }));

    private string _shownName = "";

    public FormulaBox Box { get; }

    internal string NameText => _name.Text;

    public event Action? Cancelled, Accepted, FunctionRequested;

    /// <summary>Enter in the name box: an address or a name.</summary>
    public event Action<string>? NameEntered;

    /// <summary>The arrow of the name box; the argument is where the list belongs.</summary>
    public event Action<FrameworkElement>? NamesRequested;

    /// <summary>Esc in the name box: the keyboard goes back to the sheet.</summary>
    public event Action? Left;

    public bool IsReadOnly
    {
        get => Box.IsReadOnly;
        set => Box.IsReadOnly = value;
    }

    public bool IsEditing
    {
        get => _editing;
        set
        {
            _editing = value;
            _cancel.IsEnabled = _accept.IsEnabled = value;
        }
    }

    public bool IsOpen
    {
        get => _open;
        set
        {
            if (_open == value) return;
            _open = value;
            _expand.ToolTip = _l[value ? "collapse" : "expand"];
            _expand.RenderTransformOrigin = new Point(0.5, 0.5);
            _expand.RenderTransform = value ? new RotateTransform(180) : Transform.Identity;
            Office.Wpf.Controls.OfficeMotion.To(_frame, HeightProperty, value ? Open : Closed, 160);
        }
    }

    /// <summary>A long text being typed opens the bar by itself (and it closes again after), unless the user set it.</summary>
    public void TextGrew()
    {
        if (!_byHand && Box is { IsKeyboardFocused: true, LineCount: > 1 }) IsOpen = true;
    }

    public void Show(string name, string text)
    {
        _shownName = name;
        if (!_name.IsKeyboardFocused) _name.Text = name;
        if (Box.Text != text)
        {
            Box.Text = text;
            Box.ScrollToHome();
        }
        if (!_byHand) IsOpen = false;
    }

    /// <summary>While dragging: "5 R × 3 C" instead of the address.</summary>
    public void ShowSize(string size) => _name.Text = size;

    public void FocusName()
    {
        _name.Focus();
        _name.SelectAll();
    }

    private void OnNameKey(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
        {
            e.Handled = true;
            var text = _name.Text.Trim();
            Left?.Invoke();
            if (text.Length > 0 && text != _shownName) NameEntered?.Invoke(text);
        }
        else if (e.Key == Key.Escape)
        {
            e.Handled = true;
            _name.Text = _shownName;
            Left?.Invoke();
        }
    }

    internal static FrameworkElement Chevron()
    {
        var p = new System.Windows.Shapes.Path { Data = System.Windows.Media.Geometry.Parse("M0,0 L4,4 L8,0"), StrokeThickness = 1.4, StrokeStartLineCap = PenLineCap.Round,
            StrokeEndLineCap = PenLineCap.Round, StrokeLineJoin = PenLineJoin.Round, Width = 8, Height = 5, Stretch = Stretch.None, HorizontalAlignment = HorizontalAlignment.Center,
            VerticalAlignment = VerticalAlignment.Center };
        p.SetResourceReference(System.Windows.Shapes.Shape.StrokeProperty, "Brush.TextDim");
        return p;
    }
}
