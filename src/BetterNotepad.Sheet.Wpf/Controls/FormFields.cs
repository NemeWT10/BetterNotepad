using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;

namespace BetterNotepad.Sheet.Wpf.Controls;

/// <summary>Controls the sheet's forms need besides text, numbers and check boxes: drop-downs, lists, colors, texts of several lines.</summary>
internal static class FormFields
{
    /// <summary>One of many: a drop-down list.</summary>
    public static ComboBox Combo(IEnumerable<string> items, int selected, double width = 220)
    {
        var c = new ComboBox { Width = width, Height = 32, FontFamily = Kit.Ui, FontSize = 13, Template = ComboTemplate, ItemContainerStyle = ComboItems, MaxDropDownHeight = 280,
            FocusVisualStyle = null };
        c.SetResourceReference(Control.ForegroundProperty, "Brush.Text");
        foreach (var i in items) c.Items.Add(i);
        c.SelectedIndex = Math.Clamp(selected, -1, c.Items.Count - 1);
        return c;
    }

    /// <summary>A list with everything in view; <paramref name="chosen"/> also on a double click (null = nothing happens then).</summary>
    public static ListBox List(IEnumerable<object> items, int selected, double width, double height)
    {
        var l = new ListBox { MinWidth = width, Height = height, FontFamily = Kit.Ui, FontSize = 13, Template = ListTemplate, ItemContainerStyle = ListItems, FocusVisualStyle = null };
        l.SetValue(ScrollViewer.HorizontalScrollBarVisibilityProperty, ScrollBarVisibility.Disabled);
        VirtualizingPanel.SetVirtualizationMode(l, VirtualizationMode.Recycling);
        l.SetResourceReference(Control.ForegroundProperty, "Brush.Text");
        foreach (var i in items) l.Items.Add(i);
        l.SelectedIndex = Math.Clamp(selected, -1, l.Items.Count - 1);
        // the keyboard goes to an entry at once: on the list itself the first Tab would only lead into it
        l.GotKeyboardFocus += static (s, e) =>
        {
            var list = (ListBox)s;
            if (!ReferenceEquals(e.NewFocus, list) || list.Items.Count == 0) return;
            list.UpdateLayout();
            (list.ItemContainerGenerator.ContainerFromIndex(Math.Max(0, list.SelectedIndex)) as ListBoxItem)?.Focus();
        };
        l.Loaded += static (s, _) =>
        {
            if (((ListBox)s).SelectedItem is { } item) ((ListBox)s).ScrollIntoView(item);
        };
        return l;
    }

    /// <summary>A list whose entries have check boxes; Space changes the marked one.</summary>
    public static ListBox Checks(IEnumerable<(string Text, bool On)> items, double width, double height)
    {
        var l = List(items.Select(static i => (object)new CheckBox { Content = i.Text, IsChecked = i.On, Focusable = false }), 0, width, height);
        l.Resources.Add(typeof(CheckBox), FilterPopup.CheckStyle());
        l.PreviewKeyDown += static (s, e) =>
        {
            if (e.Key != Key.Space || ((ListBox)s).SelectedItem is not CheckBox c) return;
            c.IsChecked = c.IsChecked != true;
            e.Handled = true;
        };
        return l;
    }

    public static IReadOnlyList<int> Checked(ListBox l) => [.. Enumerable.Range(0, l.Items.Count).Where(i => ((CheckBox)l.Items[i]).IsChecked == true)];

    /// <summary>A text of several lines; Enter makes a new one, Ctrl+Enter accepts the form.</summary>
    public static TextBox Lines(string text, double width, double height)
    {
        var t = Kit.Field();
        (t.Width, t.Height, t.AcceptsReturn, t.TextWrapping, t.Text) = (width, height, true, TextWrapping.Wrap, text);
        (t.VerticalContentAlignment, t.Padding, t.VerticalScrollBarVisibility, t.FontSize) = (VerticalAlignment.Top, new Thickness(7, 6, 7, 6), ScrollBarVisibility.Auto, 13);
        t.CaretIndex = text.Length;
        return t;
    }

    /// <summary>A field whose letters are not shown.</summary>
    public static PasswordBox Password()
    {
        var p = new PasswordBox { Width = 200, Height = 32, FontFamily = Kit.Ui, FontSize = 13, Padding = new Thickness(6, 0, 6, 0), VerticalContentAlignment = VerticalAlignment.Center, BorderThickness = new Thickness(1), Template = PasswordTemplate };
        p.SetResourceReference(Control.BackgroundProperty, "Brush.Bg");
        p.SetResourceReference(Control.BorderBrushProperty, "Brush.BorderStrong");
        p.SetResourceReference(Control.ForegroundProperty, "Brush.Text");
        p.SetResourceReference(PasswordBox.CaretBrushProperty, "Brush.Accent");
        p.SetResourceReference(PasswordBox.SelectionBrushProperty, "Brush.Accent");
        return p;
    }

    private static readonly ControlTemplate PasswordTemplate = Kit.Template("""
        <ControlTemplate TargetType="PasswordBox">
            <Border x:Name="B" CornerRadius="5" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}">
                <ScrollViewer x:Name="PART_ContentHost" Margin="{TemplateBinding Padding}" VerticalAlignment="Center" HorizontalScrollBarVisibility="Hidden" VerticalScrollBarVisibility="Hidden"/>
            </Border>
            <ControlTemplate.Triggers>
                <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="B" Property="BorderBrush" Value="{DynamicResource Brush.Accent}"/></Trigger>
            </ControlTemplate.Triggers>
        </ControlTemplate>
        """);

    /// <summary>A sentence that may change while the form is open.</summary>
    public static TextBlock Note(string text = "", double width = 340) => new() { Text = text, Width = width, FontFamily = Kit.Ui, FontSize = 12, TextWrapping = TextWrapping.Wrap };

    private static readonly ControlTemplate ComboTemplate = Kit.Template("""
        <ControlTemplate TargetType="ComboBox">
            <Grid>
                <ToggleButton Focusable="False" ClickMode="Press" IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}">
                    <ToggleButton.Template>
                        <ControlTemplate TargetType="ToggleButton">
                            <Border x:Name="B" CornerRadius="8" Background="{DynamicResource Brush.BgAlt}" BorderBrush="{DynamicResource Brush.BorderStrong}" BorderThickness="1">
                                <Path HorizontalAlignment="Right" VerticalAlignment="Center" Margin="0,0,11,0" Data="M0,0 L4,4 L8,0" StrokeThickness="1.4" Stroke="{DynamicResource Brush.TextDim}"/>
                            </Border>
                            <ControlTemplate.Triggers>
                                <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{DynamicResource Brush.SurfaceHover}"/></Trigger>
                            </ControlTemplate.Triggers>
                        </ControlTemplate>
                    </ToggleButton.Template>
                </ToggleButton>
                <Border x:Name="F" CornerRadius="8" BorderBrush="{DynamicResource Brush.Accent}" BorderThickness="1" IsHitTestVisible="False" Visibility="Collapsed"/>
                <ContentPresenter Margin="10,0,26,0" VerticalAlignment="Center" IsHitTestVisible="False" Content="{TemplateBinding SelectionBoxItem}"
                    ContentTemplate="{TemplateBinding SelectionBoxItemTemplate}"/>
                <Popup x:Name="PART_Popup" IsOpen="{TemplateBinding IsDropDownOpen}" AllowsTransparency="True" Focusable="False" Placement="Bottom" VerticalOffset="2">
                    <Border MinWidth="{TemplateBinding ActualWidth}" MaxHeight="{TemplateBinding MaxDropDownHeight}" CornerRadius="8" Padding="4" Background="{DynamicResource Brush.Panel}"
                        BorderBrush="{DynamicResource Brush.PanelBorder}" BorderThickness="1">
                        <ScrollViewer VerticalScrollBarVisibility="Auto"><ItemsPresenter KeyboardNavigation.DirectionalNavigation="Contained"/></ScrollViewer>
                    </Border>
                </Popup>
            </Grid>
            <ControlTemplate.Triggers>
                <Trigger Property="IsKeyboardFocusWithin" Value="True"><Setter TargetName="F" Property="Visibility" Value="Visible"/></Trigger>
                <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
            </ControlTemplate.Triggers>
        </ControlTemplate>
        """);

    private static readonly ControlTemplate ListTemplate = Kit.Template("""
        <ControlTemplate TargetType="ListBox">
            <Border x:Name="B" CornerRadius="8" Padding="4" Background="{DynamicResource Brush.BgAlt}" BorderBrush="{DynamicResource Brush.BorderStrong}" BorderThickness="1">
                <ScrollViewer Focusable="False"><ItemsPresenter/></ScrollViewer>
            </Border>
            <ControlTemplate.Triggers>
                <Trigger Property="IsKeyboardFocusWithin" Value="True"><Setter TargetName="B" Property="BorderBrush" Value="{DynamicResource Brush.Accent}"/></Trigger>
                <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
            </ControlTemplate.Triggers>
        </ControlTemplate>
        """);

    private static readonly Style ListItems = Items(typeof(ListBoxItem), "ListBoxItem", "IsMouseOver");

    private static readonly Style ComboItems = Items(typeof(ComboBoxItem), "ComboBoxItem", "IsHighlighted");

    private static Style Items(Type type, string name, string hover)
    {
        var s = new Style(type);
        s.Setters.Add(new Setter(FrameworkElement.FocusVisualStyleProperty, null));
        s.Setters.Add(new Setter(Control.TemplateProperty, Kit.Template($$"""
            <ControlTemplate TargetType="{{name}}">
                <Border x:Name="B" CornerRadius="5" Padding="8,4" Background="Transparent"><ContentPresenter/></Border>
                <ControlTemplate.Triggers>
                    <Trigger Property="{{hover}}" Value="True"><Setter TargetName="B" Property="Background" Value="{DynamicResource Brush.PanelHover}"/></Trigger>
                    <Trigger Property="IsSelected" Value="True"><Setter TargetName="B" Property="Background" Value="{DynamicResource Brush.AccentSoft}"/></Trigger>
                </ControlTemplate.Triggers>
            </ControlTemplate>
            """)));
        s.Seal();
        return s;
    }
}

/// <summary>A color of a form: shows it and opens the ribbon's palette.</summary>
internal sealed class ColorField : Button
{
    private const string PaletteCommand = "form.color";
    private readonly MenuHost _host;
    private readonly string _empty;
    private readonly Border _plate = new() { Height = 16, CornerRadius = new CornerRadius(3), BorderThickness = new Thickness(1) };
    private UIElement? _root;

    /// <param name="empty">"color.none" or "color.auto": what no color means here.</param>
    public ColorField(RibbonColor value, string empty, RibbonLabels labels, RibbonMemory memory, Theme theme)
    {
        (Value, _empty) = (value, empty);
        (Width, Height, Template, FocusVisualStyle) = (110, 32, ButtonTemplate, null);
        _plate.SetResourceReference(Border.BorderBrushProperty, "Brush.BorderStrong");
        Content = _plate;
        var commands = new RibbonCommands().Add<RibbonColor>(PaletteCommand, static _ => { }, () => new RibbonState(true, false, Value));
        _host = new MenuHost(this, commands, labels, memory, (_, v) =>
        {
            if (v is not RibbonColor c) return;
            Value = c;
            Touched = true;
            Show();
            Changed?.Invoke();
        }) { Theme = theme };
        Click += (_, _) =>
        {
            if (_host.Popups.IsOpen) _host.Popups.CloseAll();
            else Open();
        };
        Unloaded += (_, _) => _host.Popups.CloseAll();
        _host.Popups.AllClosed += () =>
        {
            if (_root is not null) _root.PreviewMouseDown -= Elsewhere;
            _root = null;
        };
        Show();
    }

    public RibbonColor Value { get; private set; }

    /// <summary>A color was chosen since the form opened, be it the same.</summary>
    public bool Touched { get; private set; }

    internal bool IsPaletteOpen => _host.Popups.IsOpen;

    /// <summary>What a choice in the palette does.</summary>
    internal void Take(RibbonColor c) => _host.Run(PaletteCommand, c);

    public event Action? Changed;

    private void Open()
    {
        _host.Open(new RibbonPopup(new ColorsPart(PaletteCommand, _empty)), this);
        // the form is a popup itself: clicks in it do not reach the window the palette listens to
        _root = PresentationSource.FromVisual(this)?.RootVisual as UIElement;
        if (_root is not null) _root.PreviewMouseDown += Elsewhere;
    }

    private void Elsewhere(object sender, MouseButtonEventArgs e)
    {
        if (!IsMouseOver) _host.Popups.CloseAll();
    }

    private void Show()
    {
        _plate.Background = Value.Color is { } c ? Drawing.Ink.Brush(c) : null;
        _plate.BorderThickness = new Thickness(Value.Color is null ? 0 : 1);
        _plate.Child = Value.Color is null ? Kit.Label(_host.Labels[_empty], "TextDim", 11.5) : null;
        AutomationProperties.SetHelpText(this, Value.Color is { } k ? $"#{k.Value & 0xFFFFFF:X6}" : _host.Labels[_empty]);
        ToolTip = Value.Color is null ? _host.Labels[_empty] : null;
    }

    private static readonly ControlTemplate ButtonTemplate = Kit.Template("""
        <ControlTemplate TargetType="Button">
            <Border x:Name="B" CornerRadius="8" Padding="8,0,26,0" Background="{DynamicResource Brush.BgAlt}" BorderBrush="{DynamicResource Brush.BorderStrong}" BorderThickness="1">
                <Grid>
                    <ContentPresenter VerticalAlignment="Center"/>
                    <Path HorizontalAlignment="Right" VerticalAlignment="Center" Margin="0,0,-17,0" Data="M0,0 L4,4 L8,0" StrokeThickness="1.4" Stroke="{DynamicResource Brush.TextDim}"/>
                </Grid>
            </Border>
            <ControlTemplate.Triggers>
                <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{DynamicResource Brush.SurfaceHover}"/></Trigger>
                <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="B" Property="BorderBrush" Value="{DynamicResource Brush.Accent}"/></Trigger>
            </ControlTemplate.Triggers>
        </ControlTemplate>
        """);
}
