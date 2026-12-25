using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Effects;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Icons;

namespace BetterNotepad.Office.Wpf.Viewing;

/// <summary>
/// The small controls of panels, bars and dialogs over the pages, in the app's look. Templates of their own, so the library shows the
/// same in the app, in samples and in tests.
/// </summary>
internal static class Look
{
    private const string Ns = "xmlns=\"http://schemas.microsoft.com/winfx/2006/xaml/presentation\" xmlns:x=\"http://schemas.microsoft.com/winfx/2006/xaml\"";

    private static ControlTemplate? _tool, _button, _field, _row;

    private static ControlTemplate Template(ref ControlTemplate? kept, string xaml) => kept ??= Templates.Parse(xaml.Replace("<ControlTemplate ", "<ControlTemplate " + Ns + " ", StringComparison.Ordinal));

    // ───────────── surfaces ─────────────

    /// <summary>A floating panel: solid ground, 1 px line, soft shadow.</summary>
    public static Border Panel(UIElement? child, double padding = 5, double radius = 11)
    {
        // the shadow belongs to a plate of its own behind the panel: text inside of an effect would be drawn soft
        var plate = new Border { CornerRadius = new CornerRadius(radius), Effect = new DropShadowEffect { BlurRadius = 22, ShadowDepth = 5, Direction = 270, Opacity = 0.22, RenderingBias = RenderingBias.Performance }, IsHitTestVisible = false };
        var face = new Border { Child = child, Padding = new Thickness(padding), CornerRadius = new CornerRadius(radius), BorderThickness = new Thickness(1) };
        plate.SetResourceReference(Border.BackgroundProperty, "Brush.Surface");
        face.SetResourceReference(Border.BackgroundProperty, "Brush.Surface");
        face.SetResourceReference(Border.BorderBrushProperty, "Brush.BorderStrong");
        // clicks and the arrow cursor stop here
        var b = new Border { Child = new Grid { Children = { plate, face } }, SnapsToDevicePixels = true, UseLayoutRounding = true, Cursor = Cursors.Arrow };
        b.MouseDown += static (_, e) => e.Handled = true;
        TextOptions.SetTextFormattingMode(b, TextFormattingMode.Display);
        return b;
    }

    public static TextBlock Text(string text, double size = Txt.Label, string brush = "Brush.Text", bool semi = false)
    {
        var t = new TextBlock { Text = text, FontFamily = Txt.Ui, FontSize = size, FontWeight = semi ? FontWeights.SemiBold : FontWeights.Normal, VerticalAlignment = VerticalAlignment.Center };
        t.SetResourceReference(TextBlock.ForegroundProperty, brush);
        return t;
    }

    public static FrameworkElement Line(bool vertical)
    {
        var b = new Border { SnapsToDevicePixels = true };
        if (vertical)
        {
            b.Width = 1;
            b.Margin = new Thickness(5, 5, 5, 5);
        }
        else
        {
            b.Height = 1;
            b.Margin = new Thickness(0, 5, 0, 5);
        }
        b.SetResourceReference(Border.BackgroundProperty, "Brush.Border");
        return b;
    }

    // ───────────── buttons ─────────────

    /// <summary>A square button with one of the ribbon's icons.</summary>
    public static ToolButton Tool(string icon, string tip, Action run, double size = 32, string? keys = null)
    {
        var b = new ToolButton(icon)
        {
            Width = size, Height = size, Focusable = false, Cursor = Cursors.Hand, ToolTip = keys is null ? tip : tip + "  (" + keys + ")",
            Template = Template(ref _tool, """
                <ControlTemplate TargetType="ToggleButton">
                  <Grid Background="Transparent">
                    <Border x:Name="On" CornerRadius="7" Background="{DynamicResource Brush.AccentSoft}" Opacity="0"/>
                    <Border x:Name="Bg" CornerRadius="7" Background="Transparent"/>
                    <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                  </Grid>
                  <ControlTemplate.Triggers>
                    <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bg" Property="Background" Value="{DynamicResource Brush.PanelHover}"/></Trigger>
                    <Trigger Property="IsPressed" Value="True"><Setter TargetName="Bg" Property="Background" Value="{DynamicResource Brush.PanelPressed}"/></Trigger>
                    <Trigger Property="IsChecked" Value="True"><Setter TargetName="On" Property="Opacity" Value="1"/></Trigger>
                    <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.35"/></Trigger>
                  </ControlTemplate.Triggers>
                </ControlTemplate>
                """),
        };
        ToolTipService.SetInitialShowDelay(b, 450);
        AutomationProperties.SetName(b, tip);
        b.Click += (_, _) => run();
        return b;
    }

    /// <summary>A button with text; the primary one of a dialog has the accent color.</summary>
    public static Button Button(string text, Action run, bool primary = false)
    {
        var b = new Button
        {
            Content = text, FontFamily = Txt.Ui, FontSize = Txt.Label, Height = 30, MinWidth = 76, Padding = new Thickness(14, 0, 14, 0), Cursor = Cursors.Hand, FocusVisualStyle = null, Tag = primary ? "primary" : null,
            Template = Template(ref _button, """
                <ControlTemplate TargetType="Button">
                  <Border x:Name="Bg" CornerRadius="8" BorderThickness="1" Background="{DynamicResource Brush.SurfaceHover}" BorderBrush="{DynamicResource Brush.BorderStrong}" Padding="{TemplateBinding Padding}" SnapsToDevicePixels="True">
                    <Grid>
                      <ContentPresenter x:Name="Text" HorizontalAlignment="Center" VerticalAlignment="Center" TextElement.Foreground="{DynamicResource Brush.Text}"/>
                    </Grid>
                  </Border>
                  <ControlTemplate.Triggers>
                    <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bg" Property="Background" Value="{DynamicResource Brush.SurfacePressed}"/></Trigger>
                    <Trigger Property="Tag" Value="primary">
                      <Setter TargetName="Bg" Property="Background" Value="{DynamicResource Brush.AccentFill}"/>
                      <Setter TargetName="Bg" Property="BorderBrush" Value="Transparent"/>
                      <Setter TargetName="Text" Property="TextElement.Foreground" Value="{DynamicResource Brush.OnAccent}"/>
                    </Trigger>
                    <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Bg" Property="BorderBrush" Value="{DynamicResource Brush.Accent}"/></Trigger>
                    <Trigger Property="IsPressed" Value="True"><Setter TargetName="Bg" Property="Opacity" Value="0.8"/></Trigger>
                    <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
                  </ControlTemplate.Triggers>
                </ControlTemplate>
                """),
        };
        b.Click += (_, _) => run();
        return b;
    }

    /// <summary>A clickable row of a list: icon, text, quiet text at the end.</summary>
    public static Button Row(UIElement content, Action run)
    {
        var b = new Button
        {
            Content = content, HorizontalContentAlignment = HorizontalAlignment.Stretch, Cursor = Cursors.Hand, Focusable = false, FocusVisualStyle = null, Padding = new Thickness(8, 5, 8, 5),
            Template = Template(ref _row, """
                <ControlTemplate TargetType="Button">
                  <Border x:Name="Bg" CornerRadius="7" Background="Transparent" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center"/></Border>
                  <ControlTemplate.Triggers>
                    <Trigger Property="Tag" Value="on"><Setter TargetName="Bg" Property="Background" Value="{DynamicResource Brush.AccentSoft}"/></Trigger>
                    <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bg" Property="Background" Value="{DynamicResource Brush.PanelHover}"/></Trigger>
                    <Trigger Property="IsPressed" Value="True"><Setter TargetName="Bg" Property="Background" Value="{DynamicResource Brush.PanelPressed}"/></Trigger>
                  </ControlTemplate.Triggers>
                </ControlTemplate>
                """),
        };
        b.Click += (_, _) => run();
        return b;
    }

    // ───────────── fields ─────────────

    public static TextBox Field(string text, string placeholder = "", bool lines = false)
    {
        var t = new TextBox
        {
            Text = text, Tag = placeholder, FontFamily = Txt.Ui, FontSize = 12.5, MinHeight = 30, Padding = new Thickness(8, 5, 8, 5), AcceptsReturn = lines, TextWrapping = lines ? TextWrapping.Wrap : TextWrapping.NoWrap,
            VerticalContentAlignment = lines ? VerticalAlignment.Top : VerticalAlignment.Center, FocusVisualStyle = null, VerticalScrollBarVisibility = lines ? ScrollBarVisibility.Auto : ScrollBarVisibility.Hidden,
            Template = Template(ref _field, """
                <ControlTemplate TargetType="TextBox">
                  <Border x:Name="Bg" CornerRadius="8" BorderThickness="1" Background="{DynamicResource Brush.BgAlt}" BorderBrush="{DynamicResource Brush.BorderStrong}" SnapsToDevicePixels="True">
                    <Grid>
                      <TextBlock x:Name="Hint" Text="{TemplateBinding Tag}" Foreground="{DynamicResource Brush.TextFaint}" Margin="10,5,8,5" VerticalAlignment="{TemplateBinding VerticalContentAlignment}" IsHitTestVisible="False" Visibility="Collapsed" TextTrimming="CharacterEllipsis"/>
                      <ScrollViewer x:Name="PART_ContentHost" VerticalAlignment="{TemplateBinding VerticalContentAlignment}" Focusable="False"/>
                    </Grid>
                  </Border>
                  <ControlTemplate.Triggers>
                    <Trigger Property="Text" Value=""><Setter TargetName="Hint" Property="Visibility" Value="Visible"/></Trigger>
                    <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Bg" Property="BorderBrush" Value="{DynamicResource Brush.Accent}"/></Trigger>
                    <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.5"/></Trigger>
                  </ControlTemplate.Triggers>
                </ControlTemplate>
                """),
        };
        t.SetResourceReference(Control.ForegroundProperty, "Brush.Text");
        t.SetResourceReference(TextBoxBase.CaretBrushProperty, "Brush.Text");
        t.SetResourceReference(TextBoxBase.SelectionBrushProperty, "Brush.Accent");
        return t;
    }
}

/// <summary>An icon button that can stay lit; the click itself never switches it — the state of the document does.</summary>
internal sealed class ToolButton : ToggleButton
{
    public ToolButton(string icon)
    {
        Icon = icon;
        Content = new IconView { Icon = icon, Width = 20, Height = 20 };
    }

    public string Icon { get; }

    protected override void OnToggle()
    {
    }
}
