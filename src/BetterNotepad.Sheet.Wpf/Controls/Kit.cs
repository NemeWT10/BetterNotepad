using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Effects;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Fonts;
using BetterNotepad.Office.Wpf.Icons;

namespace BetterNotepad.Sheet.Wpf.Controls;

/// <summary>Small building blocks of the view's own controls, in the app's look: floating panels, flat buttons, line icons.</summary>
internal static class Kit
{
    public static readonly FontFamily Ui = new("Segoe UI Variable Text, Segoe UI");

    /// <summary>A floating panel (menus, lists, cards) in the theme's colors with a soft shadow.</summary>
    public static Border Panel(UIElement child, double padding = 4)
    {
        var b = new Border { Child = child, CornerRadius = new CornerRadius(8), BorderThickness = new Thickness(1), Padding = new Thickness(padding), Margin = new Thickness(10, 4, 10, 14),
            SnapsToDevicePixels = true };
        b.SetResourceReference(Border.BackgroundProperty, "Brush.Surface");
        b.SetResourceReference(Border.BorderBrushProperty, "Brush.BorderStrong");
        b.Effect = new DropShadowEffect { BlurRadius = 16, ShadowDepth = 4, Direction = 270, Opacity = 0.28, Color = Colors.Black };
        TextBlock.SetFontFamily(b, Ui);
        TextBlock.SetFontSize(b, 12.5);
        b.SetResourceReference(TextBlock.ForegroundProperty, "Brush.Text");
        Skin.Follow(b);
        return b;
    }

    /// <summary>A popup that holds such a panel; it opens with the app's short spring.</summary>
    public static Popup Popup(UIElement content, UIElement target, bool staysOpen = false, double padding = 4)
    {
        var panel = Panel(content, padding);
        var p = new Popup { Child = panel, PlacementTarget = target, AllowsTransparency = true, StaysOpen = staysOpen, Placement = PlacementMode.Relative, PopupAnimation = PopupAnimation.None };
        p.Opened += (_, _) => OfficeMotion.Appear(panel, -6, 0.98, 160);
        return p;
    }

    /// <summary>A flat button: transparent, a soft plate under the mouse.</summary>
    public static Button Flat(object content, string? tip, Action click, double width = double.NaN, double height = 26)
    {
        var b = new Button { Content = content, ToolTip = tip, Width = width, Height = height, Focusable = false, Cursor = Cursors.Arrow, Template = FlatTemplate,
            HorizontalContentAlignment = HorizontalAlignment.Center, FontFamily = Ui, FontSize = 12.5 };
        b.SetResourceReference(Control.ForegroundProperty, "Brush.Text");
        b.Click += (_, _) => click();
        if (tip is not null) System.Windows.Automation.AutomationProperties.SetName(b, tip);
        return b;
    }

    /// <summary>The filled button of a popup (OK).</summary>
    public static Button Primary(string text, Action click)
    {
        var b = new Button { Content = text, MinWidth = 76, Height = 28, Template = PrimaryTemplate, FontFamily = Ui, FontSize = 12.5, FontWeight = FontWeights.SemiBold, IsDefault = false };
        b.SetResourceReference(Control.BackgroundProperty, "Brush.Accent");
        b.SetResourceReference(Control.ForegroundProperty, "Brush.OnAccent");
        b.Click += (_, _) => click();
        return b;
    }

    public static Button Secondary(string text, Action click)
    {
        var b = new Button { Content = text, MinWidth = 76, Height = 28, Template = SecondaryTemplate, FontFamily = Ui, FontSize = 12.5 };
        b.SetResourceReference(Control.ForegroundProperty, "Brush.Text");
        b.SetResourceReference(Control.BorderBrushProperty, "Brush.BorderStrong");
        b.Click += (_, _) => click();
        return b;
    }

    /// <summary>A plain one-line field for popups.</summary>
    public static TextBox Field()
    {
        var t = new TextBox { Height = 28, Padding = new Thickness(6, 0, 6, 0), VerticalContentAlignment = VerticalAlignment.Center, BorderThickness = new Thickness(1), FontFamily = Ui,
            FontSize = 12.5, Template = FieldTemplate };
        t.SetResourceReference(Control.BackgroundProperty, "Brush.Bg");
        t.SetResourceReference(Control.BorderBrushProperty, "Brush.BorderStrong");
        t.SetResourceReference(Control.ForegroundProperty, "Brush.Text");
        t.SetResourceReference(TextBoxBase.CaretBrushProperty, "Brush.Accent");
        t.SetResourceReference(TextBoxBase.SelectionBrushProperty, "Brush.Accent");
        return t;
    }

    public static TextBlock Label(string text, string brush = "Text", double size = 12.5)
    {
        var t = new TextBlock { Text = text, FontSize = size, FontFamily = Ui, VerticalAlignment = VerticalAlignment.Center, TextTrimming = TextTrimming.CharacterEllipsis };
        t.SetResourceReference(TextBlock.ForegroundProperty, "Brush." + brush);
        return t;
    }

    public static UIElement Separator()
    {
        var r = new Border { Height = 1, Margin = new Thickness(4) };
        r.SetResourceReference(Border.BackgroundProperty, "Brush.Border");
        return r;
    }

    // templates in code: the library has no XAML resources of its own, everything resolves in the app's dictionaries
    private static readonly ControlTemplate FlatTemplate = Template("""
        <ControlTemplate TargetType="Button">
            <Border x:Name="B" CornerRadius="5" Background="Transparent" Padding="{TemplateBinding Padding}">
                <ContentPresenter HorizontalAlignment="{TemplateBinding HorizontalContentAlignment}" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
                <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{DynamicResource Brush.SurfaceHover}"/></Trigger>
                <Trigger Property="IsPressed" Value="True"><Setter TargetName="B" Property="Background" Value="{DynamicResource Brush.SurfacePressed}"/></Trigger>
                <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.4"/></Trigger>
            </ControlTemplate.Triggers>
        </ControlTemplate>
        """);

    private static readonly ControlTemplate PrimaryTemplate = Template("""
        <ControlTemplate TargetType="Button">
            <Border x:Name="B" CornerRadius="6" Background="{TemplateBinding Background}" Padding="12,0">
                <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
                <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Opacity" Value="0.9"/></Trigger>
                <Trigger Property="IsPressed" Value="True"><Setter TargetName="B" Property="Opacity" Value="0.78"/></Trigger>
                <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.4"/></Trigger>
            </ControlTemplate.Triggers>
        </ControlTemplate>
        """);

    private static readonly ControlTemplate SecondaryTemplate = Template("""
        <ControlTemplate TargetType="Button">
            <Border x:Name="B" CornerRadius="6" Background="Transparent" BorderThickness="1" BorderBrush="{TemplateBinding BorderBrush}" Padding="12,0">
                <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
                <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{DynamicResource Brush.SurfaceHover}"/></Trigger>
                <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.4"/></Trigger>
            </ControlTemplate.Triggers>
        </ControlTemplate>
        """);

    internal static readonly ControlTemplate FieldTemplate = Template("""
        <ControlTemplate TargetType="TextBox">
            <Border x:Name="B" CornerRadius="5" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}">
                <ScrollViewer x:Name="PART_ContentHost" Margin="{TemplateBinding Padding}" VerticalAlignment="{TemplateBinding VerticalContentAlignment}" HorizontalScrollBarVisibility="Hidden"
                    VerticalScrollBarVisibility="Hidden"/>
            </Border>
            <ControlTemplate.Triggers>
                <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="B" Property="BorderBrush" Value="{DynamicResource Brush.Accent}"/></Trigger>
                <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
            </ControlTemplate.Triggers>
        </ControlTemplate>
        """);

    public static ControlTemplate Template(string xaml)
    {
        const string names = " xmlns=\"http://schemas.microsoft.com/winfx/2006/xaml/presentation\" xmlns:x=\"http://schemas.microsoft.com/winfx/2006/xaml\"";
        var t = Office.Wpf.Controls.Templates.Parse(xaml.Replace("<ControlTemplate TargetType", "<ControlTemplate" + names + " TargetType"));
        t.Seal(); // shared by all views, whatever thread they live on
        return t;
    }

    /// <summary>A font found by the library as a family WPF controls can use: also fonts that are not installed in Windows.</summary>
    public static FontFamily FamilyOf(FontFace f)
    {
        if (!f.IsSubstitute)
        {
            var plain = new FontFamily(f.Family);
            if (plain.FamilyNames.Values.Any(n => string.Equals(n, f.Family, StringComparison.OrdinalIgnoreCase)) && new Typeface(plain, FontStyles.Normal, FontWeights.Normal,
                FontStretches.Normal).TryGetGlyphTypeface(out var g) && g.Win32FamilyNames.Values.Contains(f.Family)) return plain;
        }
        var name = f.Glyphs.Win32FamilyNames.Values.FirstOrDefault() ?? f.Family;
        if (f.Glyphs.FontUri is { IsAbsoluteUri: true, IsFile: true } uri && System.IO.Path.GetDirectoryName(uri.LocalPath) is { } dir && !dir.EndsWith("Fonts", StringComparison.OrdinalIgnoreCase))
            return new FontFamily(new Uri(dir + "/"), "./#" + name);
        return new FontFamily(name);
    }
}

/// <summary>A line icon of the ribbon's set in the current theme.</summary>
internal sealed class IconView : FrameworkElement
{
    private readonly string _name;
    private readonly double _size;

    public IconView(string name, double size = 16)
    {
        (_name, _size) = (name, size);
        Width = Height = size;
        Skin.Follow(this);
        IsHitTestVisible = false;
        HorizontalAlignment = HorizontalAlignment.Center;
        VerticalAlignment = VerticalAlignment.Center;
    }

    /// <summary>Quieter, for things that are not available.</summary>
    public bool Quiet { get; init; }

    protected override void OnRender(DrawingContext dc)
    {
        if (Quiet) dc.PushOpacity(0.5);
        IconArt.Draw(dc, _name, default, _size, Skin.Of(this), VisualTreeHelper.GetDpi(this).PixelsPerDip);
        if (Quiet) dc.Pop();
    }
}
