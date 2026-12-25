using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Word.Editing;

namespace BetterNotepad.Word.Wpf.View.Parts;

/// <summary>The pane beside the pages: headings to jump to, or the places a search found with the words around them.</summary>
internal sealed class NavigationPane : Border
{
    /// <summary>A row of the list; <see cref="Match"/> = the part of the text that was found.</summary>
    internal sealed record Row(string Text, int Level, DocRange Target, string? Number = null, (int Start, int Length)? Match = null, string? Page = null);

    private readonly ListBox _list = new() { BorderThickness = new Thickness(0), Background = null, Padding = new Thickness(6, 2, 4, 8), FocusVisualStyle = null };
    private readonly WordViewLabels _labels;
    private readonly TextBlock _title, _empty;
    private bool _setting;

    public NavigationPane(WordViewLabels labels, Action close)
    {
        _labels = labels;
        Width = 248;
        BorderThickness = new Thickness(0, 0, 1, 0);
        SetResourceReference(BackgroundProperty, "Brush.Bg");
        SetResourceReference(BorderBrushProperty, "Brush.Border");
        TextOptions.SetTextFormattingMode(this, TextFormattingMode.Display);
        var head = new DockPanel { Margin = new Thickness(14, 9, 8, 6) };
        var x = Look.Tool("close", labels["close"], close, 26);
        DockPanel.SetDock(x, Dock.Right);
        head.Children.Add(x);
        head.Children.Add(_title = Look.Text(labels["navigation"], 12.5, semi: true));
        _empty = Look.Text(labels["navigation.empty"], Txt.Label, "Brush.TextFaint");
        _empty.TextWrapping = TextWrapping.Wrap;
        _empty.VerticalAlignment = VerticalAlignment.Top;
        _empty.Margin = new Thickness(14, 6, 14, 0);
        VirtualizingPanel.SetIsVirtualizing(_list, true);
        VirtualizingPanel.SetVirtualizationMode(_list, VirtualizationMode.Recycling);
        ScrollViewer.SetHorizontalScrollBarVisibility(_list, ScrollBarVisibility.Disabled);
        _list.ItemContainerStyle = ItemStyle();
        _list.ItemTemplate = new DataTemplate { VisualTree = new FrameworkElementFactory(typeof(RowText)) };
        _list.SelectionChanged += (_, _) =>
        {
            if (!_setting && _list.SelectedItem is Row r) Chosen?.Invoke(r);
        };
        // the chosen row answers a second click too
        _list.PreviewMouseLeftButtonUp += (_, e) =>
        {
            if (ItemsControl.ContainerFromElement(_list, (DependencyObject)e.OriginalSource) is ListBoxItem { DataContext: Row r }) Chosen?.Invoke(r);
        };
        var all = new DockPanel();
        DockPanel.SetDock(head, Dock.Top);
        all.Children.Add(head);
        var body = new Grid();
        body.Children.Add(_empty);
        body.Children.Add(_list);
        all.Children.Add(body);
        Child = all;
    }

    public event Action<Row>? Chosen;

    public void Show(string title, string empty, IReadOnlyList<Row> rows, int current)
    {
        _setting = true;
        _title.Text = title;
        _empty.Text = empty;
        _empty.Visibility = rows.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
        if (_list.ItemsSource is not IReadOnlyList<Row> had || !had.SequenceEqual(rows)) _list.ItemsSource = rows;
        if (_list.SelectedIndex != current)
        {
            _list.SelectedIndex = current;
            if (current >= 0) _list.ScrollIntoView(rows[current]);
        }
        _setting = false;
    }

    private static Style ItemStyle()
    {
        var t = Templates.Parse("""
            <ControlTemplate xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" TargetType="ListBoxItem">
              <Grid Background="Transparent">
                <Border x:Name="Bg" CornerRadius="7" Background="Transparent"/>
                <Border x:Name="Bar" Width="2.5" CornerRadius="1.25" HorizontalAlignment="Left" Margin="0,7" Background="{DynamicResource Brush.Accent}" Opacity="0"/>
                <ContentPresenter Margin="8,5,8,5"/>
              </Grid>
              <ControlTemplate.Triggers>
                <Trigger Property="IsSelected" Value="True"><Setter TargetName="Bg" Property="Background" Value="{DynamicResource Brush.AccentSoft}"/><Setter TargetName="Bar" Property="Opacity" Value="1"/></Trigger>
                <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bg" Property="Background" Value="{DynamicResource Brush.PanelHover}"/></Trigger>
              </ControlTemplate.Triggers>
            </ControlTemplate>
            """);
        return new Style(typeof(ListBoxItem)) { Setters = { new Setter(Control.TemplateProperty, t), new Setter(FocusVisualStyleProperty, null), new Setter(CursorProperty, Cursors.Hand) } };
    }

    /// <summary>The text of a row: headings indented by level, found words in the accent color.</summary>
    private sealed class RowText : TextBlock
    {
        public RowText()
        {
            FontFamily = Txt.Ui;
            FontSize = Txt.Label;
            TextTrimming = TextTrimming.CharacterEllipsis;
            SetResourceReference(ForegroundProperty, "Brush.Text");
            DataContextChanged += (_, _) => Fill();
        }

        private void Fill()
        {
            Inlines.Clear();
            if (DataContext is not Row r) return;
            Margin = new Thickness(r.Level * 13, 0, 0, 0);
            TextWrapping = r.Match is null ? TextWrapping.NoWrap : TextWrapping.Wrap;
            if (r.Number is { Length: > 0 } n)
            {
                var number = new System.Windows.Documents.Run(n + "  ");
                number.SetResourceReference(System.Windows.Documents.TextElement.ForegroundProperty, "Brush.TextDim");
                Inlines.Add(number);
            }
            if (r.Match is not { } m)
            {
                Inlines.Add(r.Text);
                return;
            }
            Inlines.Add(r.Text[..m.Start]);
            var found = new System.Windows.Documents.Run(r.Text.Substring(m.Start, m.Length)) { FontWeight = FontWeights.SemiBold };
            found.SetResourceReference(System.Windows.Documents.TextElement.ForegroundProperty, "Brush.AccentText");
            Inlines.Add(found);
            Inlines.Add(r.Text[(m.Start + m.Length)..]);
        }
    }
}
