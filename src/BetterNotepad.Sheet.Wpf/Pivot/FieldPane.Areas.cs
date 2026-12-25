using System.Collections.ObjectModel;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf.Controls;

namespace BetterNotepad.Sheet.Wpf.Pivoting;

/// <summary>The four boxes, dragging fields into, between and out of them, and how rows and chips look.</summary>
internal sealed partial class FieldPane
{
    /// <summary>One box: its name and the fields in it.</summary>
    internal sealed class AreaBox : Grid
    {
        private readonly FieldPane _pane;
        private readonly Border _frame;
        private readonly TextBlock _empty;

        public AreaBox(FieldPane pane, PivotAxis area)
        {
            (_pane, Area) = (pane, area);
            Margin = new Thickness(4, 2, 4, 4);
            RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            RowDefinitions.Add(new RowDefinition());
            var name = pane._l["pivot.area." + area.ToString().ToLowerInvariant()];
            var head = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(3, 0, 0, 3) };
            head.Children.Add(new IconView(area switch { PivotAxis.Page => "filter", PivotAxis.Column => "pivot.columns", PivotAxis.Row => "pivot.rows", _ => "sum" }, 14) { Margin = new Thickness(0, 0, 6, 0) });
            head.Children.Add(Kit.Label(name, size: 12));
            Children.Add(head);
            Plain(List, ChipStyle.Value);
            List.ItemsSource = Chips;
            AutomationProperties.SetName(List, name);
            AutomationProperties.SetHelpText(List, pane._l["pivot.pane.keys"]);
            _empty = Kit.Label(pane._l["pivot.pane.drop"], "TextFaint", 11.5);
            (_empty.IsHitTestVisible, _empty.HorizontalAlignment, _empty.Margin) = (false, HorizontalAlignment.Center, new Thickness(4));
            var inside = new Grid();
            inside.Children.Add(_empty);
            inside.Children.Add(List);
            _frame = new Border { Child = inside, CornerRadius = new CornerRadius(8), BorderThickness = new Thickness(1), Padding = new Thickness(3), SnapsToDevicePixels = true };
            Mark(false);
            SetRow(_frame, 1);
            Children.Add(_frame);
            List.PreviewMouseRightButtonUp += (_, e) =>
            {
                if (RowAt<Chip>(e.OriginalSource) is not { } chip) return;
                e.Handled = true;
                List.SelectedItem = chip;
                if (!pane._readOnly) pane._host.Open(pane.ChipMenu(chip.Part));
            };
        }

        public PivotAxis Area { get; }

        public ObservableCollection<Chip> Chips { get; } = [];

        public ListBox List { get; } = new();

        public void Fill(PivotTable t)
        {
            var now = t.In(Area).Select(p => new Chip(p, t.NameOf(p))).ToList();
            if (now.SequenceEqual(Chips)) return;
            var had = Chips.Select(static c => c.Name).ToHashSet();
            Chips.Clear();
            foreach (var c in now) Chips.Add(c);
            _empty.Visibility = Chips.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
            // what is new here comes in with a small spring
            if (!OfficeMotion.Enabled() || !IsLoaded || now.Find(c => !had.Contains(c.Name)) is not { } fresh) return;
            List.UpdateLayout();
            if (List.ItemContainerGenerator.ContainerFromItem(fresh) is UIElement el) OfficeMotion.Appear(el, -4, 0.92, 200);
        }

        /// <summary>Lit up while something is dragged over it.</summary>
        public void Mark(bool on)
        {
            _frame.SetResourceReference(Border.BorderBrushProperty, on ? "Brush.Accent" : "Brush.Border");
            _frame.SetResourceReference(Border.BackgroundProperty, on ? "Brush.AccentSoft" : "Brush.BgAlt");
        }

        /// <summary>Where a dropped field would stand: the place and the height of the line that shows it, in the coordinates of the pane.</summary>
        public (int Index, Rect Line) PlaceAt(Point p)
        {
            var box = _frame.TransformToAncestor(_pane).TransformBounds(new Rect(_frame.RenderSize));
            double y = box.Top + 5;
            var i = 0;
            for (; i < Chips.Count; i++)
            {
                if (List.ItemContainerGenerator.ContainerFromIndex(i) is not FrameworkElement { ActualHeight: > 0 } el) continue;
                var r = el.TransformToAncestor(_pane).TransformBounds(new Rect(el.RenderSize));
                if (p.Y < r.Top + r.Height / 2)
                {
                    y = r.Top;
                    break;
                }
                y = r.Bottom;
            }
            return (i, new Rect(box.Left + 6, Math.Clamp(y - 1, box.Top + 2, box.Bottom - 4), Math.Max(0, box.Width - 12), 2));
        }

        /// <summary>Held at the upper or lower edge of a full box, the box scrolls.</summary>
        public void ScrollFor(Point p)
        {
            var box = List.TransformToAncestor(_pane).TransformBounds(new Rect(List.RenderSize));
            if (Descendant<ScrollViewer>(List) is not { ScrollableHeight: > 0 } s) return;
            if (p.Y < box.Top + 14) s.LineUp();
            else if (p.Y > box.Bottom - 14) s.LineDown();
        }
    }

    private static T? Descendant<T>(DependencyObject d) where T : DependencyObject
    {
        for (var i = 0; i < VisualTreeHelper.GetChildrenCount(d); i++)
            if (VisualTreeHelper.GetChild(d, i) is var c && (c as T ?? Descendant<T>(c)) is { } found) return found;
        return null;
    }

    // ───────────── dragging ─────────────

    private sealed record Dragged(PivotPart Part, Border Ghost, TextBlock Text, FrameworkElement Cross, Border Line)
    {
        public AreaBox? Over;
        public int Place;
    }

    private (PivotPart Part, string Name, Point At)? _pressed;
    private Dragged? _drag;

    internal bool IsDragging => _drag is not null;

    private void SetUpDragging()
    {
        PreviewMouseLeftButtonDown += (_, e) =>
        {
            _pressed = null;
            if (_readOnly || e.OriginalSource is DependencyObject d && In<Button>(d)) return;
            var part = RowAt<FieldRow>(e.OriginalSource) is { } row ? (new PivotPart(PivotAxis.None, row.Field), row.Name) : RowAt<Chip>(e.OriginalSource) is { } chip ? (chip.Part, chip.Name) : ((PivotPart, string)?)null;
            if (part is { } x) _pressed = (x.Item1, x.Item2, e.GetPosition(this));
        };
        PreviewMouseMove += (_, e) =>
        {
            var p = e.GetPosition(this);
            if (_drag is not null)
            {
                DragTo(p);
                e.Handled = true;
            }
            else if (_pressed is { } from && e.LeftButton == MouseButtonState.Pressed && (p - from.At).Length > 4)
            {
                StartDrag(from.Part, from.Name);
                CaptureMouse(); // the check box under it gives up its click
                DragTo(p);
                e.Handled = true;
            }
        };
        PreviewMouseLeftButtonUp += (_, e) =>
        {
            if (_drag is not null)
            {
                DragTo(e.GetPosition(this));
                EndDrag(true);
                e.Handled = true;
            }
            else if (_pressed is { Part.Area: not PivotAxis.None } click && RowAt<Chip>(e.OriginalSource) is { } chip && chip.Part == click.Part)
            {
                // a plain click on a field in a box opens its menu, as in Excel
                _areas[chip.Part.Area].List.SelectedItem = chip;
                _host.Open(ChipMenu(chip.Part));
                e.Handled = true;
            }
            _pressed = null;
        };
        LostMouseCapture += (_, e) =>
        {
            if (ReferenceEquals(e.OriginalSource, this)) EndDrag(false);
        };
    }

    private static bool In<T>(DependencyObject? d) where T : DependencyObject
    {
        for (; d is Visual; d = VisualTreeHelper.GetParent(d))
            if (d is T) return true;
        return false;
    }

    internal void StartDrag(PivotPart part, string name)
    {
        _pressed = null;
        var text = Kit.Label(name, size: 12);
        text.MaxWidth = 180;
        var cross = new IconView("close", 11) { Margin = new Thickness(7, 1, 0, 0), Visibility = Visibility.Collapsed };
        var row = new StackPanel { Orientation = Orientation.Horizontal, Children = { text, cross } };
        var ghost = new Border { Child = row, CornerRadius = new CornerRadius(6), Padding = new Thickness(9, 4, 9, 5), BorderThickness = new Thickness(1), Opacity = 0.94 };
        ghost.SetResourceReference(Border.BackgroundProperty, "Brush.Surface");
        ghost.SetResourceReference(Border.BorderBrushProperty, "Brush.Accent");
        var line = new Border { Height = 2, CornerRadius = new CornerRadius(1), Visibility = Visibility.Collapsed };
        line.SetResourceReference(Border.BackgroundProperty, "Brush.Accent");
        _over.Children.Add(line);
        _over.Children.Add(ghost);
        _drag = new Dragged(part, ghost, text, cross, line);
        Dim(part, 0.4);
    }

    /// <summary>What is dragged stays where it was, but paler.</summary>
    private void Dim(PivotPart part, double opacity)
    {
        if (part.Area == PivotAxis.None) return;
        var box = _areas[part.Area];
        if (box.Chips.FirstOrDefault(c => c.Part == part) is { } chip && box.List.ItemContainerGenerator.ContainerFromItem(chip) is UIElement el) el.Opacity = opacity;
    }

    internal void DragTo(Point p)
    {
        if (_drag is not { } d) return;
        var over = _areasPart.Parent is null ? null : _areas.Values.FirstOrDefault(a => new Rect(a.RenderSize).Contains(TransformToDescendant(a)?.Transform(p) ?? new Point(-1, -1)));
        if (over is not null && Shown is { } t && !t.Fits(d.Part.Field, over.Area)) over = null;
        if (!ReferenceEquals(over, d.Over))
        {
            d.Over?.Mark(false);
            over?.Mark(true);
            d.Over = over;
        }
        d.Line.Visibility = over is null ? Visibility.Collapsed : Visibility.Visible;
        if (over is not null)
        {
            over.ScrollFor(p);
            (d.Place, var line) = over.PlaceAt(p);
            Canvas.SetLeft(d.Line, line.X);
            Canvas.SetTop(d.Line, line.Y);
            d.Line.Width = line.Width;
        }
        // let go beside the boxes, a field leaves the report
        var leaves = over is null && d.Part.Area != PivotAxis.None;
        d.Cross.Visibility = leaves ? Visibility.Visible : Visibility.Collapsed;
        d.Ghost.SetResourceReference(Border.BorderBrushProperty, leaves ? "Brush.Danger" : over is null ? "Brush.BorderStrong" : "Brush.Accent");
        d.Ghost.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
        Canvas.SetLeft(d.Ghost, Math.Clamp(p.X + 10, 2, Math.Max(2, ActualWidth - d.Ghost.DesiredSize.Width - 2)));
        Canvas.SetTop(d.Ghost, Math.Clamp(p.Y + 8, 2, Math.Max(2, ActualHeight - d.Ghost.DesiredSize.Height - 2)));
        Cursor = over is null && !leaves ? Cursors.No : Cursors.Arrow;
    }

    internal void EndDrag(bool drop)
    {
        if (_drag is not { } d) return;
        _drag = null;
        _over.Children.Clear();
        d.Over?.Mark(false);
        ClearValue(CursorProperty);
        if (IsMouseCaptured) ReleaseMouseCapture();
        Dim(d.Part, 1);
        if (!drop) return;
        if (d.Over is { } box) Move(d.Part, box.Area, d.Place);
        else if (d.Part.Area != PivotAxis.None) Change(t => t.Drop(d.Part));
    }

    // ───────────── looks ─────────────

    private static readonly Lazy<Style> FieldStyle = new(static () => Items("""
        <ControlTemplate TargetType="ListBoxItem">
            <Border x:Name="B" CornerRadius="5" Padding="8,0,4,0" Margin="8,0" MinHeight="26" Background="Transparent" BorderThickness="1" BorderBrush="Transparent">
                <Grid>
                    <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                    <CheckBox x:Name="K" IsChecked="{Binding IsChecked}" Focusable="False" AutomationProperties.Name="{Binding Spoken}" ToolTip="{Binding Name}" ToolTipService.InitialShowDelay="900">
                        <TextBlock x:Name="T" Text="{Binding Name}" TextTrimming="CharacterEllipsis"/>
                    </CheckBox>
                    <Button x:Name="F" Grid.Column="1" Width="22" Height="22" Focusable="False" Opacity="0">
                        <Button.Template><ControlTemplate TargetType="Button">
                            <Border x:Name="P" CornerRadius="4" Background="Transparent"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
                            <ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="P" Property="Background" Value="{DynamicResource Brush.SurfacePressed}"/></Trigger></ControlTemplate.Triggers>
                        </ControlTemplate></Button.Template>
                        <Path x:Name="A" Data="M0,0 L4,4 L8,0" Stroke="{DynamicResource Brush.TextDim}" StrokeThickness="1.4" StrokeStartLineCap="Round" StrokeEndLineCap="Round"/>
                    </Button>
                </Grid>
            </Border>
            <ControlTemplate.Triggers>
                <DataTrigger Binding="{Binding IsChecked}" Value="True"><Setter TargetName="T" Property="FontWeight" Value="SemiBold"/></DataTrigger>
                <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{DynamicResource Brush.SurfaceHover}"/><Setter TargetName="F" Property="Opacity" Value="1"/></Trigger>
                <Trigger Property="IsKeyboardFocusWithin" Value="True"><Setter TargetName="B" Property="BorderBrush" Value="{DynamicResource Brush.Accent}"/><Setter TargetName="F" Property="Opacity" Value="1"/></Trigger>
                <DataTrigger Binding="{Binding IsFiltered}" Value="True">
                    <Setter TargetName="F" Property="Opacity" Value="1"/>
                    <Setter TargetName="A" Property="Data" Value="M0,0 H9 L5.6,4 V8.5 L3.4,7.3 V4 Z"/>
                    <Setter TargetName="A" Property="Fill" Value="{DynamicResource Brush.AccentText}"/>
                    <Setter TargetName="A" Property="Stroke" Value="{DynamicResource Brush.AccentText}"/>
                    <Setter TargetName="A" Property="StrokeThickness" Value="1"/>
                </DataTrigger>
                <DataTrigger Binding="{Binding CanFilter}" Value="False"><Setter TargetName="F" Property="Visibility" Value="Collapsed"/></DataTrigger>
            </ControlTemplate.Triggers>
        </ControlTemplate>
        """, "Spoken", checks: true));

    private static readonly Lazy<Style> ChipStyle = new(static () => Items("""
        <ControlTemplate TargetType="ListBoxItem">
            <Border x:Name="B" CornerRadius="5" Padding="8,3,7,4" Margin="1" Background="{DynamicResource Brush.Surface}" BorderThickness="1" BorderBrush="{DynamicResource Brush.Border}">
                <DockPanel>
                    <Path DockPanel.Dock="Right" Margin="6,1,0,0" VerticalAlignment="Center" Data="M0,0 L3.5,3.5 L7,0" Stroke="{DynamicResource Brush.TextDim}" StrokeThickness="1.3" StrokeStartLineCap="Round" StrokeEndLineCap="Round"/>
                    <TextBlock Text="{Binding Name}" FontSize="12" TextTrimming="CharacterEllipsis" ToolTip="{Binding Name}" ToolTipService.InitialShowDelay="900"/>
                </DockPanel>
            </Border>
            <ControlTemplate.Triggers>
                <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{DynamicResource Brush.SurfaceHover}"/><Setter TargetName="B" Property="BorderBrush" Value="{DynamicResource Brush.BorderStrong}"/></Trigger>
                <Trigger Property="IsKeyboardFocusWithin" Value="True"><Setter TargetName="B" Property="BorderBrush" Value="{DynamicResource Brush.Accent}"/></Trigger>
            </ControlTemplate.Triggers>
        </ControlTemplate>
        """, "Name", checks: false));

    private static Style Items(string template, string name, bool checks)
    {
        var s = new Style(typeof(ListBoxItem));
        s.Setters.Add(new Setter(FocusVisualStyleProperty, null));
        s.Setters.Add(new Setter(AutomationProperties.NameProperty, new System.Windows.Data.Binding(name)));
        s.Setters.Add(new Setter(Control.TemplateProperty, Kit.Template(template)));
        if (checks) s.Resources.Add(typeof(CheckBox), FilterPopup.CheckStyle());
        s.Seal();
        return s;
    }
}
