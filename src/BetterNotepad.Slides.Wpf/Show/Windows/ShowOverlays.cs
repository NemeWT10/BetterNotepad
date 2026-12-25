using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Icons;
using BetterNotepad.Office.Wpf.Viewing;

namespace BetterNotepad.Slides.Wpf.Show.Windows;

/// <summary>A short word over the slide: the number that is typed, "Paused", the volume. Goes by itself.</summary>
internal sealed class ShowNote : Border
{
    private readonly TextBlock _text = new() { FontFamily = Txt.Ui, FontSize = 17, Foreground = Brushes.White };
    private readonly System.Windows.Threading.DispatcherTimer _gone;

    public ShowNote()
    {
        Background = new SolidColorBrush(Color.FromArgb(0xC8, 0x12, 0x14, 0x1B));
        CornerRadius = new CornerRadius(18);
        Padding = new Thickness(18, 7, 18, 9);
        HorizontalAlignment = HorizontalAlignment.Center;
        VerticalAlignment = VerticalAlignment.Bottom;
        Margin = new Thickness(0, 0, 0, 42);
        IsHitTestVisible = false;
        Visibility = Visibility.Collapsed;
        Child = _text;
        _gone = new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromSeconds(1.8) };
        _gone.Tick += (_, _) => Clear();
        Unloaded += (_, _) => _gone.Stop();
    }

    public string Text => Visibility == Visibility.Visible ? _text.Text : "";

    /// <param name="stays">Until <see cref="Clear"/>.</param>
    public void Say(string text, bool stays = false)
    {
        _text.Text = text;
        _gone.Stop();
        if (!stays) _gone.Start();
        if (Visibility == Visibility.Visible) return;
        Visibility = Visibility.Visible;
        ViewMotion.Appear(this);
    }

    public void Clear()
    {
        _gone.Stop();
        Visibility = Visibility.Collapsed;
    }
}

/// <summary>A row of a menu of the show; without a text it is a line.</summary>
internal sealed record MenuEntry(string? Icon, string? Text, string? Keys, Action? Run)
{
    public bool IsOn { get; init; }
    public bool IsEnabled { get; init; } = true;

    public static readonly MenuEntry Line = new(null, null, null, null);
}

/// <summary>The menu of the right button and of "More": it lies in the window itself, so it is there on every screen and closes with it.</summary>
internal static class ShowMenu
{
    /// <param name="head">Something above the rows: the colors of the pen.</param>
    public static FrameworkElement Make(IReadOnlyList<MenuEntry> entries, Action close, UIElement? head = null)
    {
        var rows = new StackPanel { MinWidth = 236 };
        if (head is not null) rows.Children.Add(head);
        foreach (var e in entries)
        {
            if (e.Text is null)
            {
                rows.Children.Add(Look.Line(false));
                continue;
            }
            var line = new DockPanel();
            line.Children.Add(new IconView { Icon = e.Icon ?? "", Width = 18, Height = 18, Margin = new Thickness(0, 0, 10, 0) });
            if (e.Keys is not null)
            {
                var keys = Look.Text(e.Keys, Txt.Small, "Brush.TextFaint");
                keys.Margin = new Thickness(22, 0, 2, 0);
                DockPanel.SetDock(keys, Dock.Right);
                line.Children.Add(keys);
            }
            line.Children.Add(Look.Text(e.Text, 12.5));
            var row = Look.Row(line, () =>
            {
                close();
                e.Run?.Invoke();
            });
            row.Tag = e.IsOn ? "on" : null;
            row.IsEnabled = e.IsEnabled;
            if (!e.IsEnabled) row.Opacity = 0.4;
            System.Windows.Automation.AutomationProperties.SetName(row, e.Text);
            rows.Children.Add(row);
        }
        return Look.Panel(rows, 6);
    }
}

/// <summary>What F1 shows: every key of the show.</summary>
internal static class KeyList
{
    public static FrameworkElement Make(ShowLabels labels, bool twoScreens)
    {
        string space = labels["key.space"], number = labels["key.number"], wheel = labels["key.wheel"];
        (string Keys, string Text)[] all =
        [
            ($"N, →, ↓, PgDn, {space}, Enter", "keys.next"), ("P, ←, ↑, PgUp, Backspace", "keys.previous"), (number, "keys.goto"), ("Home / End", "keys.ends"), ("G, −", "keys.grid"), ($"+ / −, {wheel}", "keys.zoom"), ("H", "keys.hidden"), ("B / W", "keys.black"),
            ("S", "keys.pause"), ("Ctrl+P / Ctrl+I / Ctrl+E", "keys.pen"), ("Ctrl+L", "keys.laser"), ("Ctrl+A", "keys.arrow"), ("E", "keys.erase"), ("Ctrl+M", "keys.ink"), ("Alt+P, Alt+↑ / ↓, Alt+U", "keys.media"), ("Tab, Enter", "keys.links"), ("X", "keys.swap"), ("Esc", "keys.end"),
        ];
        var grid = new Grid { Margin = new Thickness(12, 4, 12, 8) };
        grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        var row = 0;
        foreach (var (keys, text) in all)
        {
            if (text == "keys.swap" && !twoScreens) continue;
            grid.RowDefinitions.Add(new RowDefinition { Height = new GridLength(27) });
            Add(Look.Text(keys, 12.5, semi: true), 0);
            Add(Look.Text(labels[text], 12.5, "Brush.TextDim"), 1);
            row++;

            void Add(TextBlock t, int column)
            {
                t.Margin = new Thickness(0, 0, 26, 0);
                Grid.SetRow(t, row);
                Grid.SetColumn(t, column);
                grid.Children.Add(t);
            }
        }
        var title = Look.Text(labels["keys.title"], 16, semi: true);
        title.Margin = new Thickness(12, 8, 12, 8);
        var foot = Look.Text(labels["keys.close"], Txt.Small, "Brush.TextFaint");
        foot.Margin = new Thickness(12, 2, 12, 8);
        return Look.Panel(new StackPanel { Children = { title, grid, foot } }, 8);
    }
}

/// <summary>
/// What lies over a window of the show: a menu, the keys, all slides. One thing at a time; a click beside it or Esc closes it. The
/// menus of the two windows are the same, so they are made here as well.
/// </summary>
internal sealed class ShowOverlay : Grid
{
    /// <summary>Colors for the pen that are seen on most slides.</summary>
    private static readonly Color[] Inks = [Color.FromRgb(0xE8, 0x1C, 0x2E), Color.FromRgb(0xFF, 0x8C, 0x1A), Color.FromRgb(0xFF, 0xE1, 0x35), Color.FromRgb(0x2F, 0xB3, 0x4A), Color.FromRgb(0x1E, 0x7B, 0xE6), Color.FromRgb(0x8E, 0x44, 0xC8), Color.FromRgb(0x18, 0x1A, 0x20), Colors.White];

    private readonly SlideShow _show;

    public ShowOverlay(SlideShow show)
    {
        _show = show;
        Visibility = Visibility.Collapsed;
        Background = Brushes.Transparent;
        MouseDown += (_, e) =>
        {
            e.Handled = true;
            Close();
        };
        MouseWheel += static (_, e) => e.Handled = true;
    }

    public bool IsOpen => Visibility == Visibility.Visible;

    public SlideGrid? Slides { get; private set; }

    public event Action? Closed;

    private Size Room => Parent is FrameworkElement { ActualWidth: > 0 } p ? new Size(p.ActualWidth, p.ActualHeight) : new Size(ActualWidth, ActualHeight);

    private void Open(FrameworkElement what, Brush? ground)
    {
        Empty();
        Background = ground ?? Brushes.Transparent;
        Children.Add(what);
        Visibility = Visibility.Visible;
        ViewMotion.Appear(what);
    }

    public void Close()
    {
        if (!IsOpen) return;
        Visibility = Visibility.Collapsed;
        Empty();
        Closed?.Invoke();
    }

    private void Empty()
    {
        Children.Clear();
        Slides?.Release();
        Slides = null;
    }

    public void OpenMenu(Point at, IReadOnlyList<MenuEntry> entries, UIElement? head = null)
    {
        var menu = ShowMenu.Make(entries, Close, head);
        menu.HorizontalAlignment = HorizontalAlignment.Left;
        menu.VerticalAlignment = VerticalAlignment.Top;
        menu.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
        Size size = menu.DesiredSize, room = Room;
        // beside the pointer where there is room, never over the edge
        double x = Math.Clamp(at.X + size.Width > room.Width - 8 ? at.X - size.Width : at.X, 8, Math.Max(8, room.Width - size.Width - 8)), y = Math.Clamp(at.Y + size.Height > room.Height - 8 ? at.Y - size.Height : at.Y, 8, Math.Max(8, room.Height - size.Height - 8));
        menu.Margin = new Thickness(x, y, 0, 0);
        Open(menu, null);
    }

    public void OpenKeys()
    {
        var list = KeyList.Make(_show.Labels, _show.HasTwoWindows);
        list.HorizontalAlignment = HorizontalAlignment.Center;
        list.VerticalAlignment = VerticalAlignment.Center;
        Open(list, new SolidColorBrush(Color.FromArgb(0x60, 0, 0, 0)));
    }

    /// <summary>All slides, over the whole window.</summary>
    public void OpenSlides()
    {
        if (_show.Session is not { } s) return;
        var slides = new SlideGrid(s.Presentation, _show.Renderer, _show.Labels, s.Run.Index, Math.Clamp(Room.Width / 5.6, 150, 320)) { Margin = new Thickness(26, 54, 26, 12) };
        slides.Chosen += i =>
        {
            Close();
            s.GoTo(i);
        };
        var back = new ShowButton("show.last", _show.Labels["back"], "Esc", Close, size: 32) { Margin = new Thickness(0, 0, 12, 0) };
        var head = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(26, 12, 26, 0), VerticalAlignment = VerticalAlignment.Top, Children = { back, Look.Text(_show.Labels["grid"], 17, semi: true) } };
        var all = new Grid { Children = { slides, head } };
        all.MouseDown += static (_, e) => e.Handled = true;
        all.SetResourceReference(BackgroundProperty, "Brush.Bg");
        Open(all, null);
        Slides = slides;
    }

    /// <summary>Keys while something is open. False = the show may have it.</summary>
    public bool Press(Key key)
    {
        if (!IsOpen) return false;
        if (key == Key.Escape || (Slides is not null && key is Key.G or Key.OemMinus or Key.Subtract) || (Slides is null && key == Key.F1))
        {
            Close();
            return true;
        }
        if (Slides is { } grid)
        {
            grid.Press(key);
            return true;
        }
        Close();
        return false;
    }

    // ───────────── the menus ─────────────

    public void OpenTools(Point at)
    {
        if (_show.Session is not { } s) return;
        var l = _show.Labels;
        List<MenuEntry> list =
        [
            Tool("select", "arrow", "Ctrl+A", ShowTool.Arrow), Tool("show.laser", "laser", "Ctrl+L", ShowTool.Laser), Tool("show.pen", "pen", "Ctrl+P", ShowTool.Pen), Tool("show.marker", "marker", "Ctrl+I", ShowTool.Highlighter), Tool("eraser", "eraser", "Ctrl+E", ShowTool.Eraser),
            MenuEntry.Line,
            new("slide.delete", l["erase"], "E", s.EraseInk) { IsEnabled = s.Ink.On(s.Run.Slide.Part).Count > 0 }, new("show.ink", l[s.Ink.IsShown ? "ink.hide" : "ink.show"], "Ctrl+M", s.Ink.Toggle) { IsEnabled = s.Ink.Any },
        ];
        OpenMenu(at, list, Spots());

        MenuEntry Tool(string icon, string text, string keys, ShowTool tool) => new(icon, l[text], keys, () => s.Tool = tool) { IsOn = s.Tool == tool };

        UIElement Spots()
        {
            var spots = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(4, 2, 4, 4) };
            var now = s.Tool == ShowTool.Highlighter ? s.MarkerColor : s.PenColor;
            // the color the file brought along comes first when it is not one of these
            Color[] all = Inks.Contains(now) ? Inks : [now, .. Inks];
            for (var i = 0; i < all.Length; i++)
            {
                var color = all[i];
                spots.Children.Add(new ColorSpot(color, l.Format("color", i + 1), color == now, () =>
                {
                    Close();
                    // a color is chosen in order to draw with it
                    if (s.Tool == ShowTool.Highlighter) s.MarkerColor = color;
                    else s.PenColor = color;
                    s.Tool = s.Tool == ShowTool.Highlighter ? ShowTool.Highlighter : ShowTool.Pen;
                }) { Margin = new Thickness(1) });
            }
            return spots;
        }
    }

    public void OpenMain(Point at)
    {
        if (_show.Session is not { } s) return;
        var l = _show.Labels;
        List<MenuEntry> list =
        [
            new("show.next", l["next"], "N", () => s.Forward()), new("show.previous", l["previous"], "P", s.Backward), new("show.last", l["lastviewed"], null, () => s.GoTo(s.Run.LastViewed ?? s.Run.Index)) { IsEnabled = s.Run.LastViewed is not null },
            MenuEntry.Line,
            new("view.sorter", l["grid"], "G", OpenSlides) { IsEnabled = s.Presentation.Slides.Length > 1 }, new("zoom", l[s.Zoom.Scale > 1 ? "zoom.off" : "zoom"], "+", _show.ToggleZoom), new("show.pen", l["tools"], null, () => OpenTools(at)),
            MenuEntry.Line,
            new("option.black", l["black"], "B", () => s.Draw(ShowCurtain.Black)) { IsOn = s.Curtain == ShowCurtain.Black }, new("show.white", l["white"], "W", () => s.Draw(ShowCurtain.White)) { IsOn = s.Curtain == ShowCurtain.White },
            new(s.IsPaused ? "show.go" : "show.pause", l[s.IsPaused ? "go" : "pause"], "S", s.TogglePause),
        ];
        if (_show.CanHavePresenter)
        {
            list.Add(MenuEntry.Line);
            list.Add(new("show.presenter", l[_show.HasPresenter ? "presenter.close" : "presenter.open"], null, _show.TogglePresenter));
            if (_show.HasTwoWindows) list.Add(new("show.swap", l["swap"], "X", _show.Swap));
            // with two screens swapping says it all
            if (_show.Screens is { Count: > 2 } screens)
                foreach (var screen in screens) list.Add(new("screen", l.Format("audience.on", screen.Name), null, () => _show.ShowOn(screen)) { IsOn = screen.Id == _show.Plan?.Audience.Id });
        }
        list.Add(MenuEntry.Line);
        list.Add(new("show.keys", l["help"], "F1", OpenKeys));
        list.Add(new("close", l["close"], "Esc", _show.End));
        OpenMenu(at, list);
    }
}
