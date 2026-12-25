using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Effects;
using System.Windows.Threading;

namespace BetterNotepad.Office.Wpf.Controls;

/// <summary>An element that owns popups: they become its logical children, so theme resources and inherited values reach them.</summary>
internal interface IPopupOwner
{
    void Adopt(Popup popup);

    void Release(Popup popup);
}

/// <summary>
/// The open popups of one owner: a menu, the submenu next to it, and so on. Closes them on a click elsewhere, Esc, moving or leaving the window.
/// Listens to the window only while something is open, and gives the keyboard back to where it was.
/// </summary>
public sealed class PopupStack(FrameworkElement owner)
{
    /// <summary>Room around a panel for its shadow.</summary>
    internal static readonly Thickness ShadowRoom = new(14, 8, 14, 22);

    private const int WmNcLeftDown = 0x00A1, WmNcRightDown = 0x00A4;
    private readonly List<Level> _levels = [];
    private Window? _window;
    private HwndSource? _source;
    private IInputElement? _before;
    private (FrameworkElement Anchor, int Time)? _lastClosed;

    private sealed record Level(Popup Popup, FrameworkElement Anchor, FrameworkElement Content, Action? Closed);

    public bool IsOpen => _levels.Count > 0;

    public int Depth => _levels.Count;

    /// <summary>Everything closed (after the focus went back).</summary>
    public event Action? AllClosed;

    /// <summary>The content of the popup at a level (for tests and pictures).</summary>
    internal FrameworkElement ContentAt(int level) => _levels[level].Content;

    internal FrameworkElement FrameAt(int level) => (FrameworkElement)_levels[level].Popup.Child;

    internal FrameworkElement AnchorAt(int level) => _levels[level].Anchor;

    /// <summary>Whether this very click just closed the anchor's popup: then it must not open it again.</summary>
    internal bool JustClosed(PressElement anchor) => _lastClosed is { } c && ReferenceEquals(c.Anchor, anchor) && c.Time == anchor.PressedAt;

    /// <summary>Opens a panel at an anchor.</summary>
    /// <param name="area">Part of the anchor to open at; null = all of it.</param>
    /// <param name="level">0 = replaces everything open, n = beside the popup at n - 1.</param>
    /// <param name="beside">To the right of the anchor (submenu) instead of below.</param>
    /// <param name="focus">Gives the popup the keyboard. False while the user types in a field the list belongs to.</param>
    /// <param name="padding">Room inside the frame.</param>
    public void Open(FrameworkElement content, FrameworkElement anchor, Rect? area = null, int level = 0, bool beside = false, bool focus = true, Action? closed = null, double padding = 5)
    {
        CloseFrom(level, giveFocusBack: false);
        if (_levels.Count == 0) _before ??= Keyboard.FocusedElement;
        var popup = new Popup
        {
            AllowsTransparency = true,
            StaysOpen = true,
            Focusable = false,
            PopupAnimation = PopupAnimation.None,
            PlacementTarget = anchor,
            PlacementRectangle = area ?? Rect.Empty,
            Placement = PlacementMode.Custom,
            CustomPopupPlacementCallback = (size, target, _) => Place(size, target, VisualTreeHelper.GetDpi(anchor).PixelsPerDip, beside),
        };
        var frame = Frame(content, padding);
        popup.Child = frame;
        if (owner is IPopupOwner o) o.Adopt(popup);
        else
        {
            Skin.Follow(frame);
            frame.UseLayoutRounding = true;
            TextOptions.SetTextFormattingMode(frame, TextOptions.GetTextFormattingMode(owner));
        }
        frame.PreviewKeyDown += OnFrameKeyDown;
        _levels.Add(new Level(popup, anchor, content, closed));
        if (anchor is PressElement p) p.IsOpen = true;
        if (_levels.Count == 1) Listen();
        popup.IsOpen = true;
        OfficeMotion.Appear(((Grid)frame).Children[0], beside ? 0 : -6);
        OfficeMotion.Appear(((Grid)frame).Children[1], beside ? 0 : -6);
        if (focus) FocusFirst(content);
    }

    /// <summary>The panel every popup uses: the app's floating panel with a soft shadow. The shadow has its own element, so hovering a row does not blur it anew.</summary>
    internal static FrameworkElement Frame(FrameworkElement content, double padding = 5)
    {
        var shade = new Border { CornerRadius = new CornerRadius(12), Effect = new DropShadowEffect { BlurRadius = 22, ShadowDepth = 6, Direction = 270, Opacity = 0.4 } };
        shade.SetResourceReference(Border.BackgroundProperty, "Brush.Panel");
        // an effect cannot hold a resource reference of its own when it is made in code
        shade.Loaded += static (s, _) =>
        {
            var b = (Border)s;
            if (b.Effect is not DropShadowEffect { IsFrozen: false } e) return;
            var skin = Skin.Of(b);
            (e.Color, e.Opacity) = (skin.Shadow, skin.ShadowOpacity);
        };
        var body = new Border { CornerRadius = new CornerRadius(12), BorderThickness = new Thickness(1), Padding = new Thickness(padding), Child = content };
        body.SetResourceReference(Border.BackgroundProperty, "Brush.Panel");
        body.SetResourceReference(Border.BorderBrushProperty, "Brush.PanelBorder");
        var grid = new Grid { Margin = ShadowRoom };
        grid.Children.Add(shade);
        grid.Children.Add(body);
        return grid;
    }

    /// <summary>The level of the popup an element is in, -1 = it is not in one.</summary>
    public int LevelOf(DependencyObject element)
    {
        for (var d = element; d is not null; d = d is Visual ? VisualTreeHelper.GetParent(d) : LogicalTreeHelper.GetParent(d))
            for (var i = 0; i < _levels.Count; i++)
                if (ReferenceEquals(d, _levels[i].Popup.Child)) return i;
        return -1;
    }

    public void CloseAll() => CloseFrom(0);

    public void CloseFrom(int level, bool giveFocusBack = true)
    {
        if (level >= _levels.Count) return;
        var hadFocus = _levels.Any(static l => l.Popup.Child is { IsKeyboardFocusWithin: true });
        while (_levels.Count > level)
        {
            var l = _levels[^1];
            _levels.RemoveAt(_levels.Count - 1);
            if (l.Anchor is PressElement p) p.IsOpen = false;
            l.Popup.Child.PreviewKeyDown -= OnFrameKeyDown;
            l.Popup.IsOpen = false;
            l.Popup.Child = null;
            l.Popup.PlacementTarget = null;
            if (owner is IPopupOwner o) o.Release(l.Popup);
            l.Closed?.Invoke();
            if (hadFocus && giveFocusBack && _levels.Count > 0) l.Anchor.Focus();
        }
        if (_levels.Count > 0) return;
        Unlisten();
        var before = _before;
        if (!giveFocusBack) return; // something else opens right now and keeps _before
        _before = null;
        if (hadFocus && before is UIElement { IsVisible: true } el) Keyboard.Focus(el);
        AllClosed?.Invoke();
    }

    private static CustomPopupPlacement[] Place(Size popup, Size target, double dpi, bool beside)
    {
        double left = ShadowRoom.Left * dpi, top = ShadowRoom.Top * dpi, right = ShadowRoom.Right * dpi, bottom = ShadowRoom.Bottom * dpi, gap = 4 * dpi;
        return beside
            ? [new(new Point(target.Width - left - 2 * dpi, -top - 5 * dpi), PopupPrimaryAxis.Vertical), new(new Point(-popup.Width + right + 2 * dpi, -top - 5 * dpi), PopupPrimaryAxis.Vertical)]
            : [new(new Point(-left, target.Height + gap - top), PopupPrimaryAxis.Horizontal), new(new Point(target.Width - popup.Width + right, target.Height + gap - top), PopupPrimaryAxis.Horizontal), new(new Point(-left, -popup.Height + bottom - gap), PopupPrimaryAxis.Horizontal)];
    }

    /// <summary>The marked choice if there is one, otherwise the first.</summary>
    internal static void FocusFirst(FrameworkElement content)
    {
        content.UpdateLayout();
        if (content is IFocusTarget t)
        {
            t.TakeFocus();
            return;
        }
        content.MoveFocus(new TraversalRequest(FocusNavigationDirection.First));
    }

    private void Listen()
    {
        _window = Window.GetWindow(owner);
        if (_window is null) return;
        _window.PreviewMouseDown += OnWindowMouseDown;
        _window.PreviewKeyDown += OnWindowKeyDown;
        _window.Deactivated += OnWindowGone;
        _window.LocationChanged += OnWindowGone;
        _window.SizeChanged += OnWindowGone;
        _source = PresentationSource.FromVisual(_window) as HwndSource;
        _source?.AddHook(OnMessage);
        owner.Unloaded += OnWindowGone;
    }

    private void Unlisten()
    {
        owner.Unloaded -= OnWindowGone;
        if (_window is null) return;
        _window.PreviewMouseDown -= OnWindowMouseDown;
        _window.PreviewKeyDown -= OnWindowKeyDown;
        _window.Deactivated -= OnWindowGone;
        _window.LocationChanged -= OnWindowGone;
        _window.SizeChanged -= OnWindowGone;
        _source?.RemoveHook(OnMessage);
        _source = null;
        _window = null;
    }

    private void OnWindowMouseDown(object sender, MouseButtonEventArgs e)
    {
        // clicks inside the popups come here too, through the logical tree
        if (e.OriginalSource is DependencyObject inside && LevelOf(inside) >= 0) return;
        if (e.OriginalSource is DependencyObject d && _levels.Count > 0)
        {
            var anchor = _levels[0].Anchor;
            if (IsWithin(d, anchor)) _lastClosed = (anchor, e.Timestamp);
            // the field a list belongs to keeps it open
            if (anchor is IKeepsPopup && IsWithin(d, anchor)) return;
        }
        CloseAll();
    }

    private static bool IsWithin(DependencyObject? d, DependencyObject ancestor)
    {
        for (; d is not null; d = d is Visual ? VisualTreeHelper.GetParent(d) : LogicalTreeHelper.GetParent(d))
            if (ReferenceEquals(d, ancestor)) return true;
        return false;
    }

    private void OnWindowKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key != Key.Escape || _levels.Count == 0) return;
        if (_levels[^1].Anchor is { IsKeyboardFocusWithin: true } and IKeepsPopup) return; // the field gives up what was typed and closes its list itself
        e.Handled = true;
        CloseFrom(_levels.Count - 1);
    }

    private void OnFrameKeyDown(object sender, KeyEventArgs e)
    {
        // an open drop-down list in a form is closed first, by itself
        if (e.OriginalSource is ComboBoxItem or ComboBox { IsDropDownOpen: true }) return;
        if (e.Key == Key.Escape)
        {
            e.Handled = true;
            CloseFrom(_levels.FindIndex(l => ReferenceEquals(l.Popup.Child, sender)));
        }
        else if (e.Key == Key.System && e.SystemKey is Key.LeftAlt or Key.F10)
        {
            e.Handled = true;
            CloseAll();
        }
    }

    private void OnWindowGone(object? sender, EventArgs e) => CloseAll();

    private nint OnMessage(nint hwnd, int msg, nint w, nint l, ref bool handled)
    {
        // a press on the title bar or the window's edge never becomes a WPF mouse event
        if (msg is WmNcLeftDown or WmNcRightDown) owner.Dispatcher.BeginInvoke(DispatcherPriority.Input, CloseAll);
        return 0;
    }
}

/// <summary>Popup content that knows best what gets the keyboard first.</summary>
internal interface IFocusTarget
{
    void TakeFocus();
}

/// <summary>An anchor that is used while its popup is open (a text field with a list).</summary>
internal interface IKeepsPopup;
