using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Automation.Provider;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;

namespace BetterNotepad.Office.Wpf.Controls;

/// <summary>
/// Base of everything clickable in the ribbon and its popups. It paints itself (no template, no visual children), which keeps a tab of
/// fifty buttons cheap, never takes the keyboard focus from the document when clicked, and is a full citizen for keyboard and screen reader.
/// </summary>
public abstract class PressElement : FrameworkElement
{
    // shown never; the real tooltip is built when it is about to open
    private static readonly object TipLater = new();
    private int _overPart = -1, _downPart = -1;
    private bool _open;

    protected PressElement()
    {
        Focusable = true;
        FocusVisualStyle = null;
        Cursor = Cursors.Hand;
        ToolTip = TipLater;
        ToolTipService.SetInitialShowDelay(this, 450);
        ToolTipService.SetShowOnDisabled(this, true);
        IsEnabledChanged += static (s, _) => ((PressElement)s).InvalidateVisual();
    }

    /// <summary>What a screen reader says.</summary>
    public string Label { get; protected set; } = "";

    /// <summary>Its popup is showing.</summary>
    public bool IsOpen
    {
        get => _open;
        set
        {
            if (_open == value) return;
            _open = value;
            InvalidateVisual();
            if (UIElementAutomationPeer.FromElement(this) is { } peer)
                peer.RaisePropertyChangedEvent(ExpandCollapsePatternIdentifiers.ExpandCollapseStateProperty, value ? ExpandCollapseState.Collapsed : ExpandCollapseState.Expanded, value ? ExpandCollapseState.Expanded : ExpandCollapseState.Collapsed);
        }
    }

    /// <summary>The part under the pointer (0 = main, 1 = arrow), -1 = none.</summary>
    protected int OverPart => _overPart;

    protected int DownPart => _downPart;

    protected bool IsOver => _overPart >= 0;

    /// <summary>Time stamp of the mouse event being handled, 0 outside of one: tells a popup whether the click that closed it is the one that would open it again.</summary>
    internal int PressedAt { get; private set; }

    internal Skin Skin => Skin.Of(this);

    internal TextScale Scale => TextScale.Of(this);

    /// <summary>Whether it can be switched on, and how it is now (null in the tuple = mixed).</summary>
    protected virtual (bool Can, bool? On) ToggleState => (false, false);

    /// <summary>Whether it has a popup.</summary>
    protected virtual bool Expands => false;

    protected virtual AutomationControlType ControlType => AutomationControlType.Button;

    protected virtual int PartAt(Point p) => 0;

    /// <summary>Parts that act when the button goes down (menus), not when it comes up.</summary>
    protected virtual bool ActsOnDown(int part) => false;

    /// <summary>The pointer came over it, or left.</summary>
    protected virtual void HoverChanged(bool over)
    {
    }

    /// <summary>It was clicked or activated by a key.</summary>
    protected abstract void Press(int part);

    protected virtual object? BuildTip() => Label.Length > 0 ? Label : null;

    /// <summary>As if the user activated it (key tips, screen reader).</summary>
    public void Activate(int part = 0)
    {
        if (IsEnabled) Press(part);
    }

    protected override HitTestResult HitTestCore(PointHitTestParameters hitTestParameters) => new PointHitTestResult(this, hitTestParameters.HitPoint);

    protected override void OnMouseEnter(MouseEventArgs e)
    {
        base.OnMouseEnter(e);
        SetOver(PartAt(e.GetPosition(this)));
        HoverChanged(true);
    }

    protected override void OnMouseMove(MouseEventArgs e)
    {
        base.OnMouseMove(e);
        var p = e.GetPosition(this);
        SetOver(new Rect(RenderSize).Contains(p) ? PartAt(p) : -1);
    }

    protected override void OnMouseLeave(MouseEventArgs e)
    {
        base.OnMouseLeave(e);
        SetOver(-1);
        HoverChanged(false);
    }

    protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
    {
        base.OnMouseLeftButtonDown(e);
        e.Handled = true;
        var part = PartAt(e.GetPosition(this));
        if (ActsOnDown(part))
        {
            PressedAt = e.Timestamp;
            Press(part);
            PressedAt = 0;
            return;
        }
        _downPart = part;
        CaptureMouse();
        InvalidateVisual();
    }

    protected override void OnMouseLeftButtonUp(MouseButtonEventArgs e)
    {
        base.OnMouseLeftButtonUp(e);
        if (_downPart < 0) return;
        e.Handled = true;
        var part = _downPart;
        ReleaseMouseCapture();
        var p = e.GetPosition(this);
        if (new Rect(RenderSize).Contains(p) && PartAt(p) == part) Press(part);
    }

    protected override void OnLostMouseCapture(MouseEventArgs e)
    {
        base.OnLostMouseCapture(e);
        if (_downPart < 0) return;
        _downPart = -1;
        InvalidateVisual();
    }

    protected override void OnKeyDown(KeyEventArgs e)
    {
        base.OnKeyDown(e);
        if (e.Handled || !IsEnabled) return;
        if (e.Key is Key.Enter or Key.Space)
        {
            e.Handled = true;
            Press(0);
        }
        else if (Expands && (e.Key == Key.F4 || e.Key == Key.System && e.SystemKey == Key.Down))
        {
            e.Handled = true;
            Press(1);
        }
    }

    protected override void OnGotKeyboardFocus(KeyboardFocusChangedEventArgs e)
    {
        base.OnGotKeyboardFocus(e);
        InvalidateVisual();
    }

    protected override void OnLostKeyboardFocus(KeyboardFocusChangedEventArgs e)
    {
        base.OnLostKeyboardFocus(e);
        InvalidateVisual();
    }

    protected override void OnToolTipOpening(ToolTipEventArgs e)
    {
        base.OnToolTipOpening(e);
        var tip = IsOpen ? null : BuildTip();
        if (tip is null) e.Handled = true;
        else ToolTip = tip;
    }

    protected override void OnToolTipClosing(ToolTipEventArgs e)
    {
        base.OnToolTipClosing(e);
        ToolTip = TipLater;
    }

    /// <summary>Looks as if the pointer were on a part (and pressed it): for pictures of the states.</summary>
    internal void Pose(int over, bool down = false)
    {
        (_overPart, _downPart) = (over, down ? over : -1);
        InvalidateVisual();
    }

    private void SetOver(int part)
    {
        if (_overPart == part) return;
        _overPart = part;
        InvalidateVisual();
    }

    /// <summary>The ring around the element that has the keyboard.</summary>
    protected void DrawFocus(DrawingContext dc, Rect box, double radius)
    {
        if (!IsKeyboardFocused) return;
        box.Inflate(-0.75, -0.75);
        dc.DrawRoundedRectangle(null, Skin.Pen(Skin.AccentText, 1.5), box, radius, radius);
    }

    /// <summary>A small arrow pointing down (or right), <paramref name="at"/> = its middle.</summary>
    internal static void DrawChevron(DrawingContext dc, Skin skin, Brush brush, Point at, TextScale scale, bool right = false, double half = 3)
    {
        double x = scale.Snap(at.X), y = scale.Snap(at.Y);
        var pen = skin.Pen(brush, 1.2);
        if (right)
        {
            dc.DrawLine(pen, new Point(x - half / 2, y - half), new Point(x + half / 2, y));
            dc.DrawLine(pen, new Point(x + half / 2, y), new Point(x - half / 2, y + half));
        }
        else
        {
            dc.DrawLine(pen, new Point(x - half, y - half / 2), new Point(x, y + half / 2));
            dc.DrawLine(pen, new Point(x, y + half / 2), new Point(x + half, y - half / 2));
        }
    }

    protected override AutomationPeer OnCreateAutomationPeer() => new Peer(this);

    /// <summary>Tells a screen reader name, kind and state and lets it press, toggle and open.</summary>
    private sealed class Peer(PressElement owner) : FrameworkElementAutomationPeer(owner), IInvokeProvider, IToggleProvider, IExpandCollapseProvider
    {
        private PressElement El => (PressElement)Owner;

        protected override AutomationControlType GetAutomationControlTypeCore() => El.ControlType;
        protected override string GetClassNameCore() => El.GetType().Name;
        protected override string GetNameCore() => El.Label;
        protected override bool IsControlElementCore() => true;
        protected override bool IsContentElementCore() => true;

        public override object? GetPattern(PatternInterface patternInterface) => patternInterface switch
        {
            PatternInterface.Toggle when El.ToggleState.Can => this,
            PatternInterface.ExpandCollapse when El.Expands => this,
            PatternInterface.Invoke => this,
            _ => base.GetPattern(patternInterface),
        };

        void IInvokeProvider.Invoke() => Run(0);

        ToggleState IToggleProvider.ToggleState => El.ToggleState.On switch { true => System.Windows.Automation.ToggleState.On, false => System.Windows.Automation.ToggleState.Off, _ => System.Windows.Automation.ToggleState.Indeterminate };

        void IToggleProvider.Toggle() => Run(0);

        ExpandCollapseState IExpandCollapseProvider.ExpandCollapseState => El.IsOpen ? ExpandCollapseState.Expanded : ExpandCollapseState.Collapsed;

        void IExpandCollapseProvider.Expand()
        {
            if (!El.IsOpen) Run(1);
        }

        void IExpandCollapseProvider.Collapse()
        {
            if (El.IsOpen) Run(1);
        }

        private void Run(int part)
        {
            if (!IsEnabled()) throw new ElementNotEnabledException();
            El.Dispatcher.BeginInvoke(() => El.Activate(part));
        }
    }
}

/// <summary>Tooltips of the ribbon: name and shortcut, below it a quieter sentence that explains.</summary>
public static class Tips
{
    public static object Make(string title, string? keys, string? text)
    {
        var head = new StackPanel { Orientation = Orientation.Horizontal };
        head.Children.Add(new TextBlock { Text = title, FontWeight = text is null ? FontWeights.Normal : FontWeights.SemiBold, VerticalAlignment = VerticalAlignment.Center });
        if (!string.IsNullOrEmpty(keys))
        {
            var label = new TextBlock { Text = keys, FontSize = 11 };
            label.SetResourceReference(TextBlock.ForegroundProperty, "Brush.TextDim");
            var chip = new Border { BorderThickness = new Thickness(1, 1, 1, 2), CornerRadius = new CornerRadius(5), Padding = new Thickness(6, 0, 6, 1), Margin = new Thickness(10, 0, 0, 0), Child = label };
            chip.SetResourceReference(Border.BackgroundProperty, "Brush.SurfaceHover");
            chip.SetResourceReference(Border.BorderBrushProperty, "Brush.BorderStrong");
            head.Children.Add(chip);
        }
        if (text is null) return head;
        var body = new TextBlock { Text = text, TextWrapping = TextWrapping.Wrap, MaxWidth = 280, Margin = new Thickness(0, 4, 0, 1), HorizontalAlignment = HorizontalAlignment.Left };
        body.SetResourceReference(TextBlock.ForegroundProperty, "Brush.PanelTextDim");
        var all = new StackPanel();
        all.Children.Add(head);
        all.Children.Add(body);
        return all;
    }
}
