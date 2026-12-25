using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Icons;

namespace BetterNotepad.Office.Wpf.Ribbon;

/// <summary>The row of tab names with a line that glides to the chosen one, and at its end the quick buttons and the one that collapses the ribbon.</summary>
internal sealed class TabStrip : FrameworkElement
{
    private const double Left = 8, QuickSize = 28;
    private static readonly DependencyProperty LineXProperty = DependencyProperty.Register("LineX", typeof(double), typeof(TabStrip), new FrameworkPropertyMetadata(0.0, FrameworkPropertyMetadataOptions.AffectsRender));
    private static readonly DependencyProperty LineWidthProperty = DependencyProperty.Register("LineWidth", typeof(double), typeof(TabStrip), new FrameworkPropertyMetadata(0.0, FrameworkPropertyMetadataOptions.AffectsRender));
    private readonly RibbonView _ribbon;
    private readonly List<TabHeader> _tabs = [];
    private readonly List<ButtonView> _quick = [];
    private readonly GlyphButton _pin, _more;
    private RibbonTab[] _hidden = [];
    private bool _placed;

    public TabStrip(RibbonView ribbon)
    {
        _ribbon = ribbon;
        foreach (var i in ribbon.Definition.Quick) Add(_quick, new ButtonView(i, ItemMode.Row, ribbon));
        _pin = new GlyphButton(() => ribbon.IsCollapsed = !ribbon.IsCollapsed, down: false);
        _more = new GlyphButton(() => ribbon.OpenHiddenTabs(_more!, _hidden), down: true) { Visibility = Visibility.Collapsed };
        foreach (var b in new[] { _pin, _more })
        {
            AddVisualChild(b);
        }
    }

    public IReadOnlyList<TabHeader> Tabs => _tabs;

    public IReadOnlyList<ButtonView> Quick => _quick;

    private IEnumerable<FrameworkElement> All => [.. _tabs, .. _quick, _pin, _more];

    protected override int VisualChildrenCount => _tabs.Count + _quick.Count + 2;

    protected override Visual GetVisualChild(int index) => All.ElementAt(index);

    private void Add<T>(List<T> list, T el) where T : FrameworkElement
    {
        list.Add(el);
        AddVisualChild(el);
    }

    /// <summary>Shows these tabs; ones that were there before keep their elements, new ones come in with a small motion.</summary>
    public void Show(IReadOnlyList<RibbonTab> tabs)
    {
        var old = _tabs.ToDictionary(static t => t.Tab);
        var first = _tabs.Count == 0;
        foreach (var t in _tabs)
        {
            if (tabs.Contains(t.Tab)) continue;
            RemoveVisualChild(t);
        }
        _tabs.Clear();
        foreach (var tab in tabs)
        {
            if (old.TryGetValue(tab, out var known))
            {
                _tabs.Add(known);
                continue;
            }
            var header = new TabHeader(tab, _ribbon);
            Add(_tabs, header);
            if (!first) OfficeMotion.Appear(header, 0, 0.8, 260);
        }
        InvalidateMeasure();
        InvalidateVisual();
    }

    public void SelectionChanged()
    {
        foreach (var t in _tabs) t.InvalidateVisual();
        InvalidateMeasure();
        InvalidateArrange();
    }

    public void PinChanged()
    {
        _more.SetLabel(_ribbon.Labels["more.tabs"], null, up: false);
        _pin.SetLabel(_ribbon.Labels[_ribbon.IsCollapsed ? "expand" : "collapse"], _ribbon.IsCollapsed ? null : _ribbon.Labels.Tip("collapse"), up: !_ribbon.IsCollapsed);
    }

    protected override Size MeasureOverride(Size availableSize)
    {
        var scale = _ribbon.Scale;
        var room = availableSize.Width - Left - _quick.Count * QuickSize - 30 - 14;
        var names = _tabs.Sum(t => t.NameWidth(scale));
        var gaps = 8 * _tabs.Zip(_tabs.Skip(1)).Count(static p => p.First.Tab.Context is null != p.Second.Tab.Context is null);
        // first the air between the names goes, then tabs go behind a button; the chosen one and those of the selection stay
        var pad = _tabs.Count == 0 ? 0 : Math.Clamp(Math.Floor((room - gaps - names) / _tabs.Count / 2), 7, 13);
        var hidden = new List<RibbonTab>();
        var total = names + gaps + _tabs.Count * 2 * pad;
        if (total > room)
        {
            foreach (var t in _tabs.AsEnumerable().Reverse().OrderBy(static t => t.Tab.Context is null ? 0 : 1))
            {
                if (total <= room - 30) break;
                if (ReferenceEquals(t.Tab, _ribbon.ShownTab)) continue;
                hidden.Add(t.Tab);
                total -= t.NameWidth(scale) + 2 * pad;
            }
            hidden.Reverse();
        }
        _hidden = [.. hidden];
        foreach (var t in _tabs)
        {
            t.Padding = pad;
            t.Visibility = hidden.Contains(t.Tab) ? Visibility.Collapsed : Visibility.Visible;
            t.Measure(new Size(t.NameWidth(scale) + 2 * pad, RibbonView.TabsHeight));
        }
        _more.Visibility = hidden.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
        foreach (var q in _quick) q.Measure(new Size(QuickSize, QuickSize));
        _pin.Measure(new Size(QuickSize, QuickSize));
        _more.Measure(new Size(QuickSize, QuickSize));
        return new Size(availableSize.Width, RibbonView.TabsHeight);
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        var x = Left;
        TabHeader? before = null, chosen = null;
        double chosenX = 0;
        foreach (var t in _tabs)
        {
            if (t.Visibility != Visibility.Visible) continue;
            if (before is not null && before.Tab.Context is null != t.Tab.Context is null) x += 8;
            before = t;
            var w = t.DesiredSize.Width;
            t.Arrange(new Rect(x, 0, w, finalSize.Height));
            if (ReferenceEquals(t.Tab, _ribbon.ShownTab)) (chosen, chosenX) = (t, x);
            x += w;
        }
        var y = (finalSize.Height - QuickSize) / 2;
        if (_more.Visibility == Visibility.Visible) _more.Arrange(new Rect(x + 1, y, QuickSize, QuickSize));
        var right = finalSize.Width - 6 - QuickSize;
        _pin.Arrange(new Rect(right, y, QuickSize, QuickSize));
        right -= 6;
        for (var i = _quick.Count - 1; i >= 0; i--) _quick[i].Arrange(new Rect(right -= QuickSize, y, QuickSize, QuickSize));

        var (toX, toW) = chosen is null ? ((double)GetValue(LineXProperty), 0) : (chosenX + chosen.Padding, chosen.DesiredSize.Width - 2 * chosen.Padding);
        if (toX != (double)GetValue(LineXProperty) || toW != (double)GetValue(LineWidthProperty))
        {
            // glides between tabs; the first time and while resizing it is simply there
            var ms = _placed && _ribbon.LineMoves ? 260 : 0;
            if (ms > 0)
            {
                OfficeMotion.To(this, LineXProperty, toX, ms, OfficeMotion.EaseBack);
                OfficeMotion.To(this, LineWidthProperty, toW, ms, OfficeMotion.EaseOut);
            }
            else
            {
                BeginAnimation(LineXProperty, null);
                BeginAnimation(LineWidthProperty, null);
                SetValue(LineXProperty, toX);
                SetValue(LineWidthProperty, (double)toW);
            }
        }
        _placed = true;
        return finalSize;
    }

    protected override void OnRender(DrawingContext dc)
    {
        dc.DrawRectangle(Brushes.Transparent, null, new Rect(RenderSize));
        var w = (double)GetValue(LineWidthProperty);
        if (w > 1) dc.DrawRoundedRectangle(Skin.Of(this).AccentLine, null, new Rect((double)GetValue(LineXProperty), ActualHeight - 4, w, 2), 1, 1);
    }

    protected override void OnMouseWheel(MouseWheelEventArgs e)
    {
        base.OnMouseWheel(e);
        if (!IsMouseOver || _ribbon.IsCollapsed) return; // not one from a popup below in the logical tree
        e.Handled = true;
        var shown = _tabs.Where(static t => t.IsVisible).ToList();
        var at = shown.FindIndex(t => ReferenceEquals(t.Tab, _ribbon.ShownTab));
        if (at >= 0 && at - Math.Sign(e.Delta) is var to && to >= 0 && to < shown.Count) _ribbon.Select(shown[to].Tab);
    }

    protected override AutomationPeer OnCreateAutomationPeer() => new NamedPeer(this, AutomationControlType.Tab, _ribbon.Labels["name"]);
}

/// <summary>The name of a tab. Tabs of a selection stand apart on a soft accent ground.</summary>
internal sealed class TabHeader : PressElement
{
    private readonly RibbonView _ribbon;

    public TabHeader(RibbonTab tab, RibbonView ribbon)
    {
        (Tab, _ribbon) = (tab, ribbon);
        Label = ribbon.Labels[tab.Id];
    }

    public RibbonTab Tab { get; }

    public double Padding { get; set; }

    private bool IsShown => ReferenceEquals(Tab, _ribbon.ShownTab);

    /// <summary>Always measured in the stronger weight, so nothing moves when the choice changes.</summary>
    public double NameWidth(TextScale scale) => Txt.Width(Label, Txt.Tab, scale, semi: true);

    protected override AutomationControlType ControlType => AutomationControlType.TabItem;
    protected override (bool Can, bool? On) ToggleState => (true, IsShown);
    protected override object? BuildTip() => null;
    protected override bool ActsOnDown(int part) => true;
    protected override void Press(int part) => _ribbon.TabPressed(Tab);
    protected override Size MeasureOverride(Size availableSize) => availableSize;

    protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
    {
        if (e.ClickCount % 2 == 0) // with a slow double click set in Windows, the second one soon after the first counts as 3 and 4
        {
            e.Handled = true;
            _ribbon.IsCollapsed = !_ribbon.IsCollapsed;
            return;
        }
        base.OnMouseLeftButtonDown(e);
    }

    protected override void OnRender(DrawingContext dc)
    {
        var (skin, scale) = (Skin, Scale);
        double w = ActualWidth, h = ActualHeight;
        dc.DrawRectangle(Brushes.Transparent, null, new Rect(RenderSize));
        var box = new Rect(1, 5, Math.Max(0, w - 2), h - 11);
        var context = Tab.Context is not null;
        if (context) dc.DrawRoundedRectangle(skin.AccentSoft, null, box, 7, 7);
        if (IsOver && !IsShown) dc.DrawRoundedRectangle(skin.Hover, null, box, 7, 7);
        var t = Txt.Make(Label, Txt.Tab, context ? skin.AccentText : IsShown || IsOver ? skin.Text : skin.Dim, scale, semi: IsShown);
        Txt.Line(dc, t, (w - t.Width) / 2, h / 2 - 0.5, scale);
        DrawFocus(dc, box, 7);
    }

    protected override void OnKeyDown(KeyEventArgs e)
    {
        switch (e.Key)
        {
            case Key.Left or Key.Right: _ribbon.FocusNextTab(this, e.Key == Key.Right ? 1 : -1); break;
            case Key.Down or Key.Enter or Key.Space:
                _ribbon.TabPressed(Tab, keep: true);
                _ribbon.FocusBody();
                break;
            default:
                base.OnKeyDown(e);
                return;
        }
        e.Handled = true;
    }
}

/// <summary>A small button with only an arrow, in the tab row.</summary>
internal sealed class GlyphButton : PressElement
{
    private readonly Action _run;
    private readonly bool _opens;
    private string? _tip;
    private bool _up;

    public GlyphButton(Action run, bool down) => (_run, _opens) = (run, down);

    public void SetLabel(string label, string? tip, bool up)
    {
        (Label, _tip, _up) = (label, tip, up);
        InvalidateVisual();
    }

    protected override bool Expands => _opens;
    protected override bool ActsOnDown(int part) => _opens;
    protected override object? BuildTip() => Tips.Make(Label, _opens ? null : "Ctrl+F1", _tip);
    protected override void Press(int part) => _run();

    protected override void OnRender(DrawingContext dc)
    {
        var skin = Skin;
        dc.DrawRectangle(Brushes.Transparent, null, new Rect(RenderSize));
        if (IsOver || IsOpen) dc.DrawRoundedRectangle(DownPart >= 0 || IsOpen ? skin.Pressed : skin.Hover, null, new Rect(RenderSize), 6, 6);
        double x = ActualWidth / 2, y = ActualHeight / 2;
        dc.PushTransform(new RotateTransform(_up ? 180 : 0, x, y));
        DrawChevron(dc, skin, IsOver ? skin.Text : skin.Dim, new Point(x, y), Scale, half: 3.5);
        dc.Pop();
        DrawFocus(dc, new Rect(RenderSize), 6);
    }
}
