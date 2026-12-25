using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Automation.Provider;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Icons;

namespace BetterNotepad.Office.Wpf.Ribbon;

/// <summary>An item on screen that follows the state of its command.</summary>
internal interface IItemView
{
    RibbonItem Item { get; }

    /// <summary>Asks for the state and repaints only when it changed.</summary>
    void Refresh();
}

/// <summary>Buttons of every kind: push, toggle, split, menu, color; large, with text, or only the icon.</summary>
internal sealed class ButtonView : PressElement, IItemView
{
    private const double ArrowRoom = 13;
    private readonly RibbonView _ribbon;
    private readonly ItemMode _mode;
    private readonly bool _arrow;
    private readonly string _first;
    private readonly string? _second;
    private RibbonState _state;
    private ScaleTransform? _pop;

    public ButtonView(RibbonItem item, ItemMode mode, RibbonView ribbon)
    {
        (Item, _mode, _ribbon) = (item, mode, ribbon);
        Label = ribbon.Labels[item.Id];
        _arrow = GroupLayout.HasArrow(item);
        (_first, _second) = mode == ItemMode.Large ? Txt.TwoLines(Label, Txt.Label, ribbon.Scale) : (Label, null);
        _state = Ask();
        IsEnabled = _state.Enabled;
    }

    public RibbonItem Item { get; }

    /// <summary>The label stands next to the icon.</summary>
    internal bool ShowsText => _mode is ItemMode.Medium or ItemMode.RowWide;

    internal static double IconSize(ItemMode mode) => mode == ItemMode.Large ? 26 : mode is ItemMode.Row or ItemMode.RowWide ? 20 : 16;

    private bool SplitsInTwo => Item.Kind is RibbonKind.Split or RibbonKind.Color;

    protected override bool Expands => _arrow;

    protected override (bool Can, bool? On) ToggleState => (Item.Kind == RibbonKind.Toggle || _state.Checked != false, _state.Checked);

    protected override object? BuildTip() => Tips.Make(Label, _ribbon.Labels.Keys?.Invoke(Item.Id) ?? Item.Keys, _ribbon.Labels.Tip(Item.Id));

    protected override int PartAt(Point p) => !SplitsInTwo ? 0 : _mode == ItemMode.Large ? p.Y > 34 ? 1 : 0 : p.X > ActualWidth - ArrowRoom - 1 ? 1 : 0;

    protected override bool ActsOnDown(int part) => Item.Kind == RibbonKind.Menu || part == 1;

    // a button that only opens a popup is usable when anything in it is
    private RibbonState Ask()
    {
        var s = _ribbon.StateOf(Item.Id);
        return s.Enabled || Item.Popup is null || Item.Kind == RibbonKind.Color ? s : s with { Enabled = _ribbon.AnyEnabled(Item.Popup) };
    }

    public void Refresh()
    {
        var s = Ask();
        if (s == _state) return;
        var switchedOn = s.Checked == true && _state.Checked == false;
        _state = s;
        IsEnabled = s.Enabled;
        InvalidateVisual();
        if (switchedOn) Pop(1.18, 320);
        if (UIElementAutomationPeer.FromElement(this) is { } peer) peer.RaisePropertyChangedEvent(TogglePatternIdentifiers.ToggleStateProperty, null, s.Checked == true ? System.Windows.Automation.ToggleState.On : System.Windows.Automation.ToggleState.Off);
    }

    private void Pop(double peak, double ms)
    {
        if (!OfficeMotion.Enabled() || !IsVisible) return;
        if (_pop is null)
        {
            _pop = new ScaleTransform();
            InvalidateVisual();
        }
        OfficeMotion.Pop(_pop, peak, ms);
    }

    protected override void HoverChanged(bool over)
    {
        if (over && IsEnabled) Pop(1.1, 240);
    }

    protected override void OnRender(DrawingContext dc)
    {
        var (skin, scale) = (Skin, Scale);
        double w = ActualWidth, h = ActualHeight;
        var box = new Rect(0, 0, w, h);
        dc.DrawRectangle(Brushes.Transparent, null, box);
        if (!IsEnabled) dc.PushOpacity(0.36);
        // a selection that is partly bold: not lit, as four ways of aligning would be at once
        var on = _state.Checked == true;
        Ground(dc, box, on, skin, scale);

        var icon = IconSize(_mode);
        double x, y;
        if (_mode == ItemMode.Large) (x, y) = ((w - icon) / 2, 5);
        else (x, y) = (_mode is ItemMode.Medium or ItemMode.RowWide ? 5 : (28 - icon) / 2, (h - icon) / 2);
        x = scale.Snap(x);
        y = scale.Snap(y);
        if (_pop is not null)
        {
            (_pop.CenterX, _pop.CenterY) = (x + icon / 2, y + icon / 2);
            dc.PushTransform(_pop);
        }
        IconArt.Draw(dc, Item.Icon, new Point(x, y), icon, skin, scale.Dpi, on ? skin.AccentText : null);
        if (Item.Kind == RibbonKind.Color)
        {
            // the lowest fifth of the icon is empty for the color the button applies
            var last = _ribbon.LastColor(Item.Id);
            var bar = new Rect(scale.Snap(x + icon * 0.12), scale.Snap(y + icon * 0.77), scale.Snap(icon * 0.76), scale.Snap(icon * 0.17));
            dc.DrawRoundedRectangle(last is { } c ? Skin.Solid(c) : null, last is null ? skin.Pen(skin.Dim, 1) : null, bar, 1.2, 1.2);
            if (last is not null) dc.DrawRoundedRectangle(null, skin.Pen(skin.PanelBorder, 1), new Rect(bar.X + 0.5, bar.Y + 0.5, bar.Width - 1, bar.Height - 1), 1, 1);
        }
        if (_pop is not null) dc.Pop();

        var ink = on ? skin.AccentText : skin.Text;
        if (_mode == ItemMode.Large)
        {
            Centered(_first, 41);
            if (_second is not null) Centered(_second, 55, _arrow ? 6 : 0);
            if (_arrow) DrawChevron(dc, skin, skin.Dim, _second is null ? new Point(w / 2, 55) : new Point((w + Txt.Width(_second, Txt.Label, scale)) / 2 + 1, 56), scale);
        }
        else
        {
            if (_mode is ItemMode.Medium or ItemMode.RowWide) Txt.Line(dc, Txt.Make(Label, Txt.Label, ink, scale), x + icon + 6, h / 2, scale);
            if (_arrow) DrawChevron(dc, skin, skin.Dim, new Point(w - (Item.Kind == RibbonKind.Menu && _mode is ItemMode.Row or ItemMode.Small ? 7 : 7.5), h / 2 + 0.5), scale, half: 2.5);
        }
        if (!IsEnabled) dc.Pop();
        DrawFocus(dc, box, 6);

        void Centered(string s, double cy, double left = 0)
        {
            var t = Txt.Make(s, Txt.Label, ink, scale);
            Txt.Line(dc, t, (w - Txt.Width(s, Txt.Label, scale)) / 2 - left, cy, scale);
        }
    }

    /// <summary>Hover, pressed and switched-on ground; a split button shows its two halves only under the pointer.</summary>
    private void Ground(DrawingContext dc, Rect box, bool on, Skin skin, TextScale scale)
    {
        if (on) dc.DrawRoundedRectangle(skin.AccentSoft, null, box, 6, 6);
        if (IsOpen && !SplitsInTwo)
        {
            dc.DrawRoundedRectangle(skin.Pressed, null, box, 6, 6);
            return;
        }
        if (!IsOver && !IsOpen) return;
        if (!SplitsInTwo)
        {
            dc.DrawRoundedRectangle(DownPart >= 0 ? skin.Pressed : skin.Hover, null, box, 6, 6);
            return;
        }
        var cut = _mode == ItemMode.Large ? new Rect(0, 0, box.Width, 35) : new Rect(0, 0, box.Width - ArrowRoom - 1, box.Height);
        var rest = _mode == ItemMode.Large ? new Rect(0, 35, box.Width, box.Height - 35) : new Rect(cut.Right, 0, ArrowRoom + 1, box.Height);
        Half(cut, OverPart == 0, DownPart == 0);
        Half(rest, OverPart == 1, IsOpen);

        void Half(Rect part, bool over, bool pressed)
        {
            dc.PushClip(new RectangleGeometry(part));
            dc.PushOpacity(over || pressed ? 1 : 0.5);
            dc.DrawRoundedRectangle(pressed ? skin.Pressed : skin.Hover, null, box, 6, 6);
            dc.Pop();
            dc.Pop();
        }
    }

    protected override void Press(int part)
    {
        if (_arrow && (part == 1 || Item.Kind == RibbonKind.Menu))
        {
            if (IsOpen || _ribbon.Host.Popups.JustClosed(this)) _ribbon.Host.Popups.CloseFrom(_ribbon.Host.Popups.LevelOf(this) + 1);
            else _ribbon.Host.Open(Item.Popup!, this, level: _ribbon.Host.Popups.LevelOf(this) + 1, closed: _ribbon.Refresh);
            return;
        }
        _ribbon.Host.Run(Item.Id, Item.Kind == RibbonKind.Color ? _ribbon.LastValue(Item.Id) : null);
    }

    protected override void OnKeyDown(KeyEventArgs e)
    {
        if (e.Key == Key.Down && Item.Kind == RibbonKind.Menu)
        {
            e.Handled = true;
            Press(1);
            return;
        }
        base.OnKeyDown(e);
    }
}

/// <summary>A group that shrank to one button; opens the group below it.</summary>
internal sealed class GroupButton : PressElement
{
    private readonly RibbonView _ribbon;
    private readonly string _first;
    private readonly string? _second;

    public GroupButton(RibbonGroup group, RibbonView ribbon)
    {
        (Group, _ribbon) = (group, ribbon);
        Label = ribbon.Labels[group.Id];
        (_first, _second) = Txt.TwoLines(Label, Txt.Label, ribbon.Scale);
    }

    public RibbonGroup Group { get; }

    protected override bool Expands => true;

    protected override bool ActsOnDown(int part) => true;

    protected override object? BuildTip() => null;

    protected override void OnRender(DrawingContext dc)
    {
        var (skin, scale) = (Skin, Scale);
        double w = ActualWidth;
        var box = new Rect(RenderSize);
        dc.DrawRectangle(Brushes.Transparent, null, box);
        if (IsOver || IsOpen) dc.DrawRoundedRectangle(IsOpen ? skin.Pressed : skin.Hover, null, box, 6, 6);
        // the icon on a small tile tells a group from a command
        var tile = new Rect(scale.Snap(w / 2 - 17), 5, 34, 34);
        dc.DrawRoundedRectangle(skin.Surface, skin.Pen(skin.Border, 1), new Rect(tile.X + 0.5, tile.Y + 0.5, 33, 33), 8, 8);
        IconArt.Draw(dc, Group.Icon, new Point(tile.X + 7, tile.Y + 7), 20, skin, scale.Dpi);
        Center(_first, 51, 0);
        if (_second is not null) Center(_second, 65, 6);
        DrawChevron(dc, skin, skin.Dim, _second is null ? new Point(w / 2, 66) : new Point((w + Txt.Width(_second, Txt.Label, scale)) / 2 + 1, 66), scale);
        DrawFocus(dc, box, 6);

        void Center(string s, double y, double left) => Txt.Line(dc, Txt.Make(s, Txt.Label, skin.Text, scale), (w - Txt.Width(s, Txt.Label, scale)) / 2 - left, y, scale);
    }

    protected override void Press(int part)
    {
        var popups = _ribbon.Host.Popups;
        var level = popups.LevelOf(this) + 1;
        if (IsOpen || popups.JustClosed(this))
        {
            popups.CloseFrom(level);
            return;
        }
        popups.Open(new BodyView(_ribbon, [Group], floating: true), this, level: level, closed: _ribbon.Refresh, padding: 6);
    }
}

/// <summary>A check box of the ribbon.</summary>
internal sealed class CheckView : PressElement, IItemView
{
    private readonly RibbonView _ribbon;
    private RibbonState _state;

    public CheckView(RibbonItem item, RibbonView ribbon)
    {
        (Item, _ribbon) = (item, ribbon);
        Label = ribbon.Labels[item.Id];
        _state = ribbon.StateOf(item.Id);
        IsEnabled = _state.Enabled;
    }

    public RibbonItem Item { get; }

    protected override (bool Can, bool? On) ToggleState => (true, _state.Checked);
    protected override AutomationControlType ControlType => AutomationControlType.CheckBox;
    protected override object? BuildTip() => _ribbon.Labels.Tip(Item.Id) is { } tip ? Tips.Make(Label, null, tip) : null;

    public void Refresh()
    {
        var s = _ribbon.StateOf(Item.Id);
        if (s == _state) return;
        _state = s;
        IsEnabled = s.Enabled;
        InvalidateVisual();
    }

    protected override void OnRender(DrawingContext dc)
    {
        dc.DrawRectangle(Brushes.Transparent, null, new Rect(RenderSize));
        if (!IsEnabled) dc.PushOpacity(0.36);
        CheckLine.DrawBox(dc, Skin, Scale, new Point(3, (ActualHeight - 16) / 2), _state.Checked, IsOver, DownPart >= 0);
        Txt.Line(dc, Txt.Make(Label, Txt.Label, Skin.Text, Scale), 26, ActualHeight / 2, Scale);
        if (!IsEnabled) dc.Pop();
        DrawFocus(dc, new Rect(RenderSize), 5);
    }

    protected override void Press(int part) => _ribbon.Host.Run(Item.Id, _state.Checked != true);
}

/// <summary>
/// Font, size, number format, indents: a field that is only painted until it is used; the text box comes into being on the first click,
/// so a tab with six fields costs no text boxes.
/// </summary>
internal sealed class FieldView : FrameworkElement, IItemView, IKeepsPopup
{
    private const double ArrowRoom = 18;
    private readonly RibbonView _ribbon;
    private readonly double _labelWidth;
    private readonly bool _inColumn;
    private readonly string _label;
    private RibbonState _state;
    private TextBox? _box;
    private VirtualRows? _list;
    private DispatcherTimer? _repeat;
    private int _over;
    private bool _changed, _quiet;

    public FieldView(RibbonItem item, double labelWidth, bool inColumn, RibbonView ribbon)
    {
        (Item, _labelWidth, _inColumn, _ribbon) = (item, labelWidth, inColumn, ribbon);
        _label = ribbon.Labels[item.Id];
        _state = ribbon.Commands.State(item.Id);
        IsEnabled = _state.Enabled;
        Focusable = true;
        FocusVisualStyle = null;
        ToolTipService.SetInitialShowDelay(this, 450);
        ToolTipService.SetShowOnDisabled(this, true);
        ToolTip = " ";
        IsEnabledChanged += static (s, _) => ((FieldView)s).InvalidateVisual();
        Unloaded += (_, _) => StopRepeat();
    }

    public RibbonItem Item { get; }

    private Rect Frame => FrameIn(RenderSize);

    /// <summary>The field itself, at the right end of its place; in a dense column the frames keep a pixel of air.</summary>
    private Rect FrameIn(Size s)
    {
        var h = Math.Max(0, s.Height > 26 ? 27 : s.Height - 2);
        return new Rect(Math.Max(0, s.Width - Item.Width), Math.Max(0, Math.Floor((s.Height - h) / 2)), Item.Width, h);
    }

    private bool HasList => Item.Popup is not null;

    private double SideRoom => HasList || Item.Kind == RibbonKind.Spin ? ArrowRoom : 6;

    /// <summary>What the field shows.</summary>
    internal string Shown
    {
        get
        {
            if (_state.Text is { } text) return text;
            return _state.Value switch
            {
                null => "",
                double d when Item.Kind == RibbonKind.Spin => Measures.Show(d, Item.Unit, _ribbon.Labels),
                double d => d.ToString("0.##", _ribbon.Labels.Culture),
                string s when !Item.Editable => _ribbon.ChoiceText(Item, s),
                var v => v.ToString() ?? "",
            };
        }
    }

    protected override int VisualChildrenCount => _box is null ? 0 : 1;

    protected override Visual GetVisualChild(int index) => _box!;

    protected override Size ArrangeOverride(Size finalSize)
    {
        var f = FrameIn(finalSize);
        _box?.Arrange(new Rect(f.X + 8, f.Y + 1, Math.Max(0, f.Width - 8 - SideRoom), Math.Max(0, f.Height - 2)));
        return finalSize;
    }

    protected override Size MeasureOverride(Size availableSize)
    {
        _box?.Measure(new Size(Item.Width, 30));
        return new Size(0, 0);
    }

    public void Refresh()
    {
        var s = _ribbon.Commands.State(Item.Id);
        if (s == _state) return;
        _state = s;
        IsEnabled = s.Enabled;
        if (_box is not null && !_changed) SetText(Shown);
        InvalidateVisual();
    }

    protected override void OnRender(DrawingContext dc)
    {
        var (skin, scale) = (Skin.Of(this), TextScale.Of(this));
        dc.DrawRectangle(Brushes.Transparent, null, new Rect(RenderSize));
        if (!IsEnabled) dc.PushOpacity(0.36);
        double mid = ActualHeight / 2;
        if (_inColumn)
        {
            IconArt.Draw(dc, Item.Icon, new Point(scale.Snap(2), scale.Snap(mid - 8)), 16, skin, scale.Dpi);
            if (_labelWidth > 0) Txt.Line(dc, Txt.Make(_label, Txt.Label, skin.Text, scale), 24, mid, scale);
        }
        var f = Frame;
        var editing = _box is { IsKeyboardFocusWithin: true };
        dc.DrawRoundedRectangle(skin.Field, skin.Pen(editing || IsKeyboardFocused ? skin.Accent : IsMouseOver ? skin.BorderStrong : skin.Border, 1), new Rect(f.X + 0.5, f.Y + 0.5, f.Width - 1, f.Height - 1), 6, 6);
        if (_box is null) Txt.Line(dc, Txt.Make(Shown, Txt.Tab, skin.Text, scale, maxWidth: f.Width - 8 - SideRoom), f.X + 8, f.Y + f.Height / 2, scale);
        if (Item.Kind == RibbonKind.Spin)
        {
            var x = f.Right - ArrowRoom / 2 - 0.5;
            Arrow(-1, f.Y + f.Height / 2 - 4.5);
            Arrow(1, f.Y + f.Height / 2 + 4.5);

            void Arrow(int side, double y)
            {
                if (_over == side) dc.DrawRoundedRectangle(_repeat is null ? skin.Hover : skin.Pressed, null, new Rect(f.Right - ArrowRoom + 1, side < 0 ? f.Y + 2 : f.Y + f.Height / 2, ArrowRoom - 3, f.Height / 2 - 2), 3, 3);
                var pen = skin.Pen(_over == side ? skin.Text : skin.Dim, 1.2);
                dc.DrawLine(pen, new Point(x - 2.5, y - side * 1.25), new Point(x, y + side * 1.25));
                dc.DrawLine(pen, new Point(x, y + side * 1.25), new Point(x + 2.5, y - side * 1.25));
            }
        }
        else if (HasList)
        {
            if (_over == 1) dc.DrawRoundedRectangle(skin.Hover, null, new Rect(f.Right - ArrowRoom + 1, f.Y + 2, ArrowRoom - 3, f.Height - 4), 4.5, 4.5);
            PressElement.DrawChevron(dc, skin, _over == 1 ? skin.Text : skin.Dim, new Point(f.Right - ArrowRoom / 2 - 0.5, f.Y + f.Height / 2 + 0.5), scale, half: 2.5);
        }
        if (!IsEnabled) dc.Pop();
    }

    // ── mouse ──

    /// <summary>-1 upper arrow, 1 lower arrow or the list's arrow, 0 the text.</summary>
    private int PartAt(Point p)
    {
        var f = Frame;
        if (p.X < f.Right - ArrowRoom || p.X > f.Right) return 0;
        return Item.Kind == RibbonKind.Spin ? p.Y < f.Y + f.Height / 2 ? -1 : 1 : HasList ? 1 : 0;
    }

    protected override void OnMouseMove(MouseEventArgs e)
    {
        base.OnMouseMove(e);
        var part = PartAt(e.GetPosition(this));
        Cursor = part != 0 || !Item.Editable && HasList ? Cursors.Hand : e.GetPosition(this).X >= Frame.X ? Cursors.IBeam : null;
        if (part == _over) return;
        _over = part;
        InvalidateVisual();
    }

    protected override void OnMouseEnter(MouseEventArgs e)
    {
        base.OnMouseEnter(e);
        InvalidateVisual();
    }

    protected override void OnMouseLeave(MouseEventArgs e)
    {
        base.OnMouseLeave(e);
        _over = 0;
        InvalidateVisual();
    }

    protected override void OnPreviewMouseLeftButtonDown(MouseButtonEventArgs e)
    {
        base.OnPreviewMouseLeftButtonDown(e);
        var p = e.GetPosition(this);
        if (p.X < Frame.X) return;
        var part = PartAt(p);
        if (part == 0 && _box is not null && _box.IsKeyboardFocusWithin) return; // the text box places the caret
        e.Handled = true;
        if (Item.Kind == RibbonKind.Spin && part != 0)
        {
            Step(-part);
            CaptureMouse();
            _repeat = new DispatcherTimer(TimeSpan.FromMilliseconds(380), DispatcherPriority.Input, (_, _) =>
            {
                _repeat!.Interval = TimeSpan.FromMilliseconds(55);
                Step(-_over);
            }, Dispatcher);
            InvalidateVisual();
        }
        else if (part == 1 || !Item.Editable && HasList) ToggleList();
        else Edit();
    }

    protected override void OnMouseLeftButtonUp(MouseButtonEventArgs e)
    {
        base.OnMouseLeftButtonUp(e);
        if (IsMouseCaptured) ReleaseMouseCapture();
    }

    protected override void OnLostMouseCapture(MouseEventArgs e)
    {
        base.OnLostMouseCapture(e);
        StopRepeat();
        InvalidateVisual();
    }

    private void StopRepeat()
    {
        _repeat?.Stop();
        _repeat = null;
    }

    protected override void OnMouseWheel(MouseWheelEventArgs e)
    {
        base.OnMouseWheel(e);
        if (Item.Kind != RibbonKind.Spin || _box is not { IsKeyboardFocusWithin: true }) return;
        e.Handled = true;
        Step(Math.Sign(e.Delta));
    }

    protected override void OnToolTipOpening(ToolTipEventArgs e)
    {
        base.OnToolTipOpening(e);
        ToolTip = Tips.Make(_label, null, _ribbon.Labels.Tip(Item.Id));
    }

    // ── editing ──

    private void SetText(string s)
    {
        _quiet = true;
        _box!.Text = s;
        _quiet = false;
    }

    /// <summary>Puts a text box into the frame and gives it the keyboard, everything selected.</summary>
    internal void Edit()
    {
        if (!IsEnabled) return;
        if (_box is null)
        {
            _box = Fields.Bare();
            AutomationProperties.SetName(_box, _label);
            SetText(Shown);
            _box.TextChanged += OnTyped;
            _box.PreviewKeyDown += OnBoxKey;
            _box.LostKeyboardFocus += (_, _) => Dispatcher.BeginInvoke(DispatcherPriority.Input, LeaveUnlessBack);
            AddVisualChild(_box);
            InvalidateMeasure();
            InvalidateArrange();
            InvalidateVisual();
            UpdateLayout();
        }
        _ribbon.RememberFocus();
        _ribbon.ActiveField = this;
        _box.Focus();
        _box.SelectAll();
    }

    /// <summary>The keyboard went elsewhere: what was typed counts, and the text box goes.</summary>
    private void LeaveUnlessBack()
    {
        if (_box is null || _box.IsKeyboardFocusWithin) return;
        if (_changed) Take(giveFocusBack: false);
        Leave();
    }

    /// <summary>Something else was chosen (in the list): what was typed no longer counts.</summary>
    internal void Settle() => _changed = false;

    private void Leave()
    {
        if (_box is not { } box) return;
        _box = null;
        if (ReferenceEquals(_ribbon.ActiveField, this)) _ribbon.ActiveField = null;
        _changed = false;
        RemoveVisualChild(box);
        InvalidateVisual();
    }

    private void OnTyped(object sender, TextChangedEventArgs e)
    {
        if (_quiet || _box is not { } box) return;
        _changed = true;
        if (!Item.Editable || !HasList) return;
        if (_list is null) OpenList(false);
        if (_list is not FontList fonts) return;
        var typed = box.Text[..box.SelectionStart];
        fonts.Filter(typed);
        // completes while typing forward; the added part is selected, so the next letter replaces it
        if (e.Changes.All(static c => c.AddedLength > 0) && box.SelectionLength == 0 && box.SelectionStart == box.Text.Length && fonts.Complete(typed) is { } full && full.Length > typed.Length)
        {
            SetText(typed + full[typed.Length..]);
            box.Select(typed.Length, full.Length - typed.Length);
        }
    }

    private void OnBoxKey(object sender, KeyEventArgs e)
    {
        switch (e.Key)
        {
            case Key.Enter: Take(giveFocusBack: true); break;
            case Key.Escape:
                _changed = false;
                _ribbon.Host.Popups.CloseAll();
                _ribbon.ReturnFocus();
                Leave();
                break;
            case Key.Up or Key.Down when Item.Kind == RibbonKind.Spin: Step(e.Key == Key.Up ? 1 : -1); break;
            case Key.Up or Key.Down when HasList:
                if (_list is null) OpenList(true);
                else
                {
                    _list.Move(e.Key == Key.Down ? 1 : -1);
                    if (_list.CurrentName is { } name)
                    {
                        SetText(name);
                        _changed = true;
                        _box!.SelectAll();
                    }
                }
                break;
            case Key.Tab:
                Take(giveFocusBack: false);
                _ribbon.MoveInBody(this, (Keyboard.Modifiers & ModifierKeys.Shift) != 0 ? FocusNavigationDirection.Left : FocusNavigationDirection.Right);
                break;
            default: return;
        }
        e.Handled = true;
    }

    /// <summary>Runs the command with what is in the field; nonsense puts the old value back.</summary>
    private void Take(bool giveFocusBack)
    {
        if (_box is not { } box) return;
        var text = box.Text.Trim();
        object? value = Item.Kind == RibbonKind.Spin ? Measures.Parse(text, Item.Unit) is { } v ? Clamp(v) : null
            : Item.Id.EndsWith(".size", StringComparison.Ordinal) ? Measures.Parse(text, RibbonUnit.None) is { } size and >= 1 and <= 1638 ? Math.Round(size * 2) / 2 : null
            : text.Length > 0 ? text : null;
        var changed = _changed;
        _changed = false;
        if (giveFocusBack) _ribbon.ReturnFocus();
        if (value is null || !changed)
        {
            _ribbon.Host.Popups.CloseAll();
            if (_box is not null) SetText(Shown);
            if (giveFocusBack) Leave();
            return;
        }
        if (giveFocusBack) Leave();
        _ribbon.Host.Run(Item.Id, value);
    }

    private double Clamp(double points) => Math.Clamp(points, Measures.ToPoints(Item.Range.Min, Item.Unit), Measures.ToPoints(Item.Range.Max, Item.Unit));

    /// <summary>One arrow step in the field's unit, from the next round value.</summary>
    private void Step(int by)
    {
        if (by == 0 || !IsEnabled) return;
        var now = _changed && _box is not null && Measures.Parse(_box.Text, Item.Unit) is { } typed ? typed : _state.Value as double? ?? 0;
        double shown = Measures.FromPoints(now, Item.Unit), step = Item.Range.Step;
        var next = by > 0 ? Math.Floor(shown / step + 1.0001) * step : Math.Ceiling(shown / step - 1.0001) * step;
        _changed = false;
        _ribbon.Run(Item.Id, Clamp(Measures.ToPoints(Math.Round(next, 4), Item.Unit)), stay: true);
        _ribbon.RefreshNow();
        if (_box is not null)
        {
            SetText(Shown);
            _box.SelectAll();
        }
    }

    // ── list ──

    internal void ToggleList()
    {
        var popups = _ribbon.Host.Popups;
        if (_list is not null || popups.IsOpen && ReferenceEquals(popups.AnchorAt(popups.Depth - 1), this))
        {
            popups.CloseFrom(popups.LevelOf(this) + 1);
            return;
        }
        if (Item.Editable) Edit();
        OpenList(!Item.Editable);
    }

    private void OpenList(bool focus)
    {
        var popups = _ribbon.Host.Popups;
        var level = popups.LevelOf(this) + 1;
        var content = PopupContent.Make(Item.Popup!, _ribbon.Host, level);
        _list = Item.Editable ? content.List : null;
        popups.Open(content, this, Frame, level, focus: focus && !Item.Editable, closed: () => _list = null, padding: content.EdgeRoom);
    }

    protected override void OnGotKeyboardFocus(KeyboardFocusChangedEventArgs e)
    {
        base.OnGotKeyboardFocus(e);
        InvalidateVisual();
        // arriving with the keyboard: straight into the text, unless there is only a list
        if (ReferenceEquals(e.NewFocus, this) && (Item.Editable || Item.Kind == RibbonKind.Spin)) Edit();
    }

    protected override void OnLostKeyboardFocus(KeyboardFocusChangedEventArgs e)
    {
        base.OnLostKeyboardFocus(e);
        InvalidateVisual();
    }

    protected override void OnKeyDown(KeyEventArgs e)
    {
        base.OnKeyDown(e);
        if (e.Handled || Item.Editable || !HasList || e.Key is not (Key.Enter or Key.Space or Key.Down or Key.F4)) return;
        e.Handled = true;
        ToggleList();
    }

    protected override AutomationPeer OnCreateAutomationPeer() => new Peer(this);

    /// <summary>An edit field with a value for screen readers.</summary>
    private sealed class Peer(FieldView owner) : FrameworkElementAutomationPeer(owner), IValueProvider
    {
        private FieldView El => (FieldView)Owner;

        protected override AutomationControlType GetAutomationControlTypeCore() => El.Item.Kind == RibbonKind.Spin ? AutomationControlType.Spinner : AutomationControlType.ComboBox;
        protected override string GetNameCore() => El._label;
        protected override string GetClassNameCore() => nameof(FieldView);
        public override object? GetPattern(PatternInterface patternInterface) => patternInterface == PatternInterface.Value ? this : base.GetPattern(patternInterface);
        public bool IsReadOnly => !El.IsEnabled || !El.Item.Editable && El.Item.Kind != RibbonKind.Spin;
        public string Value => El.Shown;

        public void SetValue(string value)
        {
            if (IsReadOnly) throw new InvalidOperationException();
            El.Edit();
            El._box!.Text = value;
            El._changed = true;
            El.Take(giveFocusBack: true);
        }
    }
}

/// <summary>The strip of previews inside the ribbon with arrows to page and a button that opens all of them.</summary>
internal sealed class GalleryView : FrameworkElement, IItemView
{
    private readonly RibbonView _ribbon;
    private readonly List<ChoiceCell> _cells = [];
    private readonly StripButton _up, _down, _more;
    private IReadOnlyList<RibbonChoice> _choices;
    private RibbonState _state;
    private int _row, _columns;

    public GalleryView(RibbonItem item, RibbonView ribbon)
    {
        (Item, _ribbon) = (item, ribbon);
        _choices = ribbon.Commands.Choices(item.Id);
        _state = ribbon.Commands.State(item.Id);
        _up = new StripButton(ribbon.Labels["gallery.up"], -1, () => Page(-1));
        _down = new StripButton(ribbon.Labels["gallery.down"], 1, () => Page(1));
        _more = new StripButton(ribbon.Labels["gallery.more"], 0, OpenAll);
        foreach (var b in new[] { _up, _down, _more })
        {
            AddVisualChild(b);
        }
        ClipToBounds = true;
    }

    public RibbonItem Item { get; }

    protected override int VisualChildrenCount => _cells.Count + 3;

    protected override Visual GetVisualChild(int index) => index < _cells.Count ? _cells[index] : (index - _cells.Count) switch { 0 => _up, 1 => _down, _ => _more };

    private int Rows => _columns == 0 ? 0 : (_choices.Count + _columns - 1) / _columns;

    public void Refresh()
    {
        var choices = _ribbon.Commands.Choices(Item.Id);
        var s = _ribbon.Commands.State(Item.Id);
        var same = ReferenceEquals(choices, _choices) || choices.SequenceEqual(_choices);
        if (same && s == _state) return;
        var moved = !Equals(s.Value, _state.Value);
        (_choices, _state) = (choices, s);
        if (moved) ShowMarked();
        if (same && !moved) Mark();
        else Fill();
    }

    private void ShowMarked()
    {
        if (_columns == 0) return;
        for (var i = 0; i < _choices.Count; i++)
            if (Equals(_choices[i].Value, _state.Value)) _row = i / _columns;
    }

    private void Mark()
    {
        foreach (var c in _cells)
        {
            c.IsMarked = Equals(c.Value, _state.Value);
            c.IsEnabled = _state.Enabled;
        }
    }

    private void Page(int by)
    {
        _row = Math.Clamp(_row + by, 0, Math.Max(0, Rows - 1));
        Fill();
        foreach (var c in _cells) OfficeMotion.Appear(c, by * 10, 1, 180);
    }

    private void Fill()
    {
        foreach (var c in _cells)
        {
            RemoveVisualChild(c);
        }
        _cells.Clear();
        _row = Math.Clamp(_row, 0, Math.Max(0, Rows - 1));
        foreach (var choice in _choices.Skip(_row * _columns).Take(_columns))
        {
            var cell = new ChoiceCell(_ribbon.Host, Item.Id, choice.Value, choice.Label, Item.Labels, (dc, box, skin, scale) => CellGrid.DrawChoice(dc, choice, box, skin, scale)) { InRibbon = true };
            _cells.Add(cell);
            AddVisualChild(cell);
        }
        Mark();
        _up.IsEnabled = _row > 0;
        _down.IsEnabled = _row < Rows - 1;
        _more.IsEnabled = _state.Enabled;
        InvalidateMeasure();
        InvalidateArrange();
    }

    protected override Size MeasureOverride(Size availableSize)
    {
        var columns = Math.Max(1, (int)((availableSize.Width - GroupLayout.GalleryStrip - 3) / Item.Width));
        if (columns != _columns)
        {
            _columns = columns;
            ShowMarked();
            Fill();
        }
        foreach (var c in _cells) c.Measure(new Size(Item.Width, GroupLayout.ContentHeight - 4));
        foreach (var b in new[] { _up, _down, _more }) b.Measure(new Size(GroupLayout.GalleryStrip, 22));
        return availableSize;
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        // cells share what is left over, so the strip always ends at the buttons
        var cell = Math.Floor((finalSize.Width - GroupLayout.GalleryStrip - 3) / Math.Max(1, _columns));
        for (var i = 0; i < _cells.Count; i++) _cells[i].Arrange(new Rect(2 + i * cell, 2, cell, finalSize.Height - 4));
        double x = finalSize.Width - GroupLayout.GalleryStrip, h = finalSize.Height / 3;
        _up.Arrange(new Rect(x, 0, GroupLayout.GalleryStrip, h));
        _down.Arrange(new Rect(x, h, GroupLayout.GalleryStrip, h));
        _more.Arrange(new Rect(x, 2 * h, GroupLayout.GalleryStrip, h));
        return finalSize;
    }

    protected override void OnRender(DrawingContext dc)
    {
        var skin = Skin.Of(this);
        dc.DrawRoundedRectangle(null, skin.Pen(skin.Border, 1), new Rect(0.5, 0.5, ActualWidth - 1, ActualHeight - 1), 8, 8);
        dc.DrawRectangle(skin.Border, null, new Rect(TextScale.Of(this).Snap(ActualWidth - GroupLayout.GalleryStrip - 1), 1, 1, ActualHeight - 2));
    }

    internal void OpenAll()
    {
        var popups = _ribbon.Host.Popups;
        var level = popups.LevelOf(this) + 1;
        if (popups.JustClosed(_more)) return;
        _ribbon.Host.Open(Item.Popup!, _more, new Rect(GroupLayout.GalleryStrip - ActualWidth, -2 * _more.ActualHeight, ActualWidth, ActualHeight), level, closed: _ribbon.Refresh);
    }

    /// <summary>Up, down, more: the three small buttons at the strip's end.</summary>
    private sealed class StripButton : PressElement
    {
        private readonly int _way;
        private readonly Action _run;

        public StripButton(string label, int way, Action run)
        {
            Label = label;
            (_way, _run) = (way, run);
        }

        protected override bool Expands => _way == 0;

        protected override bool ActsOnDown(int part) => _way == 0;

        protected override void Press(int part) => _run();

        protected override void OnRender(DrawingContext dc)
        {
            var (skin, scale) = (Skin, Scale);
            dc.DrawRectangle(Brushes.Transparent, null, new Rect(RenderSize));
            if (!IsEnabled) dc.PushOpacity(0.36);
            if (IsOver || IsOpen) dc.DrawRoundedRectangle(DownPart >= 0 || IsOpen ? skin.Pressed : skin.Hover, null, new Rect(2, 2, ActualWidth - 4, ActualHeight - 4), 4, 4);
            double x = ActualWidth / 2, y = ActualHeight / 2 + (_way == 0 ? 1.5 : 0.5);
            var brush = IsOver ? skin.Text : skin.Dim;
            if (_way == 0) dc.DrawLine(skin.Pen(brush, 1.2), new Point(x - 3, y - 4), new Point(x + 3, y - 4));
            if (_way >= 0) DrawChevron(dc, skin, brush, new Point(x, y), scale);
            else
            {
                dc.PushTransform(new RotateTransform(180, x, y));
                DrawChevron(dc, skin, brush, new Point(x, y), scale);
                dc.Pop();
            }
            if (!IsEnabled) dc.Pop();
            DrawFocus(dc, new Rect(RenderSize), 4);
        }
    }

    protected override AutomationPeer OnCreateAutomationPeer() => new NamedPeer(this, AutomationControlType.List, _ribbon.Labels[Item.Id]);
}
