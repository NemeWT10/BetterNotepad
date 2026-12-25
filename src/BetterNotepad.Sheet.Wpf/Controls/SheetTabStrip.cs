using System.Globalization;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Automation.Provider;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Sheet.Wpf.Drawing;

namespace BetterNotepad.Sheet.Wpf.Controls;

/// <summary>
/// The sheet tabs under the grid, drawn directly: click to change, double click to rename in place, drag to move, a button for a new
/// sheet, arrows when they do not all fit. Hidden sheets are not shown; the menu brings them back.
/// </summary>
internal sealed class SheetTabStrip : Panel
{
    private const double PadX = 13, ArrowWidth = 24, AddWidth = 30, Text = 12.5;

    private sealed record Tab(Worksheet Sheet, FormattedTextOf Label, double Left, double Width)
    {
        public double Right => Left + Width;
    }

    /// <summary>A label with its width, made once per look.</summary>
    private readonly record struct FormattedTextOf(string Text, double Width);

    private readonly SheetLabels _l;
    private readonly Func<bool> _animated;
    private readonly TextBox _rename;
    private readonly List<Tab> _tabs = [];
    private Workbook? _book;
    private Worksheet? _active, _renaming, _dragged;
    private double _scroll, _content;
    private int _hover = -1;
    /// <summary>What the keyboard is on: a tab, behind the last one the button for a new sheet, -1 = it is elsewhere.</summary>
    private int _at = -1;
    private Point _dragStart;
    private int _dropAt = -1;
    private (double From, long Start)? _slide;

    public SheetTabStrip(SheetLabels labels, Func<bool> animated)
    {
        (_l, _animated) = (labels, animated);
        ClipToBounds = true;
        Background = Brushes.Transparent;
        (Focusable, FocusVisualStyle) = (true, null); // it shows itself where the keyboard is
        KeyboardNavigation.SetIsTabStop(this, false);
        Skin.Follow(this);
        _rename = new TextBox { Visibility = Visibility.Collapsed, BorderThickness = default, Padding = default, FontFamily = Kit.Ui, FontSize = Text, FontWeight = FontWeights.SemiBold,
            MaxLength = 31, Template = Kit.FieldTemplate };
        _rename.SetResourceReference(Control.BackgroundProperty, "Brush.Bg");
        _rename.SetResourceReference(Control.ForegroundProperty, "Brush.Text");
        _rename.SetResourceReference(System.Windows.Controls.Primitives.TextBoxBase.CaretBrushProperty, "Brush.Accent");
        _rename.SetResourceReference(System.Windows.Controls.Primitives.TextBoxBase.SelectionBrushProperty, "Brush.Accent");
        _rename.LostKeyboardFocus += (_, _) => EndRename(true);
        _rename.PreviewKeyDown += (_, e) =>
        {
            if (e.Key is not (Key.Enter or Key.Escape or Key.Tab)) return;
            e.Handled = true;
            EndRename(e.Key != Key.Escape);
            Left?.Invoke();
        };
        _rename.TextChanged += (_, _) => InvalidateArrange();
        InternalChildren.Add(_rename);
    }

    public bool IsReadOnly { get; set; }

    public event Action<Worksheet>? Chosen;
    public event Action? AddRequested;
    public event Action<Worksheet, string>? Renamed;
    /// <summary>A tab was dropped: the sheet, and the one it should stand before (null = at the end).</summary>
    public event Action<Worksheet, Worksheet?>? Moved;
    /// <summary>Right click on a tab (null: beside the tabs), or the menu key: then with the place of the tab.</summary>
    public event Action<Worksheet?, Rect?>? MenuRequested;
    /// <summary>The keyboard goes back to the sheet.</summary>
    public event Action? Left;

    /// <summary>Tabs that do not fit are reached with arrows.</summary>
    private bool Overflows => _content + AddWidth > ActualWidth;

    private double Start => Overflows ? 2 * ArrowWidth : 6;

    private double Room => Math.Max(0, ActualWidth - Start - AddWidth);

    public void Update(Workbook? book, Worksheet? active)
    {
        var turned = !ReferenceEquals(_active, active);
        var before = _tabs.FirstOrDefault(t => ReferenceEquals(t.Sheet, _active));
        (_book, _active) = (book, active);
        Build();
        if (turned && active is not null) BringIntoView(active);
        if (turned && before is not null && _tabs.Any(t => ReferenceEquals(t.Sheet, active)) && _animated() && IsLoaded)
        {
            if (_slide is null) CompositionTarget.Rendering += Slide;
            _slide = (before.Left, System.Diagnostics.Stopwatch.GetTimestamp());
        }
        InvalidateVisual();
    }

    private void Slide(object? sender, EventArgs e)
    {
        if (_slide is { } s && System.Diagnostics.Stopwatch.GetElapsedTime(s.Start).TotalMilliseconds >= 160 || !IsVisible)
        {
            _slide = null;
            CompositionTarget.Rendering -= Slide;
        }
        InvalidateVisual();
    }

    private void Build()
    {
        _tabs.Clear();
        double x = 0;
        var scale = TextScale.Of(this);
        foreach (var s in _book?.Sheets ?? [])
        {
            if (s.Visibility != SheetVisibility.Visible) continue;
            // measured semi-bold, so a tab keeps its width when it is chosen
            var w = Math.Max(Txt.Width(s.Name, Text, scale, semi: true), 14) + 2 * PadX;
            _tabs.Add(new Tab(s, new FormattedTextOf(s.Name, w), x, w));
            x += w + 2;
        }
        _content = x;
        ClampScroll();
    }

    private void ClampScroll() => _scroll = Overflows ? Math.Clamp(_scroll, 0, Math.Max(0, _content - Room)) : 0;

    public void BringIntoView(Worksheet sheet)
    {
        if (_tabs.Find(t => ReferenceEquals(t.Sheet, sheet)) is not { } tab || Room <= 0) return;
        if (tab.Left < _scroll) _scroll = tab.Left;
        else if (tab.Right > _scroll + Room) _scroll = tab.Right - Room;
        ClampScroll();
        InvalidateVisual();
    }

    protected override Size MeasureOverride(Size available)
    {
        _rename.Measure(new Size(400, 24));
        return new Size(double.IsInfinity(available.Width) ? _content + AddWidth : Math.Min(available.Width, 100), 30);
    }

    protected override Size ArrangeOverride(Size final)
    {
        ClampScroll();
        if (_renaming is not null && _tabs.Find(t => ReferenceEquals(t.Sheet, _renaming)) is { } tab)
        {
            var w = Math.Max(tab.Width - 2 * PadX + 16, Txt.Width(_rename.Text, Text, TextScale.Of(this), semi: true) + 18);
            _rename.Arrange(new Rect(Start + tab.Left - _scroll + PadX - 8, 4, w, 21));
        }
        else _rename.Arrange(new Rect(0, 0, 0, 0));
        return final;
    }

    protected override void OnRenderSizeChanged(SizeChangedInfo info)
    {
        base.OnRenderSizeChanged(info);
        if (_active is not null) BringIntoView(_active);
    }

    protected override void OnRender(DrawingContext dc)
    {
        var skin = Skin.Of(this);
        var scale = TextScale.Of(this);
        double w = ActualWidth, h = ActualHeight, mid = h / 2;
        dc.DrawRectangle(Brushes.Transparent, null, new Rect(0, 0, w, h));
        if (_book is null) return;
        dc.PushClip(new RectangleGeometry(new Rect(Start, 0, Room + 1, h)));
        var active = _tabs.Find(t => ReferenceEquals(t.Sheet, _active));
        for (var i = 0; i < _tabs.Count; i++)
        {
            var t = _tabs[i];
            double x = Start + t.Left - _scroll;
            if (x > w || x + t.Width < Start) continue;
            var isActive = ReferenceEquals(t, active);
            var plate = new Rect(scale.Snap(x), 3, Math.Round(t.Width), h - 6);
            var color = t.Sheet.TabColor.IsSet ? _book.Palette.Resolve(t.Sheet.TabColor) : null;
            if (isActive) dc.DrawRoundedRectangle(skin.Surface, skin.Pen(skin.Border, 1), new Rect(plate.X + 0.5, plate.Y + 0.5, plate.Width - 1, plate.Height - 1), 6, 6);
            else if (i == _hover) dc.DrawRoundedRectangle(skin.Hover, null, plate, 6, 6);
            if (color is { } c)
            {
                // the tab's own color: a soft plate, or a line under the chosen one
                var brush = Ink.Brush(c);
                dc.PushOpacity(isActive ? 0.16 : 0.32);
                dc.DrawRoundedRectangle(brush, null, plate, 6, 6);
                dc.Pop();
                if (!isActive) dc.DrawRoundedRectangle(brush, null, new Rect(plate.X + PadX, plate.Bottom - 3, Math.Max(4, plate.Width - 2 * PadX), 2), 1, 1);
            }
            if (i == _at) dc.DrawRoundedRectangle(null, skin.Pen(skin.Accent, 1.5), new Rect(plate.X + 1, plate.Y + 0.5, plate.Width - 2, plate.Height - 1), 6, 6);
            if (ReferenceEquals(t.Sheet, _renaming)) continue;
            var label = Txt.Make(t.Sheet.Name, Text, isActive ? skin.Text : skin.Dim, scale, semi: isActive);
            Txt.Line(dc, label, x + (t.Width - label.Width) / 2, mid - 0.5, scale);
        }
        if (active is not null)
        {
            // the line under the chosen tab glides to it
            var left = active.Left;
            if (_slide is { } s)
            {
                var p = 1 - Math.Pow(1 - Math.Clamp(System.Diagnostics.Stopwatch.GetElapsedTime(s.Start).TotalMilliseconds / 160, 0, 1), 3);
                left = s.From + (left - s.From) * p;
            }
            var lineBrush = active.Sheet.TabColor.IsSet && _book.Palette.Resolve(active.Sheet.TabColor) is { } own ? Ink.Brush(own) : skin.Accent;
            dc.DrawRoundedRectangle(lineBrush, null, new Rect(scale.Snap(Start + left - _scroll + PadX), h - 6, Math.Max(4, active.Width - 2 * PadX), 2), 1, 1);
        }
        if (_dropAt >= 0)
        {
            var at = Start - _scroll + (_dropAt < _tabs.Count ? _tabs[_dropAt].Left : _content) - 1;
            dc.DrawRoundedRectangle(skin.Accent, null, new Rect(scale.Snap(at) - 1, 4, 2, h - 8), 1, 1);
        }
        dc.Pop();
        if (Overflows)
        {
            Arrow(new Rect(0, 0, ArrowWidth, h), false, _scroll > 0.5, _hover == -2);
            Arrow(new Rect(ArrowWidth, 0, ArrowWidth, h), true, _scroll < _content - Room - 0.5, _hover == -3);
        }
        if (!IsReadOnly)
        {
            var a = AddRect;
            if (_hover == -4) dc.DrawRoundedRectangle(skin.Hover, null, new Rect(a.X + 2, 4, a.Width - 4, h - 8), 5, 5);
            if (_at == _tabs.Count) dc.DrawRoundedRectangle(null, skin.Pen(skin.Accent, 1.5), new Rect(a.X + 2.5, 4, a.Width - 5, h - 8), 5, 5);
            var pen = skin.Pen(skin.Dim, 1.4);
            double cx = scale.Snap(a.X + a.Width / 2) + 0.5, cy = scale.Snap(mid) + 0.5;
            dc.DrawLine(pen, new Point(cx - 4.5, cy), new Point(cx + 4.5, cy));
            dc.DrawLine(pen, new Point(cx, cy - 4.5), new Point(cx, cy + 4.5));
        }

        void Arrow(Rect r, bool right, bool can, bool hover)
        {
            if (hover && can) dc.DrawRoundedRectangle(skin.Hover, null, new Rect(r.X + 2, 4, r.Width - 4, h - 8), 5, 5);
            if (!can) dc.PushOpacity(0.35);
            double cx = r.X + r.Width / 2, d = right ? 1 : -1;
            var g = new StreamGeometry();
            using (var c = g.Open())
            {
                c.BeginFigure(new Point(cx - 2 * d, mid - 4), false, false);
                c.LineTo(new Point(cx + 2 * d, mid), true, true);
                c.LineTo(new Point(cx - 2 * d, mid + 4), true, true);
            }
            g.Freeze();
            dc.DrawGeometry(null, skin.Pen(skin.Dim, 1.4), g);
            if (!can) dc.Pop();
        }
    }

    private Rect AddRect => new(Math.Min(ActualWidth - AddWidth, Start + _content - _scroll), 0, AddWidth, ActualHeight);

    /// <summary>≥ 0 a tab, -1 nothing, -2 / -3 the arrows, -4 the new sheet button.</summary>
    private int HitTest(Point p)
    {
        if (Overflows && p.X < 2 * ArrowWidth) return p.X < ArrowWidth ? -2 : -3;
        if (!IsReadOnly && AddRect.Contains(p)) return -4;
        if (p.X < Start || p.X > Start + Room) return -1;
        var x = p.X - Start + _scroll;
        return _tabs.FindIndex(t => x >= t.Left && x < t.Right);
    }

    protected override void OnMouseMove(MouseEventArgs e)
    {
        var p = e.GetPosition(this);
        if (_dragged is not null && e.LeftButton == MouseButtonState.Pressed)
        {
            if (_dropAt < 0 && Math.Abs(p.X - _dragStart.X) < 6) return;
            var x = p.X - Start + _scroll;
            var at = _tabs.FindIndex(t => x < t.Left + t.Width / 2);
            _dropAt = at < 0 ? _tabs.Count : at;
            // held at an end the strip moves on
            if (Overflows && p.X < Start + 10) _scroll -= 12;
            if (Overflows && p.X > Start + Room - 10) _scroll += 12;
            ClampScroll();
            Cursor = Cursors.SizeWE;
            InvalidateVisual();
            return;
        }
        var hover = HitTest(p);
        if (hover == _hover) return;
        _hover = hover;
        ToolTip = hover switch { -2 => _l["prevSheets"], -3 => _l["nextSheets"], -4 => _l["addSheet"], _ => null };
        InvalidateVisual();
    }

    protected override void OnMouseLeave(MouseEventArgs e)
    {
        _hover = -1;
        InvalidateVisual();
    }

    protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
    {
        e.Handled = true;
        var p = e.GetPosition(this);
        var hit = HitTest(p);
        EndRename(true);
        switch (hit)
        {
            case -2 or -3:
                _scroll += (hit == -2 ? -1 : 1) * Math.Max(80, Room * 0.6);
                ClampScroll();
                InvalidateVisual();
                return;
            case -4: AddRequested?.Invoke(); return;
            case < 0: return;
        }
        var sheet = _tabs[hit].Sheet;
        if (e.ClickCount == 2 && !IsReadOnly)
        {
            BeginRename(sheet);
            return;
        }
        Chosen?.Invoke(sheet);
        if (IsReadOnly) return;
        _dragged = sheet;
        _dragStart = p;
        CaptureMouse();
    }

    protected override void OnMouseLeftButtonUp(MouseButtonEventArgs e) => EndDrag(true);

    protected override void OnLostMouseCapture(MouseEventArgs e) => EndDrag(false);

    private void EndDrag(bool commit)
    {
        if (_dragged is not { } s) return;
        var at = _dropAt;
        _dragged = null;
        _dropAt = -1;
        ClearValue(CursorProperty);
        if (IsMouseCaptured) ReleaseMouseCapture();
        InvalidateVisual();
        var own = _tabs.FindIndex(t => ReferenceEquals(t.Sheet, s));
        if (commit && at >= 0 && at != own && at != own + 1) Moved?.Invoke(s, at < _tabs.Count ? _tabs[at].Sheet : null);
    }

    protected override void OnMouseRightButtonUp(MouseButtonEventArgs e)
    {
        e.Handled = true;
        EndRename(true);
        var hit = HitTest(e.GetPosition(this));
        MenuRequested?.Invoke(hit >= 0 ? _tabs[hit].Sheet : null, null);
    }

    protected override void OnMouseWheel(MouseWheelEventArgs e)
    {
        if (!Overflows) return;
        e.Handled = true;
        _scroll -= e.Delta / 120.0 * 60;
        ClampScroll();
        InvalidateVisual();
    }

    // ───────────── keyboard ─────────────

    /// <summary>The keyboard comes in, onto the tab in front.</summary>
    public void Enter()
    {
        _at = Math.Max(0, _tabs.FindIndex(t => ReferenceEquals(t.Sheet, _active)));
        Focus();
        InvalidateVisual();
    }

    protected override void OnGotKeyboardFocus(KeyboardFocusChangedEventArgs e)
    {
        base.OnGotKeyboardFocus(e);
        if (ReferenceEquals(e.NewFocus, this) && _at < 0) Enter();
    }

    protected override void OnLostKeyboardFocus(KeyboardFocusChangedEventArgs e)
    {
        base.OnLostKeyboardFocus(e);
        if (!ReferenceEquals(e.OldFocus, this)) return;
        _at = -1;
        InvalidateVisual();
    }

    protected override void OnKeyDown(KeyEventArgs e)
    {
        base.OnKeyDown(e);
        if (!e.Handled && ReferenceEquals(Keyboard.FocusedElement, this)) e.Handled = Press(e.Key == Key.System ? e.SystemKey : e.Key, Keyboard.Modifiers.HasFlag(ModifierKeys.Shift));
    }

    /// <summary>Left and right walk along the tabs, Enter chooses, F2 renames, the menu key opens the menu, Esc goes back to the sheet.</summary>
    internal bool Press(Key key, bool shift = false)
    {
        var tab = _at >= 0 && _at < _tabs.Count ? _tabs[_at] : null;
        switch (key)
        {
            case Key.Left: Walk(_at - 1); return true;
            case Key.Right: Walk(_at + 1); return true;
            case Key.Home: Walk(0); return true;
            case Key.End: Walk(_tabs.Count - 1); return true;
            case Key.Enter or Key.Space:
                if (tab is not null) Chosen?.Invoke(tab.Sheet);
                else
                {
                    AddRequested?.Invoke();
                    Left?.Invoke();
                }
                return true;
            case Key.F2 when tab is not null: BeginRename(tab.Sheet); return true;
            case Key.Apps or Key.F10 when key == Key.Apps || shift:
                MenuRequested?.Invoke(tab?.Sheet, tab is null ? AddRect : new Rect(Start + tab.Left - _scroll, 0, tab.Width, ActualHeight));
                return true;
            case Key.Escape or Key.F6: Left?.Invoke(); return true;
            default: return false;
        }
    }

    private void Walk(int to)
    {
        _at = Math.Clamp(to, 0, IsReadOnly ? _tabs.Count - 1 : _tabs.Count);
        if (_at < _tabs.Count) BringIntoView(_tabs[_at].Sheet);
        InvalidateVisual();
        if (UIElementAutomationPeer.FromElement(this)?.GetChildren() is { } all && _at < all.Count) all[_at].RaiseAutomationEvent(AutomationEvents.AutomationFocusChanged);
    }

    /// <summary>The tab the keyboard is on (tests).</summary>
    internal string? KeyboardTab => _at < 0 ? null : _at < _tabs.Count ? _tabs[_at].Sheet.Name : "+";

    public void BeginRename(Worksheet sheet)
    {
        if (IsReadOnly || _tabs.All(t => !ReferenceEquals(t.Sheet, sheet))) return;
        BringIntoView(sheet);
        _renaming = sheet;
        _rename.Text = sheet.Name;
        _rename.Visibility = Visibility.Visible;
        InvalidateArrange();
        InvalidateVisual();
        _rename.Focus();
        _rename.SelectAll();
    }

    private void EndRename(bool commit)
    {
        if (_renaming is not { } s) return;
        _renaming = null;
        var name = _rename.Text.Trim();
        _rename.Visibility = Visibility.Collapsed;
        InvalidateVisual();
        if (commit && name.Length > 0 && name != s.Name) Renamed?.Invoke(s, name);
    }

    protected override AutomationPeer OnCreateAutomationPeer() => new Peer(this);

    /// <summary>The strip as a tab control: each sheet a tab that can be chosen.</summary>
    private sealed class Peer(SheetTabStrip strip) : FrameworkElementAutomationPeer(strip)
    {
        protected override AutomationControlType GetAutomationControlTypeCore() => AutomationControlType.Tab;
        protected override string GetClassNameCore() => nameof(SheetTabStrip);
        protected override string GetNameCore() => strip._active?.Name ?? "";
        protected override List<AutomationPeer> GetChildrenCore() => [.. strip._tabs.Select(t => new TabPeer(strip, t.Sheet))];
    }

    private sealed class TabPeer(SheetTabStrip strip, Worksheet sheet) : AutomationPeer, ISelectionItemProvider
    {
        private Rect Place => strip._tabs.Find(t => ReferenceEquals(t.Sheet, sheet)) is { } t && PresentationSource.FromVisual(strip) is not null
            ? new Rect(strip.PointToScreen(new Point(strip.Start + t.Left - strip._scroll, 0)), strip.PointToScreen(new Point(strip.Start + t.Right - strip._scroll, strip.ActualHeight))) : Rect.Empty;

        public override object? GetPattern(PatternInterface p) => p == PatternInterface.SelectionItem ? this : null;
        protected override AutomationControlType GetAutomationControlTypeCore() => AutomationControlType.TabItem;
        protected override string GetNameCore() => sheet.Name;
        protected override string GetClassNameCore() => "SheetTab";
        protected override string GetAutomationIdCore() => "Sheet" + sheet.Index.ToString(CultureInfo.InvariantCulture);
        protected override Rect GetBoundingRectangleCore() => Place;
        protected override Point GetClickablePointCore() => Place is { IsEmpty: false } r ? new Point(r.X + r.Width / 2, r.Y + r.Height / 2) : default;
        protected override List<AutomationPeer>? GetChildrenCore() => null;
        protected override string GetAcceleratorKeyCore() => "";
        protected override string GetAccessKeyCore() => "";
        protected override string GetHelpTextCore() => "";
        protected override string GetItemStatusCore() => "";
        protected override string GetItemTypeCore() => "";
        protected override AutomationPeer? GetLabeledByCore() => null;
        protected override AutomationOrientation GetOrientationCore() => AutomationOrientation.None;
        protected override bool HasKeyboardFocusCore() => strip._at >= 0 && strip._at < strip._tabs.Count && ReferenceEquals(strip._tabs[strip._at].Sheet, sheet);
        protected override bool IsContentElementCore() => true;
        protected override bool IsControlElementCore() => true;
        protected override bool IsEnabledCore() => true;
        protected override bool IsKeyboardFocusableCore() => true;
        protected override bool IsOffscreenCore() => Place.IsEmpty;
        protected override bool IsPasswordCore() => false;
        protected override bool IsRequiredForFormCore() => false;
        protected override void SetFocusCore()
        {
            strip.Focus();
            strip.Walk(strip._tabs.FindIndex(t => ReferenceEquals(t.Sheet, sheet)));
        }

        public bool IsSelected => ReferenceEquals(strip._active, sheet);
        public IRawElementProviderSimple SelectionContainer => ProviderFromPeer(UIElementAutomationPeer.FromElement(strip)!);
        public void Select() => strip.Chosen?.Invoke(sheet);
        public void AddToSelection() => Select();
        public void RemoveFromSelection() { }
    }
}
