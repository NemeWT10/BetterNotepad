using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Input;
using System.Windows.Media;

namespace BetterNotepad.Office.Wpf.Controls;

/// <summary>The app's slim scroll bar (a pill that grows under the pointer) for the self-drawn lists.</summary>
internal sealed class SlimScroll : FrameworkElement
{
    private double _grab = double.NaN;

    public double Extent { get; private set; }
    public double Viewport { get; private set; }
    public double Offset { get; private set; }

    public event Action? Scrolled;

    public SlimScroll()
    {
        Width = 14;
        HorizontalAlignment = HorizontalAlignment.Right;
    }

    private double Range => Math.Max(0, Extent - Viewport);

    private (double Top, double Length) Thumb
    {
        get
        {
            var length = Math.Min(ActualHeight, Math.Max(28, ActualHeight * Viewport / Math.Max(1, Extent)));
            return ((ActualHeight - length) * (Range > 0 ? Offset / Range : 0), length);
        }
    }

    public void Set(double extent, double viewport)
    {
        if (extent == Extent && viewport == Viewport) return;
        (Extent, Viewport) = (extent, viewport);
        Offset = Math.Clamp(Offset, 0, Range);
        Visibility = Range > 0.5 ? Visibility.Visible : Visibility.Collapsed;
        InvalidateVisual();
    }

    public void ScrollTo(double offset)
    {
        offset = Math.Round(Math.Clamp(offset, 0, Range));
        if (offset == Offset) return;
        Offset = offset;
        InvalidateVisual();
        Scrolled?.Invoke();
    }

    /// <summary>Scrolls just enough to show a range.</summary>
    public void Reveal(double top, double bottom)
    {
        if (top < Offset) ScrollTo(top);
        else if (bottom > Offset + Viewport) ScrollTo(bottom - Viewport);
    }

    protected override HitTestResult HitTestCore(PointHitTestParameters hitTestParameters) => new PointHitTestResult(this, hitTestParameters.HitPoint);

    protected override void OnRender(DrawingContext dc)
    {
        if (Range <= 0) return;
        var wide = IsMouseOver || !double.IsNaN(_grab);
        var (top, length) = Thumb;
        double w = wide ? 9 : 5;
        dc.PushOpacity(wide ? 0.9 : 0.7);
        dc.DrawRoundedRectangle(wide ? Skin.Of(this).Dim : Skin.Of(this).Faint, null, new Rect(ActualWidth - w - 2, top + 2, w, Math.Max(4, length - 4)), w / 2, w / 2);
        dc.Pop();
    }

    protected override void OnMouseEnter(MouseEventArgs e) => InvalidateVisual();

    protected override void OnMouseLeave(MouseEventArgs e) => InvalidateVisual();

    protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
    {
        e.Handled = true;
        var y = e.GetPosition(this).Y;
        var (top, length) = Thumb;
        if (y < top || y > top + length)
        {
            ScrollTo(Offset + (y < top ? -1 : 1) * Viewport * 0.9);
            return;
        }
        _grab = y - top;
        CaptureMouse();
    }

    protected override void OnMouseMove(MouseEventArgs e)
    {
        if (double.IsNaN(_grab)) return;
        var free = ActualHeight - Thumb.Length;
        if (free > 0) ScrollTo((e.GetPosition(this).Y - _grab) / free * Range);
    }

    protected override void OnMouseLeftButtonUp(MouseButtonEventArgs e) => ReleaseMouseCapture();

    protected override void OnLostMouseCapture(MouseEventArgs e)
    {
        _grab = double.NaN;
        InvalidateVisual();
    }
}

/// <summary>Shows a tall child in a limited height.</summary>
internal sealed class ScrollBox : FrameworkElement, IFocusTarget
{
    private readonly FrameworkElement _child;
    private readonly double _maxHeight;
    private readonly SlimScroll _bar = new();

    public ScrollBox(FrameworkElement child, double maxHeight)
    {
        (_child, _maxHeight) = (child, maxHeight);
        ClipToBounds = true;
        AddVisualChild(child);
        AddVisualChild(_bar);
        _bar.Scrolled += InvalidateArrange;
        AddHandler(Keyboard.GotKeyboardFocusEvent, new KeyboardFocusChangedEventHandler(OnFocusInside), true);
    }

    protected override int VisualChildrenCount => 2;

    protected override Visual GetVisualChild(int index) => index == 0 ? _child : _bar;

    protected override Size MeasureOverride(Size availableSize)
    {
        _child.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
        var size = _child.DesiredSize;
        var h = Math.Min(size.Height, _maxHeight);
        _bar.Set(size.Height, h);
        _bar.Measure(new Size(14, h));
        return new Size(size.Width + (size.Height > h ? 12 : 0), h);
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        _child.Arrange(new Rect(0, -_bar.Offset, _child.DesiredSize.Width, _child.DesiredSize.Height));
        _bar.Arrange(new Rect(finalSize.Width - 14, 0, 14, finalSize.Height));
        return finalSize;
    }

    protected override void OnMouseWheel(MouseWheelEventArgs e)
    {
        e.Handled = true;
        _bar.ScrollTo(_bar.Offset - e.Delta * 0.6);
    }

    private void OnFocusInside(object sender, KeyboardFocusChangedEventArgs e)
    {
        // a hovered cell takes the focus too; it is in view already, at least partly, and must not move under the pointer
        if (e.NewFocus is not FrameworkElement el || el.IsMouseOver || !_child.IsAncestorOf(el)) return;
        var box = el.TransformToAncestor(_child).TransformBounds(new Rect(el.RenderSize));
        _bar.Reveal(box.Top - 4, box.Bottom + 4);
    }

    public void TakeFocus()
    {
        FrameworkElement? first = null, marked = null;
        Look(_child);
        (marked ?? first)?.Focus();

        void Look(DependencyObject d)
        {
            for (var i = 0; i < VisualTreeHelper.GetChildrenCount(d) && marked is null; i++)
            {
                if (VisualTreeHelper.GetChild(d, i) is not FrameworkElement c) continue;
                if (c is { Focusable: true, IsEnabled: true })
                {
                    first ??= c;
                    if (c is ChoiceCell { IsMarked: true }) marked = c;
                }
                else Look(c);
            }
        }
    }
}

/// <summary>
/// A list that draws only the rows in view: fonts, sizes, functions. Can have the keyboard itself, or be steered by the text field it belongs to.
/// </summary>
internal abstract class VirtualRows : FrameworkElement, IFocusTarget
{
    private readonly SlimScroll _bar = new();
    private int _current = -1;
    private bool _follow;

    protected VirtualRows()
    {
        Focusable = true;
        FocusVisualStyle = null;
        ClipToBounds = true;
        Cursor = Cursors.Hand;
        AddVisualChild(_bar);
        _bar.Scrolled += InvalidateVisual;
        _bar.Cursor = Cursors.Arrow;
    }

    protected virtual double RowHeight => 30;
    protected virtual double MaxHeightOfList => 390;
    protected abstract double ListWidth { get; }
    protected abstract int Count { get; }

    /// <summary>Row that is the value now; -1 = none.</summary>
    protected virtual int Marked => -1;

    protected virtual bool IsHeading(int row) => false;

    protected abstract string NameOf(int row);

    protected abstract void DrawRow(DrawingContext dc, int row, Rect box, Skin skin, TextScale scale);

    protected abstract void Choose(int row);

    protected virtual void Rested(int row)
    {
    }

    protected (int First, int Last) Visible => Count == 0 ? (0, -1) : ((int)(_bar.Offset / RowHeight), Math.Min(Count - 1, (int)((_bar.Offset + ActualHeight - 1) / RowHeight)));

    public int Current
    {
        get => _current;
        private set
        {
            if (_current == value) return;
            _current = value;
            InvalidateVisual();
        }
    }

    /// <summary>The name in the highlighted row, null = none.</summary>
    public string? CurrentName => _current >= 0 && _current < Count ? NameOf(_current) : null;

    protected override int VisualChildrenCount => 1;

    protected override Visual GetVisualChild(int index) => _bar;

    protected override HitTestResult HitTestCore(PointHitTestParameters hitTestParameters) => new PointHitTestResult(this, hitTestParameters.HitPoint);

    /// <summary>The rows changed.</summary>
    protected void Reset()
    {
        _current = -1;
        _follow = true;
        InvalidateMeasure();
        InvalidateVisual();
    }

    protected override Size MeasureOverride(Size availableSize)
    {
        var h = Math.Min(MaxHeightOfList, Math.Max(1, Count) * RowHeight);
        _bar.Set(Count * RowHeight, h);
        _bar.Measure(new Size(14, h));
        return new Size(ListWidth, h);
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        _bar.Arrange(new Rect(finalSize.Width - 14, 0, 14, finalSize.Height));
        if (_follow)
        {
            _follow = false;
            if (Marked is var m and >= 0) _bar.ScrollTo((m + 0.5) * RowHeight - finalSize.Height / 2);
        }
        return finalSize;
    }

    protected override void OnRender(DrawingContext dc)
    {
        var (skin, scale) = (Skin.Of(this), TextScale.Of(this));
        var (first, last) = Visible;
        var width = ActualWidth - (_bar.Visibility == Visibility.Visible ? 14 : 0);
        for (var i = first; i <= last; i++)
        {
            var box = new Rect(0, i * RowHeight - _bar.Offset, width, RowHeight);
            if (IsHeading(i))
            {
                Txt.Line(dc, Txt.Make(NameOf(i), Txt.Small, skin.Dim, scale, semi: true, maxWidth: width - 12), 8, box.Y + RowHeight / 2 + 2, scale);
                continue;
            }
            if (i == Marked) dc.DrawRoundedRectangle(skin.AccentSoft, null, new Rect(0, box.Y + 1, width, RowHeight - 2), 7, 7);
            if (i == _current) dc.DrawRoundedRectangle(skin.Hover, null, new Rect(0, box.Y + 1, width, RowHeight - 2), 7, 7);
            DrawRow(dc, i, box, skin, scale);
        }
    }

    public void TakeFocus()
    {
        Focus();
        if (_current < 0) Go(Marked >= 0 ? Marked : 0, 1);
    }

    /// <summary>Highlights the next row that is not a heading.</summary>
    public void Move(int by)
    {
        if (Count == 0) return;
        var from = _current < 0 ? by > 0 ? (Marked >= 0 ? Marked : -1) : Marked >= 0 ? Marked : Count : _current;
        Go(from + by, Math.Sign(by));
    }

    private void Go(int row, int step)
    {
        row = Math.Clamp(row, 0, Math.Max(0, Count - 1));
        while (row >= 0 && row < Count && IsHeading(row)) row += step;
        if (row < 0 || row >= Count) return;
        Current = row;
        _bar.Reveal(row * RowHeight, (row + 1) * RowHeight);
        Rested(row);
    }

    /// <summary>Highlights a row and shows it in the middle.</summary>
    protected void Show(int row)
    {
        Current = row;
        if (row >= 0) _bar.ScrollTo((row + 0.5) * RowHeight - ActualHeight / 2);
    }

    protected int RowAt(Point p)
    {
        var i = (int)((p.Y + _bar.Offset) / RowHeight);
        return i >= 0 && i < Count && !IsHeading(i) ? i : -1;
    }

    protected override void OnMouseMove(MouseEventArgs e)
    {
        base.OnMouseMove(e);
        if (_bar.IsMouseOver) return;
        var row = RowAt(e.GetPosition(this));
        if (row == _current || row < 0) return;
        Current = row;
        Rested(row);
    }

    protected override void OnMouseLeave(MouseEventArgs e)
    {
        base.OnMouseLeave(e);
        if (!IsKeyboardFocused) Current = -1;
        Rested(-1);
    }

    protected override void OnMouseWheel(MouseWheelEventArgs e)
    {
        base.OnMouseWheel(e);
        e.Handled = true;
        _bar.ScrollTo(_bar.Offset - e.Delta / 120.0 * RowHeight * 3);
    }

    protected override void OnMouseLeftButtonUp(MouseButtonEventArgs e)
    {
        base.OnMouseLeftButtonUp(e);
        if (_bar.IsMouseOver || RowAt(e.GetPosition(this)) is not (>= 0 and var row)) return;
        e.Handled = true;
        Choose(row);
    }

    protected override void OnKeyDown(KeyEventArgs e)
    {
        base.OnKeyDown(e);
        if (e.Handled) return;
        var page = Math.Max(1, (int)(ActualHeight / RowHeight) - 1);
        switch (e.Key)
        {
            // at the ends the keys go on to what stands above and below in the popup
            case Key.Down when _current < Count - 1: Move(1); break;
            case Key.Up when _current > (IsHeading(0) ? 1 : 0): Move(-1); break;
            case Key.PageDown: Move(page); break;
            case Key.PageUp: Move(-page); break;
            case Key.Home: Go(0, 1); break;
            case Key.End: Go(Count - 1, -1); break;
            case Key.Enter or Key.Space when _current >= 0: Choose(_current); break;
            default: return;
        }
        e.Handled = true;
    }

    protected override void OnTextInput(TextCompositionEventArgs e)
    {
        base.OnTextInput(e);
        if (e.Text.Length != 1 || char.IsControl(e.Text[0])) return;
        for (var i = 1; i <= Count; i++)
        {
            var row = (Math.Max(_current, 0) + i) % Count;
            if (IsHeading(row) || !NameOf(row).StartsWith(e.Text, StringComparison.CurrentCultureIgnoreCase)) continue;
            Go(row, 1);
            e.Handled = true;
            return;
        }
    }

    protected override AutomationPeer OnCreateAutomationPeer() => new Peer(this);

    /// <summary>Speaks the highlighted row as the list's value.</summary>
    private sealed class Peer(VirtualRows owner) : FrameworkElementAutomationPeer(owner), System.Windows.Automation.Provider.IValueProvider
    {
        protected override AutomationControlType GetAutomationControlTypeCore() => AutomationControlType.List;
        protected override string GetClassNameCore() => Owner.GetType().Name;
        protected override string GetNameCore() => ((VirtualRows)Owner).CurrentName ?? "";
        public override object? GetPattern(PatternInterface patternInterface) => patternInterface == PatternInterface.Value ? this : base.GetPattern(patternInterface);
        bool System.Windows.Automation.Provider.IValueProvider.IsReadOnly => true;
        string System.Windows.Automation.Provider.IValueProvider.Value => ((VirtualRows)Owner).CurrentName ?? "";
        void System.Windows.Automation.Provider.IValueProvider.SetValue(string value) => throw new InvalidOperationException();
    }
}
