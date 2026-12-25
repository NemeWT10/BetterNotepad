using System.Globalization;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Office.Wpf.Viewing;

/// <summary>A tab stop on a ruler.</summary>
/// <param name="Position">Points from where the text of the paragraph begins.</param>
/// <param name="Kind">"left", "center", "right", "decimal", "bar"; "clear" = the stop that was here is gone.</param>
/// <param name="Leader">Goes along untouched.</param>
internal readonly record struct RulerTab(double Position, string Kind, string? Leader = null);

/// <summary>What the ruler shows; everything in points of the page.</summary>
/// <param name="Start">The bright part, from here to <paramref name="End"/>: between the margins, or the text that is written.</param>
/// <param name="ColumnStart">Where the text of the paragraph runs, to <paramref name="ColumnEnd"/>.</param>
/// <param name="First">Of the first line, from the left indent.</param>
internal sealed record RulerState(double PageLength, double Start, double End, double ColumnStart, double ColumnEnd, double Left, double First, double Right, RulerTab[] Tabs, bool Editable)
{
    /// <summary>Where the numbers count from; null = from <see cref="Start"/>, without a zero there.</summary>
    public double? Zero { get; init; }

    public bool Equals(RulerState? o) => o is not null && (PageLength, Start, End, ColumnStart, ColumnEnd) == (o.PageLength, o.Start, o.End, o.ColumnStart, o.ColumnEnd)
        && (Left, First, Right, Editable, Zero) == (o.Left, o.First, o.Right, o.Editable, o.Zero) && Tabs.AsSpan().SequenceEqual(o.Tabs);

    public override int GetHashCode() => HashCode.Combine(PageLength, Start, End, Left, First, Right, Tabs.Length);
}

/// <summary>
/// The ruler over (or beside) a page or slide in centimeters: margins shaded, on the horizontal one the indents and tab stops of the
/// paragraph at the caret, to be dragged. A click sets a tab stop, dragging one off the ruler removes it.
/// </summary>
internal sealed class Ruler : FrameworkElement
{
    private enum Part { None, First, Left, Both, Right, Tab }

    private const double Cm = 72 / 2.54, Thick = 24;

    private readonly bool _vertical;
    private readonly ViewLabels _labels;
    private RulerState? _state;
    private double _origin, _scale = 1;
    private Part _part;
    private int _tab;
    private double _value, _pressed;
    private readonly DrawingVisual _mark = new();
    private double? _marked;

    public Ruler(bool vertical, ViewLabels labels)
    {
        (_vertical, _labels) = (vertical, labels);
        if (vertical) Width = Thick;
        else Height = Thick;
        ClipToBounds = true;
        SnapsToDevicePixels = true;
        TextOptions.SetTextFormattingMode(this, TextFormattingMode.Display);
        AddVisualChild(_mark);
    }

    /// <summary>New indents in points: left, first line (from the left indent), right.</summary>
    public event Action<double, double, double>? Indented;

    /// <summary>All own tab stops after a change.</summary>
    public event Action<RulerTab[]>? TabsChanged;

    /// <summary>While dragging: where the guide line stands in points of the page; null = none.</summary>
    public event Action<double?>? Guide;

    public event Action? DoubleClicked;

    /// <summary>What it shows (tests).</summary>
    internal RulerState? State => _state;

    /// <param name="origin">Where the page begins, in units of the ruler.</param>
    public void Show(RulerState? state, double origin, double scale)
    {
        if (_part != Part.None) return;
        if (state == _state && origin == _origin && scale == _scale) return;
        (_state, _origin, _scale) = (state, origin, scale);
        InvalidateVisual();
    }

    /// <summary>Marks where the pointer is, units of the ruler; null = nowhere.</summary>
    public void Mark(double? at)
    {
        if (at == _marked) return;
        if (at is null != _marked is null)
            using (var dc = _mark.RenderOpen())
                if (at is not null) dc.DrawRectangle(Skin.Of(this).Accent, null, _vertical ? new Rect(3, 0, Thick - 6, 1) : new Rect(0, 3, 1, Thick - 6));
        _marked = at;
        if (at is { } v) _mark.Offset = _vertical ? new Vector(0, Math.Round(v)) : new Vector(Math.Round(v), 0);
    }

    protected override int VisualChildrenCount => 1;

    protected override Visual GetVisualChild(int index) => _mark;

    /// <summary>Points of the page → units of the ruler.</summary>
    internal double X(double points) => _origin + points * _scale;

    protected override HitTestResult HitTestCore(PointHitTestParameters p) => new PointHitTestResult(this, p.HitPoint);

    protected override void OnRender(DrawingContext dc)
    {
        var skin = Skin.Of(this);
        var scale = TextScale.Of(this);
        dc.DrawRectangle(skin.Desk, null, new Rect(RenderSize));
        if (_state is not { } s) return;
        double length = _vertical ? ActualHeight : ActualWidth, from = scale.Snap(X(0)), to = scale.Snap(X(s.PageLength)), a = scale.Snap(X(s.Start)), b = scale.Snap(X(s.End));
        const double inset = 4, band = Thick - 2 * inset;
        Box(skin.Field, from, to);
        Box(skin.Surface, a, b);

        // numbers every centimeter from the margin, small ticks at the halves; coarser when it gets narrow
        var step = _scale * Cm < 16 ? 5 : _scale * Cm < 30 ? 2 : 1;
        var pen = skin.Faint;
        var zero = s.Zero ?? s.Start;
        for (var i = (int)Math.Floor(-zero / Cm) - 1; i <= (s.PageLength - zero) / Cm + 1; i++)
        {
            var at = X(zero + i * Cm);
            // a number under a marker could not be read
            if (at >= from + 3 && at <= to - 3 && at > -20 && at < length + 20 && (i != 0 || s.Zero is not null) && !UnderMark(at))
            {
                if (i % step == 0) Number(Math.Abs(i), at);
                else Tick(at, 5);
            }
            var half = X(zero + (i + 0.5) * Cm);
            if (step == 1 && half >= from + 3 && half <= to - 3 && half > -5 && half < length + 5) Tick(half, 4);
        }
        if (_vertical) return;
        foreach (var t in s.Tabs) DrawTab(dc, skin, t.Kind, X(s.ColumnStart + t.Position));
        if (!s.Editable && s.Tabs.Length == 0) return;
        DrawMarks(dc, skin, s);

        bool UnderMark(double at) => !_vertical && (Math.Abs(at - X(s.ColumnStart + s.Left)) < 9 || Math.Abs(at - X(s.ColumnStart + s.Left + s.First)) < 9 || Math.Abs(at - X(s.ColumnEnd - s.Right)) < 9 || Array.Exists(s.Tabs, t => Math.Abs(at - X(s.ColumnStart + t.Position)) < 9));

        void Box(Brush brush, double p, double q)
        {
            if (q <= p) return;
            var r = _vertical ? new Rect(inset, p, band, q - p) : new Rect(p, inset, q - p, band);
            dc.DrawRoundedRectangle(brush, null, r, 2.5, 2.5);
        }

        void Tick(double at, double size)
        {
            at = scale.Snap(at);
            var px = 1 / scale.Dpi;
            dc.DrawRectangle(pen, null, _vertical ? new Rect((Thick - size) / 2, at, size, px) : new Rect(at, (Thick - size) / 2, px, size));
        }

        void Number(int n, double at)
        {
            var t = Txt.Make(n.ToString(CultureInfo.InvariantCulture), 9.5, skin.Dim, scale);
            // on whole pixels, or they look soft; turned, the end of the number lies where its beginning was
            double across = scale.Snap(Thick / 2 - t.Height / 2), along = scale.Snap(_vertical ? at + t.Width / 2 : at - t.Width / 2);
            if (!_vertical)
            {
                dc.DrawText(t, new Point(along, across));
                return;
            }
            dc.PushTransform(new MatrixTransform(0, -1, 1, 0, across, along));
            dc.DrawText(t, default);
            dc.Pop();
        }
    }

    // ───────────── indents and tabs ─────────────

    private (double Left, double First, double Right) Values(RulerState s)
    {
        double left = s.Left, first = s.First, right = s.Right;
        switch (_part)
        {
            case Part.First: first = _value - left; break;
            case Part.Left:
                // only the hanging part moves: the first line stays
                first = left + first - _value;
                left = _value;
                break;
            case Part.Both: left = _value; break;
            case Part.Right: right = s.ColumnEnd - s.ColumnStart - _value; break;
        }
        return (left, first, right);
    }

    private void DrawMarks(DrawingContext dc, Skin skin, RulerState s)
    {
        var (left, first, right) = Values(s);
        Triangle(X(s.ColumnStart + left + first), 2, true, _part == Part.First);
        Triangle(X(s.ColumnStart + left), Thick - 7, false, _part == Part.Left);
        var x = Math.Round(X(s.ColumnStart + left));
        dc.DrawRoundedRectangle(_part == Part.Both ? skin.Accent : skin.Dim, null, new Rect(x - 4.5, Thick - 5.5, 9, 4), 1.5, 1.5);
        Triangle(X(s.ColumnEnd - right), Thick - 7, false, _part == Part.Right);

        void Triangle(double at, double y, bool down, bool hot)
        {
            at = Math.Round(at);
            var g = new StreamGeometry();
            using (var c = g.Open())
            {
                if (down)
                {
                    c.BeginFigure(new Point(at - 4.5, y), true, true);
                    c.PolyLineTo([new Point(at + 4.5, y), new Point(at + 4.5, y + 2), new Point(at, y + 7), new Point(at - 4.5, y + 2)], true, true);
                }
                else
                {
                    c.BeginFigure(new Point(at, y - 6), true, true);
                    c.PolyLineTo([new Point(at + 4.5, y - 1), new Point(at + 4.5, y + 1), new Point(at - 4.5, y + 1), new Point(at - 4.5, y - 1)], true, true);
                }
            }
            g.Freeze();
            dc.DrawGeometry(hot ? skin.Accent : skin.Dim, skin.Pen(skin.Surface, 1), g);
        }
    }

    private static void DrawTab(DrawingContext dc, Skin skin, string kind, double at)
    {
        at = Math.Round(at) + 0.5;
        const double y = Thick - 5;
        var pen = skin.Pen(skin.Text, 1.6);
        if (kind is "clear") return;
        dc.DrawLine(pen, new Point(at, y - 7), new Point(at, y));
        if (kind is "bar") return;
        dc.DrawLine(pen, new Point(kind is "right" or "center" or "decimal" ? at - 4.5 : at, y), new Point(kind is "right" ? at : at + 4.5, y));
        if (kind == "decimal") dc.DrawEllipse(skin.Text, null, new Point(at + 3.5, y - 4), 1, 1);
    }

    private (Part Part, int Tab) At(Point p)
    {
        if (_state is not { Editable: true } s || _vertical) return default;
        double left = X(s.ColumnStart + s.Left), first = X(s.ColumnStart + s.Left + s.First), right = X(s.ColumnEnd - s.Right);
        if (p.Y <= 10 && Math.Abs(p.X - first) <= 6) return (Part.First, 0);
        if (p.Y >= Thick - 7 && Math.Abs(p.X - left) <= 6) return (Part.Both, 0);
        if (p.Y > 9 && Math.Abs(p.X - left) <= 6) return (Part.Left, 0);
        if (p.Y > 9 && Math.Abs(p.X - right) <= 6) return (Part.Right, 0);
        for (var i = 0; i < s.Tabs.Length; i++)
            if (Math.Abs(p.X - X(s.ColumnStart + s.Tabs[i].Position)) <= 5) return (Part.Tab, i);
        return default;
    }

    protected override void OnMouseMove(MouseEventArgs e) => Pointer(e.GetPosition(this), Keyboard.Modifiers);

    /// <summary>The pointer moves over the ruler, with or without the button.</summary>
    internal void Pointer(Point p, ModifierKeys mods)
    {
        if (_part == Part.None)
        {
            var (part, _) = At(p);
            Cursor = part == Part.None ? Cursors.Arrow : Cursors.SizeWE;
            ToolTip = part switch { Part.First => _labels["ruler.first"], Part.Left => _labels["ruler.hanging"], Part.Both => _labels["ruler.left"], Part.Right => _labels["ruler.right"], Part.Tab => _labels["ruler.tab"], _ => null };
            return;
        }
        if (_state is not { } s) return;
        var v = (p.X - _pressed - _origin) / _scale - s.ColumnStart;
        // quarters of a centimeter, with Alt every place
        if (!mods.HasFlag(ModifierKeys.Alt)) v = Math.Round(v / (Cm / 4)) * (Cm / 4);
        _value = v;
        if (_part == Part.Tab)
        {
            var gone = p.Y < -12 || p.Y > Thick + 18;
            var tabs = (RulerTab[])s.Tabs.Clone();
            tabs[_tab] = tabs[_tab] with { Position = v, Kind = gone ? "clear" : _kind };
            _state = s with { Tabs = tabs };
            Guide?.Invoke(gone ? null : s.ColumnStart + v);
        }
        else Guide?.Invoke(s.ColumnStart + v);
        InvalidateVisual();
    }

    private string _kind = "left";
    private double _tabWas;

    protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
    {
        e.Handled = true;
        Press(e.GetPosition(this), e.ClickCount);
    }

    /// <summary>The left button goes down.</summary>
    internal void Press(Point p, int clicks)
    {
        if (_state is not { Editable: true } s || _vertical) return;
        if (clicks == 2)
        {
            Release(false);
            DoubleClicked?.Invoke();
            return;
        }
        (_part, _tab) = At(p);
        if (_part == Part.None)
        {
            var v = Math.Round(((p.X - _origin) / _scale - s.ColumnStart) / (Cm / 4)) * (Cm / 4);
            if (v <= 0 || v >= s.ColumnEnd - s.ColumnStart) return;
            _state = s = s with { Tabs = [.. s.Tabs, new RulerTab(v, "left")] };
            (_part, _tab) = (Part.Tab, s.Tabs.Length - 1);
            _tabWas = -1;
        }
        else if (_part == Part.Tab) _tabWas = s.Tabs[_tab].Position;
        if (_part == Part.Tab) _kind = s.Tabs[_tab].Kind;
        _value = _part switch { Part.First => s.Left + s.First, Part.Right => s.ColumnEnd - s.ColumnStart - s.Right, Part.Tab => s.Tabs[_tab].Position, _ => s.Left };
        _pressed = p.X - X(s.ColumnStart + _value);
        CaptureMouse();
        InvalidateVisual();
    }

    protected override void OnMouseLeftButtonUp(MouseButtonEventArgs e)
    {
        e.Handled = true;
        Release(true);
    }

    protected override void OnLostMouseCapture(MouseEventArgs e) => Release(false);

    internal void Release(bool apply)
    {
        if (_part == Part.None || _state is not { } s) return;
        var part = _part;
        var (left, first, right) = Values(s);
        _part = Part.None;
        Guide?.Invoke(null);
        ReleaseMouseCapture();
        if (apply && part == Part.Tab)
        {
            // a moved stop leaves its old place, which a style may have set
            var tabs = s.Tabs.Where((t, i) => i != _tab).ToList();
            if (s.Tabs[_tab].Kind != "clear") tabs.Add(s.Tabs[_tab]);
            if (_tabWas >= 0 && (s.Tabs[_tab].Kind == "clear" || Math.Abs(s.Tabs[_tab].Position - _tabWas) > 0.02)) tabs.Add(new RulerTab(_tabWas, "clear"));
            TabsChanged?.Invoke([.. tabs.OrderBy(static t => t.Position)]);
        }
        else if (apply && (Math.Abs(left - s.Left) > 0.05 || Math.Abs(first - s.First) > 0.05 || Math.Abs(right - s.Right) > 0.05)) Indented?.Invoke(left, first, right);
        _state = null;
        InvalidateVisual();
    }
}
