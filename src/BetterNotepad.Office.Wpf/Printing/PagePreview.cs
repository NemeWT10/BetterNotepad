using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>One page of the print as it will be, with its margins as lines that can be dragged. The wheel and the arrow keys turn pages.</summary>
internal sealed class PagePreview : FrameworkElement
{
    private const double Room = 14;

    private readonly PrintModel _model;
    private readonly PagePainter _painter;
    private BitmapSource? _picture;
    private (IReadOnlyList<PrintPage>? Pages, int Page, int Width, bool Gray) _asked;
    private Size _size = new(595, 842);
    private int _page, _held = -1, _over = -1;
    private PageMargins _dragged;
    private int _wheel;

    public PagePreview(PrintModel model, PagePainter painter)
    {
        (_model, _painter) = (model, painter);
        Focusable = true;
        FocusVisualStyle = null;
        ClipToBounds = true;
        System.Windows.Automation.AutomationProperties.SetName(this, model.Labels["preview"]);
    }

    public event Action? PageChanged;

    public int Page
    {
        get => _page;
        set
        {
            value = Math.Clamp(value, 0, Math.Max(0, _model.Pages.Count - 1));
            if (value == _page) return;
            _page = value;
            Refresh();
            PageChanged?.Invoke();
        }
    }

    /// <summary>The pages changed: draws the current one again; the old picture stays until the new one is there.</summary>
    public void Refresh()
    {
        var count = _model.Pages.Count;
        if (_page >= count) _page = Math.Max(0, count - 1);
        if (count == 0) _picture = null;
        Ask();
        InvalidateVisual();
    }

    private Rect PaperRect
    {
        get
        {
            double k = Math.Min((ActualWidth - 2 * Room) / _size.Width, (ActualHeight - 2 * Room) / _size.Height), w = Math.Max(1, _size.Width * k), h = Math.Max(1, _size.Height * k);
            var scale = TextScale.Of(this);
            return new Rect(scale.Snap((ActualWidth - w) / 2), scale.Snap((ActualHeight - h) / 2), scale.Snap(w), scale.Snap(h));
        }
    }

    private void Ask()
    {
        if (ActualWidth < 40 || ActualHeight < 40 || _model.Pages.Count == 0) return;
        var page = _model.Pages[_page];
        _size = new Size(page.Width, page.Height);
        var paper = PaperRect;
        var dpi = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        var wish = (_model.Pages, _page, (int)Math.Round(paper.Width * dpi), _model.Job.Gray);
        if (_asked == wish) return;
        _asked = wish;
        _painter.Ask(this, page, wish.Item3, (int)Math.Round(paper.Height * dpi), wish.Gray, p =>
        {
            _picture = p;
            InvalidateVisual();
        });
    }

    protected override Size MeasureOverride(Size availableSize) => new(double.IsInfinity(availableSize.Width) ? 320 : availableSize.Width, double.IsInfinity(availableSize.Height) ? 320 : availableSize.Height);

    protected override void OnRenderSizeChanged(SizeChangedInfo sizeInfo)
    {
        base.OnRenderSizeChanged(sizeInfo);
        Ask();
    }

    protected override HitTestResult HitTestCore(PointHitTestParameters hitTestParameters) => new PointHitTestResult(this, hitTestParameters.HitPoint);

    protected override void OnRender(DrawingContext dc)
    {
        var (skin, scale) = (Skin.Of(this), TextScale.Of(this));
        if (_model.Pages.Count == 0)
        {
            var title = Txt.Make(_model.IsWorking ? _model.Labels["working"] : _model.Labels["nothing"], Txt.Tab, skin.Dim, scale, maxWidth: ActualWidth - 20, align: TextAlignment.Center);
            Txt.Line(dc, title, 10, ActualHeight / 2, scale);
            return;
        }
        var paper = PaperRect;
        PaperShadow(dc, skin, paper);
        dc.DrawRectangle(Brushes.White, null, paper);
        if (_picture is not null) dc.DrawImage(_picture, paper);
        dc.DrawRectangle(null, skin.Pen(skin.Border, 1), new Rect(paper.X - 0.5, paper.Y - 0.5, paper.Width + 1, paper.Height + 1));
        if (_model.MarginsOf(_page) is { } m && (IsMouseOver || _held >= 0)) Margins(dc, skin, scale, paper, _held >= 0 ? _dragged : m);
        if (IsKeyboardFocused) dc.DrawRoundedRectangle(null, skin.Pen(skin.AccentText, 1.5), new Rect(1, 1, ActualWidth - 2, ActualHeight - 2), 8, 8);
    }

    /// <summary>A soft shadow without an effect (effects are slow and blur what lies on them).</summary>
    internal static void PaperShadow(DrawingContext dc, Skin skin, Rect paper)
    {
        for (var i = 1; i <= 6; i++)
        {
            var c = skin.Shadow;
            c.A = (byte)(255 * skin.ShadowOpacity * 0.05 * (7 - i) / 3);
            dc.DrawRoundedRectangle(Skin.Solid(c), null, new Rect(paper.X - i, paper.Y - i + 2, paper.Width + 2 * i, paper.Height + 2 * i), i + 1, i + 1);
        }
    }

    private void Margins(DrawingContext dc, Skin skin, TextScale scale, Rect paper, PageMargins m)
    {
        var k = paper.Width / _size.Width;
        double left = scale.Snap(paper.X + m.Left * k), right = scale.Snap(paper.Right - m.Right * k), top = scale.Snap(paper.Y + m.Top * k), bottom = scale.Snap(paper.Bottom - m.Bottom * k);
        for (var i = 0; i < 4; i++)
        {
            var strong = i == (_held >= 0 ? _held : _over);
            var pen = new Pen(skin.OnAny.Accent, strong ? 1.6 : 1) { DashStyle = strong ? DashStyles.Solid : new DashStyle([4, 3], 0) };
            pen.Freeze();
            dc.PushOpacity(strong ? 1 : 0.55);
            var (a, b) = i switch { 0 => (new Point(left + 0.5, paper.Y), new Point(left + 0.5, paper.Bottom)), 1 => (new Point(paper.X, top + 0.5), new Point(paper.Right, top + 0.5)), 2 => (new Point(right - 0.5, paper.Y), new Point(right - 0.5, paper.Bottom)), _ => (new Point(paper.X, bottom - 0.5), new Point(paper.Right, bottom - 0.5)) };
            dc.DrawLine(pen, a, b);
            dc.Pop();
            if (!strong) continue;
            var points = i switch { 0 => m.Left, 1 => m.Top, 2 => m.Right, _ => m.Bottom };
            var text = Txt.Make((points / 72 * 2.54).ToString("0.0", _model.Labels.Culture) + " cm", Txt.Small, skin.OnAccent, scale, semi: true);
            double w = text.Width + 14, x = i switch { 0 => left + 6, 2 => right - w - 6, _ => paper.X + (paper.Width - w) / 2 }, y = i switch { 1 => top + 6, 3 => bottom - 26, _ => paper.Y + (paper.Height - 20) / 2 };
            dc.DrawRoundedRectangle(skin.AccentFill, skin.Pen(skin.OnAny.Accent, 1), new Rect(scale.Snap(x) + 0.5, scale.Snap(y) + 0.5, w - 1, 19), 9.5, 9.5);
            Txt.Line(dc, text, x + 7, y + 10, scale);
        }
    }

    private int LineAt(Point p)
    {
        if (_model.Pages.Count == 0 || _model.MarginsOf(_page) is not { } m) return -1;
        var paper = PaperRect;
        if (!Rect.Inflate(paper, 5, 5).Contains(p)) return -1;
        var k = paper.Width / _size.Width;
        double[] away = [Math.Abs(p.X - paper.X - m.Left * k), Math.Abs(p.Y - paper.Y - m.Top * k), Math.Abs(p.X - paper.Right + m.Right * k), Math.Abs(p.Y - paper.Bottom + m.Bottom * k)];
        var best = Array.IndexOf(away, away.Min());
        return away[best] <= 6 ? best : -1;
    }

    protected override void OnMouseMove(MouseEventArgs e)
    {
        var p = e.GetPosition(this);
        if (_held < 0)
        {
            var over = LineAt(p);
            Cursor = over < 0 ? null : over % 2 == 0 ? Cursors.SizeWE : Cursors.SizeNS;
            if (over == _over) return;
            _over = over;
            InvalidateVisual();
            return;
        }
        var paper = PaperRect;
        var k = _size.Width / paper.Width;
        var v = _held switch { 0 => (p.X - paper.X) * k, 1 => (p.Y - paper.Y) * k, 2 => (paper.Right - p.X) * k, _ => (paper.Bottom - p.Y) * k };
        var most = (_held % 2 == 0 ? _size.Width - (_held == 0 ? _dragged.Right : _dragged.Left) : _size.Height - (_held == 1 ? _dragged.Bottom : _dragged.Top)) - 72;
        // whole millimetres
        v = Math.Round(Math.Clamp(v, 0, Math.Max(0, most)) / 72 * 25.4) / 25.4 * 72;
        var next = _held switch { 0 => _dragged with { Left = v }, 1 => _dragged with { Top = v }, 2 => _dragged with { Right = v }, _ => _dragged with { Bottom = v } };
        if (next == _dragged) return;
        _dragged = next;
        InvalidateVisual();
        _model.SetMargins(_page, _dragged); // the page follows while it is dragged
    }

    protected override void OnMouseEnter(MouseEventArgs e) => InvalidateVisual();

    protected override void OnMouseLeave(MouseEventArgs e)
    {
        _over = -1;
        InvalidateVisual();
    }

    protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
    {
        Focus();
        e.Handled = true;
        if (LineAt(e.GetPosition(this)) is >= 0 and var line && _model.MarginsOf(_page) is { } m)
        {
            (_held, _dragged) = (line, m);
            CaptureMouse();
            InvalidateVisual();
        }
    }

    protected override void OnMouseLeftButtonUp(MouseButtonEventArgs e) => ReleaseMouseCapture();

    protected override void OnLostMouseCapture(MouseEventArgs e)
    {
        _held = -1;
        InvalidateVisual();
    }

    protected override void OnMouseWheel(MouseWheelEventArgs e)
    {
        e.Handled = true;
        _wheel += e.Delta;
        while (Math.Abs(_wheel) >= 120)
        {
            Page -= Math.Sign(_wheel);
            _wheel -= 120 * Math.Sign(_wheel);
        }
    }

    protected override void OnKeyDown(KeyEventArgs e)
    {
        var to = e.Key switch { Key.Left or Key.Up or Key.PageUp => _page - 1, Key.Right or Key.Down or Key.PageDown => _page + 1, Key.Home => 0, Key.End => int.MaxValue, _ => -2 };
        if (to == -2) return;
        Page = to;
        e.Handled = true;
    }

    protected override void OnGotKeyboardFocus(KeyboardFocusChangedEventArgs e) => InvalidateVisual();

    protected override void OnLostKeyboardFocus(KeyboardFocusChangedEventArgs e) => InvalidateVisual();

    /// <summary>For pictures of the state: as if a margin were being dragged.</summary>
    internal void Pose(int line)
    {
        if (_model.MarginsOf(_page) is not { } m) return;
        (_held, _dragged) = (line, m);
        InvalidateVisual();
    }
}
