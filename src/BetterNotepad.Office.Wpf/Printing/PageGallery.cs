using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>All pages of the print, large, below each other in as many columns as there is room for. Only what can be seen is drawn and kept.</summary>
public sealed class PageGallery : FrameworkElement, IDisposable
{
    private const double Gap = 26, Caption = 24;

    private readonly PrintModel _model;
    private readonly PagePainter _painter = new();
    private readonly SlimScroll _bar = new();
    private readonly Dictionary<int, Cell> _cells = [];
    private IReadOnlyList<PrintPage>? _pages;
    private double[] _tops = [0];
    private int _columns = 1;
    private double _pageWidth = 300, _widest = 595;
    private bool _gray, _started;

    /// <summary>What is known of a page in view; the object itself is what the painter knows the wish by.</summary>
    private sealed class Cell
    {
        public BitmapSource? Picture;
        public int Pixels;
    }

    public PageGallery(PrintModel model)
    {
        _model = model;
        Skin.Follow(this);
        ClipToBounds = true;
        Focusable = true;
        FocusVisualStyle = null;
        AddVisualChild(_bar);
        _bar.Scrolled += InvalidateVisual;
        System.Windows.Automation.AutomationProperties.SetName(this, model.Labels["preview"]);
        model.Changed += Refresh;
    }

    public void Dispose()
    {
        _model.Changed -= Refresh;
        _painter.Dispose();
        _cells.Clear();
    }

    protected override int VisualChildrenCount => 1;
    protected override Visual GetVisualChild(int index) => _bar;

    private void Refresh()
    {
        if (!ReferenceEquals(_pages, _model.Pages) || _gray != _model.Job.Gray)
        {
            // the old pictures stay in place until the new ones are there
            foreach (var c in _cells.Values) c.Pixels = 0;
            (_pages, _gray) = (_model.Pages, _model.Job.Gray);
        }
        InvalidateArrange();
        InvalidateVisual();
    }

    protected override Size MeasureOverride(Size availableSize)
    {
        _bar.Measure(availableSize);
        return new Size(double.IsInfinity(availableSize.Width) ? 600 : availableSize.Width, double.IsInfinity(availableSize.Height) ? 600 : availableSize.Height);
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        _pages ??= _model.Pages;
        var n = _pages.Count;
        double room = Math.Max(100, finalSize.Width - 2 * Gap - 8);
        _columns = Math.Clamp((int)Math.Round((room + Gap) / 440), 1, Math.Max(1, Math.Min(4, n)));
        _widest = 1;
        for (var i = 0; i < n; i++) _widest = Math.Max(_widest, _pages[i].Width);
        _pageWidth = Math.Min((room - (_columns - 1) * Gap) / _columns, _widest * 1.25);
        
        var rows = (n + _columns - 1) / _columns;
        _tops = new double[rows + 1];
        _tops[0] = Gap;
        for (var r = 0; r < rows; r++)
        {
            double h = 0;
            for (var i = r * _columns; i < Math.Min(n, (r + 1) * _columns); i++) h = Math.Max(h, _pages[i].Height * _pageWidth / _widest);
            _tops[r + 1] = _tops[r] + h + Caption + Gap;
        }
        _bar.Set(_tops[^1], finalSize.Height);
        _bar.Arrange(new Rect(finalSize.Width - 14, 0, 14, finalSize.Height));
        if (!_started && n > 0)
        {
            _started = true;
            if (_model.StartPage > 0) _bar.ScrollTo(_tops[Math.Min(_model.StartPage / _columns, rows - 1)] - Gap);
        }
        return finalSize;
    }

    protected override HitTestResult HitTestCore(PointHitTestParameters hitTestParameters) => new PointHitTestResult(this, hitTestParameters.HitPoint);

    protected override void OnRender(DrawingContext dc)
    {
        var (skin, scale) = (Skin.Of(this), TextScale.Of(this));
        dc.DrawRectangle(skin.Desk, null, new Rect(RenderSize));
        if (_pages is not { Count: > 0 } pages)
        {
            var t = Txt.Make(_model.Labels[_model.IsWorking ? "working" : "nothing"], Txt.Tab, skin.Dim, scale);
            Txt.Line(dc, t, (ActualWidth - t.Width) / 2, ActualHeight / 2, scale);
            return;
        }
        var row = Array.BinarySearch(_tops, _bar.Offset);
        row = Math.Max(0, row < 0 ? ~row - 1 : row);
        var seen = new HashSet<int>();
        var left = (ActualWidth - 8 - _columns * _pageWidth - (_columns - 1) * Gap) / 2;
        for (; row < _tops.Length - 1 && _tops[row] < _bar.Offset + ActualHeight; row++)
            for (var i = row * _columns; i < Math.Min(pages.Count, (row + 1) * _columns); i++)
            {
                seen.Add(i);
                var page = pages[i];
                double k = _pageWidth / _widest, w = scale.Snap(page.Width * k), h = scale.Snap(page.Height * k);
                var paper = new Rect(scale.Snap(left + (i - row * _columns) * (_pageWidth + Gap) + (_pageWidth - w) / 2), scale.Snap(_tops[row] - _bar.Offset), w, h);
                PagePreview.PaperShadow(dc, skin, paper);
                dc.DrawRectangle(Brushes.White, null, paper);
                if (!_cells.TryGetValue(i, out var cell)) _cells[i] = cell = new Cell();
                Ask(cell, page, paper, scale.Dpi);
                if (cell.Picture is not null) dc.DrawImage(cell.Picture, paper);
                dc.DrawRectangle(null, skin.Pen(skin.Border, 1), new Rect(paper.X - 0.5, paper.Y - 0.5, w + 1, h + 1));
                var chosen = _model.Job.Pages is not { } some || some.Contains(i);
                if (!chosen) dc.DrawRectangle(Faded(skin), null, Rect.Inflate(paper, 1, 1)); // not in the page range
                var number = Txt.Make((i + 1).ToString(_model.Labels.Culture), Txt.Small, chosen ? skin.Dim : skin.Faint, scale);
                Txt.Line(dc, number, paper.X + (w - number.Width) / 2, paper.Bottom + 15, scale);
            }
        foreach (var gone in _cells.Keys.Where(k => !seen.Contains(k)).ToList()) _cells.Remove(gone);
    }

    private static Brush Faded(Skin skin)
    {
        var c = Skin.ColorOf(skin.Desk);
        c.A = 0xB8;
        return Skin.Solid(c);
    }

    private void Ask(Cell cell, PrintPage page, Rect paper, double dpi)
    {
        var width = (int)Math.Round(paper.Width * dpi);
        if (cell.Pixels == width) return;
        cell.Pixels = width;
        _painter.Ask(cell, page, width, (int)Math.Round(paper.Height * dpi), _gray, p =>
        {
            cell.Picture = p;
            InvalidateVisual();
        });
    }

    protected override void OnMouseWheel(MouseWheelEventArgs e)
    {
        e.Handled = true;
        _bar.ScrollTo(_bar.Offset - e.Delta * 0.8);
    }

    protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e) => Focus();

    protected override void OnKeyDown(KeyEventArgs e)
    {
        var to = e.Key switch
        {
            Key.Down => _bar.Offset + 60, Key.Up => _bar.Offset - 60, Key.PageDown or Key.Space => _bar.Offset + ActualHeight * 0.9, Key.PageUp => _bar.Offset - ActualHeight * 0.9, Key.Home => 0, Key.End => double.MaxValue, _ => double.NaN,
        };
        if (double.IsNaN(to)) return;
        _bar.ScrollTo(Math.Min(to, _tops[^1]));
        e.Handled = true;
    }
}
