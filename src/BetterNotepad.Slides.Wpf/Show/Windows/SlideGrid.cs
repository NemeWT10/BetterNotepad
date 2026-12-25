using System.Globalization;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Icons;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View.Panels;

namespace BetterNotepad.Slides.Wpf.Show.Windows;

/// <summary>All slides as small pictures to jump to. Draws only what is in sight; the pictures arrive while one looks.</summary>
internal sealed class SlideGrid : FrameworkElement
{
    private readonly Presentation _presentation;
    private readonly ShowLabels _labels;
    private readonly ThumbnailStore _pictures;
    private readonly SlimScroll _bar = new();
    private readonly double _picture;
    private StripLayout? _layout;
    private int _marked, _hover = -1;

    /// <param name="current">The slide that is shown now.</param>
    /// <param name="picture">Width of a picture.</param>
    public SlideGrid(Presentation presentation, ISlideRenderer renderer, ShowLabels labels, int current, double picture)
    {
        (_presentation, _labels, Current, _marked, _picture) = (presentation, labels, current, current, picture);
        _pictures = new ThumbnailStore(renderer, Dispatcher);
        _pictures.Ready += OnReady;
        AddVisualChild(_bar);
        AddLogicalChild(_bar);
        _bar.Scrolled += InvalidateVisual;
        ClipToBounds = true;
        UseLayoutRounding = true;
        RenderOptions.SetBitmapScalingMode(this, BitmapScalingMode.HighQuality);
        Unloaded += (_, _) => Release();
    }

    private void OnReady(string part) => InvalidateVisual();

    /// <summary>Lets go of everything at once: the thread that still paints a picture must not hold the show any longer.</summary>
    public void Release()
    {
        _pictures.Ready -= OnReady;
        _pictures.Dispose();
        Chosen = null;
    }

    public int Current { get; }

    /// <summary>A slide was chosen.</summary>
    public event Action<int>? Chosen;

    /// <summary>The one the keyboard stands on.</summary>
    internal int Marked => _marked;

    internal Task WhenDrawn() => _pictures.WhenIdle();

    protected override int VisualChildrenCount => 1;
    protected override Visual GetVisualChild(int index) => _bar;
    protected override HitTestResult HitTestCore(PointHitTestParameters p) => new PointHitTestResult(this, p.HitPoint);

    protected override Size MeasureOverride(Size available)
    {
        _bar.Measure(available);
        return new Size(double.IsInfinity(available.Width) ? 800 : available.Width, double.IsInfinity(available.Height) ? 600 : available.Height);
    }

    protected override Size ArrangeOverride(Size size)
    {
        var (w, h) = _presentation.SlideSize;
        _layout = StripLayout.Make(StripLayout.ItemsOf(_presentation, new HashSet<string>()), Math.Max(120, size.Width - 14), w > 0 ? (double)h / w : 0.5625, Math.Min(_picture, Math.Max(90, size.Width - 60)));
        _bar.Set(_layout.Height, size.Height);
        _bar.Arrange(new Rect(size.Width - 14, 0, 14, size.Height));
        Reveal();
        return size;
    }

    private StripPlace? Place(int index) => _layout?.Places.Where(p => p.Item is PageItem page && page.Index == index).Select(static p => (StripPlace?)p).FirstOrDefault();

    private void Reveal()
    {
        if (Place(_marked) is { } p) _bar.Reveal(p.Box.Top - 40, p.Box.Bottom + 8);
    }

    protected override void OnRender(DrawingContext dc)
    {
        if (_layout is null) return;
        var skin = Skin.Of(this);
        var scale = TextScale.Of(this);
        var seen = new HashSet<string>(StringComparer.Ordinal);
        foreach (var p in _layout.Places)
        {
            var box = p.Box;
            box.Offset(0, -_bar.Offset);
            if (box.Bottom < 0 || box.Top > ActualHeight) continue;
            if (p.Item is SectionItem section)
            {
                Txt.Line(dc, Txt.Make(section.Name, 13, skin.Dim, scale, true, ActualWidth - 60), StripLayout.Edge, box.Top + box.Height / 2, scale);
                continue;
            }
            if (p.Item is not PageItem page) continue;
            seen.Add(page.Page.Part);
            var picture = p.Picture;
            picture.Offset(0, -_bar.Offset);
            var hidden = page.Page is Slide { Hidden: true };
            if (hidden) dc.PushOpacity(0.45);
            dc.DrawRectangle(Brushes.White, null, picture);
            if (_pictures.Get(_presentation, page.Page, page.Number, Math.Max(16, (int)Math.Round(picture.Width * scale.Dpi))) is { } image) dc.DrawImage(image, picture);
            if (hidden) dc.Pop();
            var number = Txt.Make(((page.Number ?? page.Index + 1).ToString(CultureInfo.InvariantCulture)), 12, page.Index == Current ? skin.AccentText : skin.Dim, scale, page.Index == Current);
            dc.DrawText(number, new Point(scale.Snap(picture.Left - 8 - number.Width), scale.Snap(picture.Top)));
            if (hidden) IconArt.Draw(dc, "slide.hide", new Point(scale.Snap(picture.Left - 24), scale.Snap(picture.Top + 18)), 16, skin, scale.Dpi, skin.Faint);
            var frame = picture;
            frame.Inflate(2.5, 2.5);
            var pen = page.Index == Current ? skin.Pen(skin.Accent, 2.5) : page.Index == _marked ? skin.Pen(skin.AccentText, 1.5) : page.Index == _hover ? skin.Pen(skin.BorderStrong, 1.5) : skin.Pen(skin.Border, 1);
            dc.DrawRoundedRectangle(null, pen, frame, 3, 3);
        }
        _pictures.Keep(seen);
    }

    private int At(Point p)
    {
        p.Y += _bar.Offset;
        return _layout?.Places.Where(x => x.Item is PageItem && x.Box.Contains(p)).Select(static x => ((PageItem)x.Item).Index).DefaultIfEmpty(-1).First() ?? -1;
    }

    protected override void OnMouseMove(MouseEventArgs e)
    {
        base.OnMouseMove(e);
        var over = At(e.GetPosition(this));
        if (over == _hover) return;
        _hover = over;
        Cursor = over >= 0 ? Cursors.Hand : Cursors.Arrow;
        ToolTip = over >= 0 && _presentation.Slides[over] is { TitleText.Length: > 0 } s ? s.TitleText : null;
        InvalidateVisual();
    }

    protected override void OnMouseLeftButtonUp(MouseButtonEventArgs e)
    {
        base.OnMouseLeftButtonUp(e);
        e.Handled = true;
        if (At(e.GetPosition(this)) is >= 0 and var i) Chosen?.Invoke(i);
    }

    protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
    {
        base.OnMouseLeftButtonDown(e);
        e.Handled = true;
    }

    protected override void OnMouseWheel(MouseWheelEventArgs e)
    {
        base.OnMouseWheel(e);
        e.Handled = true;
        _bar.ScrollTo(_bar.Offset - e.Delta * 0.9);
    }

    /// <summary>Arrows move the mark, Enter goes there.</summary>
    public bool Press(Key key)
    {
        switch (key)
        {
            case Key.Enter or Key.Space: Chosen?.Invoke(_marked); return true;
            case Key.Home: Mark(0); return true;
            case Key.End: Mark(_presentation.Slides.Length - 1); return true;
            case Key.PageDown: _bar.ScrollTo(_bar.Offset + _bar.Viewport * 0.9); return true;
            case Key.PageUp: _bar.ScrollTo(_bar.Offset - _bar.Viewport * 0.9); return true;
        }
        if (Spatial.Of(key) is not { } direction || _layout is null) return false;
        var pages = _layout.Places.Where(static p => p.Item is PageItem).ToList();
        var from = pages.FindIndex(p => ((PageItem)p.Item).Index == _marked);
        if (from < 0) return false;
        // at the end of a row on to the next one
        var next = key == Key.Left ? from - 1 : key == Key.Right ? from + 1 : Spatial.Next([.. pages.Select(static p => p.Box)], from, direction);
        if (next >= 0 && next < pages.Count) Mark(((PageItem)pages[next].Item).Index);
        return true;
    }

    private void Mark(int index)
    {
        _marked = index;
        Reveal();
        InvalidateVisual();
    }
}
