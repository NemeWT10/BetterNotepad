using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.Show.Engine;
using BetterNotepad.Slides.Wpf.Show.Stage;

namespace BetterNotepad.Slides.Wpf.Show.Windows;

/// <summary>What one click more will show: this slide after its next step, or the next slide as it begins. Stands still.</summary>
internal sealed class NextView : FrameworkElement
{
    private readonly ContainerVisual _slide = new();
    private readonly MatrixTransform _toView = new();
    private SlideStage? _stage;
    private Rect _box;

    public NextView()
    {
        _slide.Transform = _toView;
        AddVisualChild(_slide);
        ClipToBounds = true;
        IsHitTestVisible = false;
        TextOptions.SetTextRenderingMode(this, TextRenderingMode.Grayscale);
        RenderOptions.SetBitmapScalingMode(this, BitmapScalingMode.Linear);
    }

    /// <summary>It is a step of the slide that is shown now.</summary>
    public bool IsStep { get; private set; }

    public bool IsEnd { get; private set; }

    internal Slide? Slide => _stage?.Slide.Slide;

    protected override int VisualChildrenCount => 1;
    protected override Visual GetVisualChild(int index) => _slide;
    protected override Size MeasureOverride(Size available) => new(double.IsInfinity(available.Width) ? 0 : available.Width, double.IsInfinity(available.Height) ? 0 : available.Height);

    protected override void OnRenderSizeChanged(SizeChangedInfo info)
    {
        base.OnRenderSizeChanged(info);
        Place();
    }

    /// <summary>Works out what comes next. A slide that is still being made is not waited for, a change of slides may be going on: false = ask again when it is ready.</summary>
    public bool Show(ShowSession session)
    {
        var run = session.Run;
        IsEnd = false;
        if (run.IsOver) Clear();
        else if (!run.Run.AtEnd)
        {
            IsStep = true;
            Put(session, session.Prepared(run.Slide), run.Run.Done + 1);
        }
        else if (run.Following is { } next)
        {
            IsStep = false;
            var slide = session.Presentation.Slides[next];
            if (!session.IsReady(slide))
            {
                // better nothing than the slide that is already there
                _stage = null;
                _slide.Children.Clear();
                InvalidateVisual();
                return false;
            }
            Put(session, session.Prepared(slide), 0);
        }
        else Clear();
        InvalidateVisual();
        return true;
    }

    private void Clear()
    {
        IsStep = false;
        IsEnd = true;
        _stage = null;
        _slide.Children.Clear();
    }

    private void Put(ShowSession session, PreparedSlide slide, int steps)
    {
        if (_stage is null || !ReferenceEquals(_stage.Slide, slide))
        {
            _stage = SlideStage.WithMedia(slide, session.SecondRun(slide));
            _stage.ConcealSilent(static _ => false);
            _slide.Children.Clear();
            _slide.Children.Add(_stage.Root);
            Place();
        }
        _stage.Run.To(steps, 0);
        // what the slide does by itself when it comes is shown done
        _stage.Run.Begin(0);
        _stage.Run.Finish(0);
        _stage.Show(1e12);
    }

    private void Place()
    {
        if (_stage is null) return;
        var size = _stage.Slide.Size;
        var dpi = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        var k = Math.Min((ActualWidth - 2) / size.Width, (ActualHeight - 2) / size.Height);
        if (k <= 0 || !double.IsFinite(k)) return;
        _box = new Rect(Math.Round((ActualWidth - size.Width * k) / 2 * dpi) / dpi, 1, size.Width * k, size.Height * k);
        _toView.Matrix = new Matrix(k, 0, 0, k, _box.X, _box.Y);
        InvalidateVisual();
    }

    protected override void OnRender(DrawingContext dc)
    {
        if (_stage is null) return;
        var frame = _box;
        frame.Inflate(0.5, 0.5);
        dc.DrawRectangle(null, Skin.Of(this).Pen(Skin.Of(this).BorderStrong, 1), frame);
    }
}
