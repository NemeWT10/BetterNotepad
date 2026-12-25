using System.Windows;
using System.Windows.Media;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Timing;
using BetterNotepad.Slides.Wpf.Show.Engine;
using BetterNotepad.Slides.Wpf.Show.Stage;
using BetterNotepad.Slides.Wpf.View;

namespace BetterNotepad.Slides.Wpf.Show;

/// <summary>Plays transitions and animations on the canvas while one edits, with the same engine and the same visuals as the show itself.</summary>
/// <param name="clock">Another clock than the real one, in milliseconds (tests).</param>
public sealed class PreviewPlayer(ISlideRenderer renderer, Func<double>? clock = null) : ISlidePlayer
{
    public FrameworkElement Create(SlidePreview preview, Action done) => new PreviewStage(renderer, preview, done, clock);
}

/// <summary>A slide that plays itself once: the change to it, then its effects one after the other as if somebody clicked.</summary>
internal sealed class PreviewStage : FrameworkElement
{
    /// <summary>How long a click is waited for, and the end is seen.</summary>
    private const double Pause = 220, Rest = 500;

    private readonly ISlideRenderer _renderer;
    private readonly SlidePreview _preview;
    private readonly Action _done;
    private readonly ShowClock _clock;
    private readonly ContainerVisual _slide = new();
    private readonly MatrixTransform _toView = new();
    private SlideStage? _stage;
    private TransitionStage? _transition;
    private SlideChange? _change;
    private double _next = double.NaN;
    private bool _plays, _over;

    public PreviewStage(ISlideRenderer renderer, SlidePreview preview, Action done, Func<double>? clock)
    {
        (_renderer, _preview, _done, _clock) = (renderer, preview, done, new ShowClock(clock));
        _slide.Transform = _toView;
        AddVisualChild(_slide);
        ClipToBounds = true;
        IsHitTestVisible = false;
        TextOptions.SetTextRenderingMode(this, TextRenderingMode.Grayscale);
        TextOptions.SetTextHintingMode(this, TextHintingMode.Animated);
        RenderOptions.SetBitmapScalingMode(this, BitmapScalingMode.Linear);
        Loaded += (_, _) => Start();
        Unloaded += (_, _) => Stop();
    }

    protected override int VisualChildrenCount => 1;
    protected override Visual GetVisualChild(int index) => _slide;
    protected override Size MeasureOverride(Size available) => new(double.IsInfinity(available.Width) ? 0 : available.Width, double.IsInfinity(available.Height) ? 0 : available.Height);

    protected override void OnRenderSizeChanged(SizeChangedInfo info)
    {
        base.OnRenderSizeChanged(info);
        Place();
    }

    private void Place()
    {
        var (w, h) = _preview.Presentation.SlideSize;
        if (w > 0 && h > 0) _toView.Matrix = new Matrix(ActualWidth / (w / 12700.0), 0, 0, ActualHeight / (h / 12700.0), 0, 0);
    }

    internal void Start()
    {
        if (_plays || _over) return;
        Place();
        var (w, _) = _preview.Presentation.SlideSize;
        var sharpness = Math.Clamp(ActualWidth * VisualTreeHelper.GetDpi(this).PixelsPerDip / Math.Max(1, w / 12700.0), 0.2, 6);
        var slide = PreparedSlide.Make(_renderer, _preview.Presentation, _preview.Slide, sharpness, false);
        var run = new SlideRun(_preview.Animations ? _preview.Slide.Timing : SlideTiming.None, slide, _preview.FirstEffect > 0 || _preview.Count is not null ? (_preview.FirstEffect, _preview.Count) : null);
        _stage = new SlideStage(slide, run);
        var now = _clock.Now;
        if (_preview.Transition && _preview.Slide.Transition is { Duration: > 0 } t && (t.Element is not null || t.Kind != TransitionKind.Cut))
        {
            var i = _preview.Presentation.IndexOf(_preview.Slide.Part);
            SlideStage? before = null;
            if (i > 0)
            {
                var old = PreparedSlide.Make(_renderer, _preview.Presentation, _preview.Presentation.Slides[i - 1], sharpness, false);
                before = new SlideStage(old, new SlideRun(old.Slide.Timing, old));
                before.Run.ToEnd(now);
                before.Show(now + 1e9);
            }
            _change = new SlideChange(i - 1, i, t, now);
            _transition = new TransitionStage(before, _stage, t);
            _slide.Children.Add(_transition);
        }
        else
        {
            _slide.Children.Add(_stage.Root);
            run.Begin(now);
        }
        _plays = true;
        CompositionTarget.Rendering += OnRendering;
        Step();
    }

    internal bool Plays => _plays;

    internal bool IsOver => _over;

    private void OnRendering(object? sender, EventArgs e) => Step();

    /// <summary>Shows the present moment and goes on when something is over.</summary>
    internal void Step()
    {
        if (!_plays || _stage is null) return;
        var now = _clock.Now;
        if (_transition is { } t && _change is { } c)
        {
            _stage.Show(now);
            t.Show(c.ShareAt(now));
            if (now < c.End) return;
            t.Release();
            _slide.Children.Clear();
            _slide.Children.Add(_stage.Root);
            (_transition, _change) = (null, null);
            _stage.Run.Begin(now);
        }
        _stage.Show(now);
        var run = _stage.Run;
        // an effect without an end is played once
        if (now < run.EndsAt)
        {
            _next = double.NaN;
            return;
        }
        if (double.IsNaN(_next)) _next = now + (run.AtEnd ? Rest : run.Done == 0 ? 0 : Pause);
        if (now < _next) return;
        _next = double.NaN;
        if (run.Next(now)) return;
        _over = true;
        Stop();
        _done();
    }

    private void Stop()
    {
        if (!_plays) return;
        _plays = false;
        CompositionTarget.Rendering -= OnRendering;
        _slide.Children.Clear();
        _transition?.Release();
        _transition = null;
        _stage = null;
        _renderer.Release(SceneUse.Show);
    }
}
