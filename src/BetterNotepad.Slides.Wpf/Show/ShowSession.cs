using System.Windows;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Timing;
using BetterNotepad.Slides.Wpf.Show.Engine;
using BetterNotepad.Slides.Wpf.Show.Media;
using BetterNotepad.Slides.Wpf.Show.Stage;

namespace BetterNotepad.Slides.Wpf.Show;

/// <summary>What the audience sees instead of the slide.</summary>
internal enum ShowCurtain { None, Black, White }

/// <summary>
/// A show while it runs: the way through the slides, the clock, the pen, films. The windows (<see cref="Board"/>) follow it; it makes
/// pictures only while something moves and otherwise waits without costing anything. UI thread.
/// </summary>
internal sealed class ShowSession : IDisposable
{
    /// <summary>
    /// The first pictures of an animation may take longer, because what moves is painted for the first time: the clock waits for them, so
    /// that the beginning is seen. Later it never waits. A slow computer shows fewer pictures, but every animation takes its time and no more.
    /// </summary>
    private const int FirstPictures = 2;
    private const double Usual = 17;

    private readonly ISlideRenderer _renderer;
    private readonly Dispatcher _dispatcher = Dispatcher.CurrentDispatcher;
    private readonly List<Board> _boards = [];
    private readonly Dictionary<string, PreparedSlide> _prepared = new(StringComparer.Ordinal);
    private readonly DispatcherTimer _due;
    private readonly ShowOptions _options;
    private (string Part, Task<PreparedSlide> Work)? _making;
    private Ahead? _ahead;
    private bool _looping, _gone;
    private double _lastFrame;
    private int _first;
    private Slide? _heard;

    /// <summary>The slide that comes next, with everything done that takes time.</summary>
    internal sealed record Ahead(PreparedSlide Slide, SlideRun Run);

    /// <param name="sharpness">Device pixels per point where the slide is shown largest.</param>
    public ShowSession(Presentation presentation, ISlideRenderer renderer, ShowOptions options, int start, double sharpness)
    {
        (Presentation, _renderer, _options, Sharpness) = (presentation, renderer, options, sharpness);
        Clock = new ShowClock(options.Clock);
        Settings = presentation.Show;
        _due = new DispatcherTimer(DispatcherPriority.Input);
        _due.Tick += (_, _) =>
        {
            _due.Stop();
            Refresh();
        };
        if (options.MediaFolder is { } folder && presentation.Slides.Any(static s => ShowMedia.Has(s) || s.Transition?.SoundRelId is not null || s.Timing.Effects.Any(static e => e.SoundRelId is not null)))
        {
            Media = new ShowMedia(options.Package, folder, options.Folder, options.Silent) { SkipsNarration = Settings.WithoutNarration };
            Media.Changed += PaintFilms;
        }
        Run = new ShowRun(presentation, Settings, start, Play, Clock.Now);
        Timer = new TalkTimer(options.Clock ?? RealTime());
        // the file may name the color the pen begins with, in the words of its theme
        if (Settings.PenColor is { } pen && PageResolver.Of(presentation, Run.Slide).Theme.DrawingColor(pen) is { } ink) PenColor = Color.FromRgb(ink.R, ink.G, ink.B);
        Run.Moved += OnMoved;
        _dispatcher.BeginInvoke(DispatcherPriority.Background, LookAhead);

        static Func<double> RealTime()
        {
            var watch = System.Diagnostics.Stopwatch.StartNew();
            return () => watch.Elapsed.TotalMilliseconds;
        }
    }

    public Presentation Presentation { get; }

    public ShowSettings Settings { get; }

    public double Sharpness { get; }

    public ShowRun Run { get; }

    public ShowClock Clock { get; }

    public TalkTimer Timer { get; }

    public ShowInk Ink { get; } = new();

    public ShowMedia? Media { get; }

    /// <summary>Another slide, step, tool, curtain or zoom: whoever shows these asks for them again.</summary>
    public event Action? Changed;

    /// <summary>The next slide has been made in the background and can be shown at once.</summary>
    public event Action? NextReady;

    /// <summary>The show is over.</summary>
    public event Action? Ended;

    /// <summary>Pictures that were made (tests, measuring).</summary>
    internal int Frames { get; private set; }

    /// <summary>Told after every picture with the time it took to work out (measuring).</summary>
    internal Action<double>? Measured { get; set; }

    internal bool IsLooping => _looping;

    internal Ahead? Next => _ahead;

    // ───────────── slides made ready ─────────────

    private SlideRun Play(Slide slide)
    {
        if (_ahead is { } a && ReferenceEquals(a.Slide.Slide, slide)) return a.Run;
        return RunOf(Prepared(slide));
    }

    private SlideRun RunOf(PreparedSlide p) => new(Settings.WithoutAnimation ? SlideTiming.None : p.Slide.Timing, p, silent: Settings.WithoutNarration ? p.Slide.Timing.Media.Where(static m => m.IsNarration).Select(static m => m.Shape).ToHashSet() : null);

    /// <summary>A slide ready to be shown; one that is being made in the background is waited for.</summary>
    public PreparedSlide Prepared(Slide slide)
    {
        if (_prepared.TryGetValue(slide.Part, out var known)) return known;
        if (_making is { } m && m.Part == slide.Part)
        {
            try
            {
                return _prepared[slide.Part] = m.Work.GetAwaiter().GetResult();
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                // made again here
            }
        }
        return _prepared[slide.Part] = PreparedSlide.Make(_renderer, Presentation, slide, Sharpness, false);
    }

    /// <summary><see cref="Prepared"/> would not have to wait for it.</summary>
    public bool IsReady(Slide slide) => _prepared.ContainsKey(slide.Part);

    /// <summary>Another way through the current slide or the next one, for the preview of the next step.</summary>
    internal SlideRun SecondRun(PreparedSlide p) => RunOf(p);

    /// <summary>Prepares the next slide on another thread, and its visuals when nothing moves.</summary>
    private void LookAhead()
    {
        if (_gone) return;
        var next = Run.Following is { } i ? Presentation.Slides[i] : null;
        // only the slide shown, the one before and the one after stay in memory
        var keep = new HashSet<string>(StringComparer.Ordinal) { Run.Slide.Part };
        if (next is not null) keep.Add(next.Part);
        if (Run.LastViewed is { } last) keep.Add(Presentation.Slides[last].Part);
        foreach (var old in _prepared.Keys.Where(k => !keep.Contains(k)).ToList()) _prepared.Remove(old);
        if (_ahead is { } a && !ReferenceEquals(a.Slide.Slide, next)) DropAhead();
        if (next is null || _ahead is not null || ReferenceEquals(next, Run.Slide)) return;
        if (_prepared.TryGetValue(next.Part, out var ready))
        {
            Place(ready);
            return;
        }
        if (_making is { } m && m.Part == next.Part) return;
        var work = InBackground(_renderer, Presentation, next, Sharpness);
        _making = (next.Part, work);
        Media?.Prepare(next);
        Tell(work, _dispatcher, new WeakReference<ShowSession>(this));

        // neither holds this session: a show that ends while a slide is being made is gone all the same
        static Task<PreparedSlide> InBackground(ISlideRenderer renderer, Presentation presentation, Slide slide, double sharpness) =>
            Task.Factory.StartNew(() => PreparedSlide.Make(renderer, presentation, slide, sharpness, true), CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default);

        static void Tell(Task<PreparedSlide> work, Dispatcher dispatcher, WeakReference<ShowSession> to) => work.ContinueWith(t => dispatcher.BeginInvoke(DispatcherPriority.Background, () =>
        {
            if (to.TryGetTarget(out var session)) session.Made(t);
        }), TaskScheduler.Default);
    }

    private void Made(Task<PreparedSlide> work)
    {
        if (_making is { } now && ReferenceEquals(now.Work, work)) _making = null;
        if (_gone || !work.IsCompletedSuccessfully) return;
        _prepared.TryAdd(work.Result.Slide.Part, work.Result);
        LookAhead();
        NextReady?.Invoke();
    }

    private void Place(PreparedSlide p)
    {
        if (_looping)
        {
            // not in the middle of an animation
            _placeLater = p;
            return;
        }
        _placeLater = null;
        _ahead = new Ahead(p, RunOf(p));
        foreach (var b in _boards) b.SetAhead(_ahead);
    }

    private PreparedSlide? _placeLater;

    private void DropAhead()
    {
        _ahead = null;
        _placeLater = null;
        foreach (var b in _boards) b.SetAhead(null);
    }

    // ───────────── boards ─────────────

    public void Join(Board board)
    {
        _boards.Add(board);
        board.Follow(this);
        if (_ahead is { } a) board.SetAhead(a);
        Refresh();
    }

    public void Leave(Board board)
    {
        if (_boards.Remove(board)) board.Follow(null);
    }

    // ───────────── time ─────────────

    /// <summary>Works out the picture of this moment and goes on making pictures as long as something moves.</summary>
    public void Refresh()
    {
        if (_gone) return;
        Frame();
        if (_gone) return;
        var now = Clock.Now;
        var moving = Run.IsMoving(now) && !Clock.IsStopped;
        if (moving != _looping)
        {
            _looping = moving;
            (_lastFrame, _first) = (now, FirstPictures);
            if (moving) CompositionTarget.Rendering += OnRendering;
            else CompositionTarget.Rendering -= OnRendering;
        }
        _due.Stop();
        if (moving) return;
        if (!Clock.IsStopped && Run.DueAt(now) is var due && double.IsFinite(due))
        {
            _due.Interval = TimeSpan.FromMilliseconds(Math.Clamp(due - now, 1, 3_600_000));
            _due.Start();
        }
        if (_placeLater is { } p) _dispatcher.BeginInvoke(DispatcherPriority.Background, () =>
        {
            if (!_gone && ReferenceEquals(_placeLater, p) && !_looping) Place(p);
        });
    }

    private void OnRendering(object? sender, EventArgs e)
    {
        Wait();
        Refresh();
    }

    private void Wait()
    {
        if (_first <= 0) return;
        _first--;
        Clock.Skip(Clock.Now - _lastFrame - Usual);
        _lastFrame = Clock.Now;
    }

    /// <summary>What happens when WPF is about to make a picture (tests).</summary>
    internal void Render() => OnRendering(null, EventArgs.Empty);

    private void Frame()
    {
        var from = System.Diagnostics.Stopwatch.GetTimestamp();
        var now = Clock.Now;
        for (var i = 0; i < 8 && Run.Tick(now); i++)
        {
        }
        if (Run.IsClosed)
        {
            End();
            return;
        }
        foreach (var b in _boards) b.Show(now);
        if (Media is not null)
        {
            Hear();
            if (Run.Change is null)
                foreach (var cue in Run.Run.TakeCues(now)) Media.Do(cue);
        }
        Frames++;
        Measured?.Invoke(System.Diagnostics.Stopwatch.GetElapsedTime(from).TotalMilliseconds);
    }

    /// <summary>The slide has changed for the ears: films stop, the sound of the transition begins.</summary>
    private void Hear()
    {
        if (ReferenceEquals(_heard, Run.Slide)) return;
        _heard = Run.Slide;
        Media!.Enter(Run.Slide);
        if (Run.Slide.Transition is not { } t) return;
        if (t.StopsSound) Media.StopSounds();
        if (t.SoundRelId is { } sound) Media.PlaySound(Run.Slide, sound, t.SoundLoops);
    }

    private void PaintFilms()
    {
        foreach (var b in _boards) b.PaintFilms();
        Changed?.Invoke();
    }

    private void OnMoved()
    {
        Curtain = ShowCurtain.None;
        _zoom = (1, new Point(0.5, 0.5));
        _dispatcher.BeginInvoke(DispatcherPriority.Background, LookAhead);
    }

    // ───────────── what the speaker does ─────────────

    /// <summary>Runs something that moves the show on, and shows it.</summary>
    public void Do(Action<ShowRun, double> what)
    {
        if (_gone) return;
        Unpause();
        what(Run, Clock.Now);
        Refresh();
        if (!_gone) Changed?.Invoke();
    }

    /// <summary>On by a step. A curtain is only lifted, as PowerPoint does it.</summary>
    public void Forward(bool byClick = false)
    {
        if (LiftCurtain()) return;
        Do((r, now) =>
        {
            if (byClick) r.Click(now);
            else r.Next(now);
        });
    }

    public void Backward()
    {
        if (!LiftCurtain()) Do(static (r, now) => r.Previous(now));
    }

    public void GoTo(int index)
    {
        Curtain = ShowCurtain.None;
        Do((r, now) => r.GoTo(index, now));
    }

    public void Trigger(int shape) => Do((r, now) => r.Run.Trigger(shape, now));

    public ShowCurtain Curtain { get; private set; }

    public void Draw(ShowCurtain curtain)
    {
        Curtain = Curtain == curtain ? ShowCurtain.None : curtain;
        Tell();
    }

    private bool LiftCurtain()
    {
        if (Curtain == ShowCurtain.None) return false;
        Curtain = ShowCurtain.None;
        Tell();
        return true;
    }

    public bool IsPaused => Clock.IsStopped;

    public void TogglePause()
    {
        if (IsPaused) Unpause();
        else
        {
            Clock.Stop();
            Media?.HoldAll(true);
        }
        Refresh();
        Tell();
    }

    private void Unpause()
    {
        if (!IsPaused) return;
        Clock.Go();
        Media?.HoldAll(false);
    }

    private ShowTool _tool;

    public ShowTool Tool
    {
        get => _tool;
        set
        {
            _tool = value;
            if (value != ShowTool.Laser) Laser = null;
            Tell();
        }
    }

    public Color PenColor { get; set; } = Color.FromRgb(0xE8, 0x1C, 0x2E);

    public Color MarkerColor { get; set; } = Color.FromRgb(0xFF, 0xE1, 0x35);

    private Point? _laser;

    /// <summary>Where the red point is, in points of the slide.</summary>
    public Point? Laser
    {
        get => _laser;
        set
        {
            if (_laser == value) return;
            _laser = value;
            foreach (var b in _boards) b.PaintLaser();
        }
    }

    public void EraseInk() => Ink.Clear(Run.Slide.Part);

    private (double Scale, Point Middle) _zoom = (1, new Point(0.5, 0.5));

    /// <summary>How much larger the slide is shown, and which place of it (in shares) is in the middle.</summary>
    public (double Scale, Point Middle) Zoom => _zoom;

    /// <param name="at">The place that stays where it is, in shares of the slide.</param>
    public void ZoomBy(double factor, Point at)
    {
        var scale = Math.Clamp(_zoom.Scale * factor, 1, 6);
        if (scale < 1.02) scale = 1;
        var k = _zoom.Scale / scale;
        SetZoom(scale, new Point(at.X + (_zoom.Middle.X - at.X) * k, at.Y + (_zoom.Middle.Y - at.Y) * k));
    }

    public void SetZoom(double scale, Point middle)
    {
        var half = 0.5 / scale;
        var next = (scale, scale <= 1 ? new Point(0.5, 0.5) : new Point(Math.Clamp(middle.X, half, 1 - half), Math.Clamp(middle.Y, half, 1 - half)));
        if (next == _zoom) return;
        _zoom = next;
        foreach (var b in _boards) b.Place();
        Changed?.Invoke();
    }

    /// <summary>Tells the windows that something besides the slide changed.</summary>
    private void Tell()
    {
        foreach (var b in _boards) b.PaintCurtain();
        Changed?.Invoke();
    }

    // ───────────── the end ─────────────

    public bool IsEnded => _gone;

    public void End()
    {
        if (_gone) return;
        Dispose();
        Ended?.Invoke();
    }

    public void Dispose()
    {
        if (_gone) return;
        _gone = true;
        if (_looping) CompositionTarget.Rendering -= OnRendering;
        _looping = false;
        _due.Stop();
        foreach (var b in _boards) b.Follow(null);
        _boards.Clear();
        _prepared.Clear();
        _ahead = null;
        _placeLater = null;
        _making = null;
        Media?.Dispose();
        _renderer.Release(SceneUse.Show);
    }
}
