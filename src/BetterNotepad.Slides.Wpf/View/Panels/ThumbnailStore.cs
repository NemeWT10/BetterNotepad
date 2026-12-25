using System.Collections.Immutable;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View.Panels;

/// <summary>
/// Small pictures of slides, made in the background when a list wants to show them, the ones in sight first. The thread lives only
/// while there is something to draw. A slide that was edited keeps its old picture until the new one is there.
/// </summary>
internal sealed class ThumbnailStore(ISlideRenderer renderer, Dispatcher dispatcher) : IDisposable
{
    /// <summary>More than fit on a screen of small pictures; the ones used longest ago go first.</summary>
    private const int Most = 160;

    /// <summary>A slide that is being typed in gets its new picture after a pause.</summary>
    private const int PauseMs = 280;

    /// <summary>What a picture depends on: when all of it is the same, it is still right.</summary>
    private readonly record struct Version(SlidePage Page, ImmutableArray<SlideMaster> Masters, TextPart TableStyles, (long, long) Size, int? Number, int Pixels);

    private sealed class Entry
    {
        public BitmapSource? Picture;
        public Version Made;
        public long Used;
    }

    private sealed record Job(string Part, Presentation Presentation, Version Wanted, bool Waits);

    private readonly Dictionary<string, Entry> _entries = new(StringComparer.Ordinal);
    private readonly Lock _lock = new();
    private readonly List<Job> _queue = [];
    private CancellationTokenSource _stop = new();
    private Task _work = Task.CompletedTask;
    private long _clock;
    private bool _running;

    /// <summary>A picture is there or is another one; on the UI thread.</summary>
    public event Action<string>? Ready;

    /// <summary>The picture of a page as far as there is one; when it is missing or old, a new one is made. Asking again and again is free.</summary>
    /// <param name="pixels">Width in device pixels.</param>
    public BitmapSource? Get(Presentation presentation, SlidePage page, int? number, int pixels)
    {
        if (!_entries.TryGetValue(page.Part, out var e)) _entries[page.Part] = e = new Entry();
        e.Used = ++_clock;
        var wanted = new Version(page, presentation.Masters, presentation.TableStyles, presentation.SlideSize, number, pixels);
        if (e.Made != wanted) Queue(new Job(page.Part, presentation, wanted, e.Picture is not null && !ReferenceEquals(e.Made.Page, page)));
        return e.Picture;
    }

    /// <summary>Only these are still in sight: what waits for others is dropped.</summary>
    public void Keep(IReadOnlySet<string> parts)
    {
        lock (_lock) _queue.RemoveAll(j => !parts.Contains(j.Part));
        if (_entries.Count <= Most) return;
        foreach (var old in _entries.Where(x => !parts.Contains(x.Key)).OrderBy(static x => x.Value.Used).Take(_entries.Count - Most).Select(static x => x.Key).ToList()) _entries.Remove(old);
    }

    /// <summary>How many still wait (tests).</summary>
    internal int Waiting
    {
        get
        {
            lock (_lock) return _queue.Count;
        }
    }

    /// <summary>Everything asked for is drawn (tests).</summary>
    public Task WhenIdle()
    {
        lock (_lock) return _work;
    }

    /// <summary>Forgets all pictures (hidden tab).</summary>
    public void Release()
    {
        lock (_lock)
        {
            _queue.Clear();
            _stop.Cancel();
            _stop = new CancellationTokenSource();
        }
        _entries.Clear();
    }

    public void Dispose() => Release();

    private void Queue(Job job)
    {
        lock (_lock)
        {
            var known = _queue.FindIndex(j => j.Part == job.Part);
            if (known >= 0)
            {
                if (_queue[known].Wanted == job.Wanted) return;
                _queue.RemoveAt(known);
            }
            _queue.Add(job);
            if (_running) return;
            _running = true;
            _work = Task.Run(Run);
        }
    }

    private async Task Run()
    {
        while (true)
        {
            CancellationToken stop;
            bool waits;
            lock (_lock)
            {
                if (_queue.Count == 0)
                {
                    _running = false;
                    return;
                }
                stop = _stop.Token;
                waits = _queue.TrueForAll(static j => j.Waits);
            }
            try
            {
                if (waits) await Task.Delay(PauseMs, stop).ConfigureAwait(false);
                await StaTask.Run("Thumbnails", () => Work(stop), stop).ConfigureAwait(false);
            }
            catch (OperationCanceledException)
            {
                // released meanwhile; what was asked for after that is still in the queue
            }
        }
    }

    private void Work(CancellationToken stop)
    {
        // of usual priority: it is one thread, and with a lower one the list stays blank for long while other programs keep the computer busy
        while (!stop.IsCancellationRequested)
        {
            Job job;
            lock (_lock)
            {
                if (_queue.Count == 0) return;
                // those that only have to be renewed come last
                var next = Math.Max(0, _queue.FindIndex(static j => !j.Waits));
                job = _queue[next];
                _queue.RemoveAt(next);
            }
            BitmapSource? picture = null;
            try
            {
                picture = Draw(job);
            }
            catch (Exception)
            {
                // whatever it is, it must not cost the other slides their pictures: this one stays an empty sheet, and the canvas says what is wrong with it
            }
            dispatcher.BeginInvoke(DispatcherPriority.Background, () =>
            {
                if (stop.IsCancellationRequested || !_entries.TryGetValue(job.Part, out var e)) return;
                e.Made = job.Wanted;
                if (picture is null) return;
                e.Picture = picture;
                Ready?.Invoke(job.Part);
            });
        }
    }

    private BitmapSource? Draw(Job job)
    {
        double w = job.Presentation.SlideSize.Width / Office.Units.EmuPerPoint, h = job.Presentation.SlideSize.Height / Office.Units.EmuPerPoint;
        if (w <= 0 || h <= 0) return null;
        var k = job.Wanted.Pixels / w;
        var scene = renderer.Create(job.Presentation, job.Wanted.Page, new SceneOptions(SceneUse.Thumbnail) { PixelsPerPoint = k, SlideNumber = job.Wanted.Page is Slide ? job.Wanted.Number : null, DecodeInPlace = true, Prompts = job.Wanted.Page is not Slide });
        var v = new DrawingVisual();
        TextOptions.SetTextRenderingMode(v, TextRenderingMode.Grayscale);
        TextOptions.SetTextHintingMode(v, TextHintingMode.Fixed);
        using (var dc = v.RenderOpen())
        {
            dc.DrawRectangle(Brushes.White, null, new Rect(0, 0, job.Wanted.Pixels, Math.Ceiling(h * k)));
            dc.PushTransform(new ScaleTransform(k, k));
            scene.Draw(dc);
        }
        var b = new RenderTargetBitmap(job.Wanted.Pixels, Math.Max(1, (int)Math.Round(h * k)), 96, 96, PixelFormats.Pbgra32);
        b.Render(v);
        b.Freeze();
        return b;
    }
}
