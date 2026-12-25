using System.Diagnostics;

namespace BetterNotepad.Slides.Wpf.Show;

/// <summary>The time of a show in milliseconds. It can stand still: with it everything does, animations and the change of slides alike.</summary>
internal sealed class ShowClock
{
    private readonly Func<double> _real;
    private double _lost;
    private double? _stoppedAt;

    /// <param name="real">Another source of time, for tests; milliseconds.</param>
    public ShowClock(Func<double>? real = null)
    {
        var watch = Stopwatch.StartNew();
        _real = real ?? (() => watch.Elapsed.TotalMilliseconds);
    }

    public double Now => (_stoppedAt ?? _real()) - _lost;

    public bool IsStopped => _stoppedAt is not null;

    public void Stop() => _stoppedAt ??= _real();

    public void Go()
    {
        if (_stoppedAt is not { } at) return;
        _lost += _real() - at;
        _stoppedAt = null;
    }

    /// <summary>Takes a stretch of time out: work that stood in the way of an animation, so that it goes on where it was instead of jumping.</summary>
    public void Skip(double ms) => _lost += Math.Max(0, ms);
}

/// <summary>How long the talk has lasted: counts from the first slide, can be stopped and set back by the speaker.</summary>
internal sealed class TalkTimer(Func<double> now)
{
    private double _from = now();
    private double? _stoppedAt;

    public TimeSpan Elapsed => TimeSpan.FromMilliseconds(Math.Max(0, (_stoppedAt ?? now()) - _from));

    public bool IsRunning => _stoppedAt is null;

    public void Toggle()
    {
        if (_stoppedAt is { } at)
        {
            _from += now() - at;
            _stoppedAt = null;
        }
        else _stoppedAt = now();
    }

    public void Reset()
    {
        _from = now();
        if (_stoppedAt is not null) _stoppedAt = _from;
    }
}
