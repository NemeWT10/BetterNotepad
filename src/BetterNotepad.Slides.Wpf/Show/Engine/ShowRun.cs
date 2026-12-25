using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Timing;

namespace BetterNotepad.Slides.Wpf.Show.Engine;

/// <summary>A slide on its way in.</summary>
/// <param name="From">The slide before (its place in the presentation); −1 = from black.</param>
internal sealed record SlideChange(int From, int To, Transition Transition, double Start)
{
    public double End => Start + Transition.Duration;

    /// <summary>The slide before as it looked when it was left.</summary>
    public SlideRun? Before { get; init; }

    public double ShareAt(double now) => Transition.Duration <= 0 ? 1 : Math.Clamp((now - Start) / Transition.Duration, 0, 1);
}

/// <summary>
/// The way through a presentation: which slide is shown, what comes next, when it goes on by itself. Like <see cref="SlideRun"/> it knows
/// neither a clock nor a window.
/// </summary>
internal sealed class ShowRun
{
    private readonly Presentation _presentation;
    private readonly ShowSettings _settings;
    private readonly Func<Slide, SlideRun> _play;
    private readonly List<int> _seen = [];
    private readonly int _first, _last;
    private double _shownAt;
    private bool _begun;

    /// <param name="start">Place of the slide to begin with; a hidden one is shown when it is asked for.</param>
    /// <param name="play">Makes the animations of a slide ready.</param>
    public ShowRun(Presentation presentation, ShowSettings settings, int start, Func<Slide, SlideRun> play, double now)
    {
        (_presentation, _settings, _play) = (presentation, settings, play);
        (_first, _last) = settings.Range is var (from, to) ? (Math.Clamp(from - 1, 0, Count - 1), Math.Clamp(to - 1, 0, Count - 1)) : (0, Count - 1);
        if (_last < _first) (_first, _last) = (_last, _first);
        start = Math.Clamp(start, 0, Count - 1);
        // from the start: hidden slides at the beginning are left out
        if (start == 0) start = _first;
        if (start == _first && _presentation.Slides[start].Hidden) start = After(start) ?? start;
        Index = start;
        Run = play(Slide);
        Enter(start, now, -1, null);
    }

    private int Count => _presentation.Slides.Length;

    public int Index { get; private set; }

    public Slide Slide => _presentation.Slides[Index];

    public SlideRun Run { get; private set; }

    /// <summary>The slide that is coming in; null while one stands.</summary>
    public SlideChange? Change { get; private set; }

    /// <summary>Behind the last slide: black, one more click closes the show.</summary>
    public bool IsOver { get; private set; }

    /// <summary>The show is to be closed.</summary>
    public bool IsClosed { get; private set; }

    public bool RunsByItself => _settings.Mode == "kiosk";

    /// <summary>The slide that comes after this one; null = none.</summary>
    public int? Following => After(Index) ?? (_settings.Loop || RunsByItself ? FirstShown : null);

    public int? LastViewed => _seen.Count > 0 ? _seen[^1] : null;

    /// <summary>Another slide is shown, or the end.</summary>
    public event Action? Moved;

    private int FirstShown => !_presentation.Slides[_first].Hidden ? _first : After(_first) ?? _first;

    private int? After(int index)
    {
        for (var i = index + 1; i <= (index <= _last ? _last : Count - 1); i++)
            if (!_presentation.Slides[i].Hidden) return i;
        return null;
    }

    private int? Before(int index)
    {
        for (var i = index - 1; i >= (index >= _first ? _first : 0); i--)
            if (!_presentation.Slides[i].Hidden) return i;
        return null;
    }

    // ───────────── moving on ─────────────

    /// <summary>A click with the mouse: it only goes on where the slide allows it.</summary>
    public bool Click(double now)
    {
        if (RunsByItself) return false;
        if (Change is null && !IsOver && Run.AtEnd && Slide.Transition is { OnClick: false }) return false;
        Next(now);
        return true;
    }

    /// <summary>The next step or the next slide.</summary>
    public void Next(double now)
    {
        if (IsOver)
        {
            IsClosed = true;
            return;
        }
        if (Change is not null)
        {
            // the slide is there at once
            Arrive(now);
            return;
        }
        if (Run.Next(now)) return;
        NextSlide(now);
    }

    /// <summary>The next slide whatever is left on this one.</summary>
    public void NextSlide(double now)
    {
        if (IsOver)
        {
            IsClosed = true;
            return;
        }
        if (Following is { } next) Enter(next, now, Index, Run);
        else
        {
            Change = null;
            IsOver = true;
            Moved?.Invoke();
        }
    }

    /// <summary>The next slide although it is hidden.</summary>
    public void NextHidden(double now)
    {
        if (!IsOver && Index + 1 < Count) Enter(Index + 1, now, Index, Run);
    }

    /// <summary>One step back, or the slide before with everything on it.</summary>
    public void Previous(double now)
    {
        if (IsOver)
        {
            IsOver = false;
            Moved?.Invoke();
            return;
        }
        if (Change is null && Run.Back(now)) return;
        if (Change is { From: >= 0 } change) ShowAtEnd(change.From, now);
        else if (Before(Index) is { } before) ShowAtEnd(before, now);
        else
        {
            Change = null;
            Run.To(0, now);
            Run.Begin(now);
        }
    }

    public void PreviousSlide(double now)
    {
        if (IsOver) Previous(now);
        else if (Before(Index) is { } before) ShowAtEnd(before, now);
    }

    public void GoTo(int index, double now)
    {
        if (index < 0 || index >= Count) return;
        IsOver = false;
        Enter(index, now, Index, Run);
    }

    public void GoToFirst(double now) => GoTo(FirstShown, now);

    public void GoToLast(double now) => GoTo(!_presentation.Slides[_last].Hidden ? _last : Before(_last) ?? _last, now);

    public void Close() => IsClosed = true;

    private void Enter(int index, double now, int from, SlideRun? before)
    {
        if (from >= 0 && from != index) _seen.Add(from);
        Index = index;
        Run = _play(Slide);
        Run.Reset();
        _begun = false;
        // from black there is something to be seen only when the slide says so
        var t = Slide.Transition is { } own && (own.Element is not null || own.Kind != TransitionKind.Cut) ? own : null;
        if (t is not null && t.Duration > 0 && !(t.Kind == TransitionKind.Cut && !t.ThroughBlack)) Change = new SlideChange(from, index, t, now) { Before = before };
        else Arrive(now);
        Moved?.Invoke();
    }

    private void ShowAtEnd(int index, double now)
    {
        if (index != Index) _seen.Add(Index);
        Index = index;
        Change = null;
        Run = _play(Slide);
        Run.ToEnd(now);
        _begun = true;
        _shownAt = now;
        Moved?.Invoke();
    }

    private void Arrive(double now)
    {
        Change = null;
        _shownAt = now;
        if (_begun) return;
        _begun = true;
        if (!_settings.WithoutAnimation) Run.Begin(now);
        else Run.ToEnd(now);
    }

    // ───────────── time ─────────────

    /// <summary>When the show goes on by itself: the slide is there, the time for it is over, or an effect begins. Infinity = it waits for the speaker.</summary>
    public double DueAt(double now)
    {
        if (IsOver || IsClosed) return double.PositiveInfinity;
        if (Change is { } c) return c.End;
        return Math.Min(Run.WakesAt(now), GoesOnAt);
    }

    private double GoesOnAt
    {
        get
        {
            if (Change is not null || !_settings.UseTimings || Slide.Transition?.After is not { } after) return double.PositiveInfinity;
            // clicks that are left are made one after the other, each when the one before is over
            return Math.Max(_shownAt + after, Run.EndsAt);
        }
    }

    /// <summary>Does what is due. True = the picture has to be made anew also when nothing moves.</summary>
    public bool Tick(double now)
    {
        if (IsOver || IsClosed) return false;
        var any = false;
        if (Change is { } c && now >= c.End)
        {
            Arrive(c.End);
            any = true;
        }
        if (Change is null && now >= GoesOnAt)
        {
            Next(now);
            any = true;
        }
        return any;
    }

    /// <summary>Pictures have to be made one after the other.</summary>
    public bool IsMoving(double now) => !IsOver && (Change is not null || Run.IsMoving(now));
}
