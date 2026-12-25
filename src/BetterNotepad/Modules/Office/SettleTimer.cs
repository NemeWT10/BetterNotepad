using System.Diagnostics;
using System.Windows.Threading;

namespace BetterNotepad.Modules.Office;

/// <summary>
/// Runs an action after a quiet moment, but at the latest <paramref name="longest"/> after the first trigger: somebody typing
/// without a pause gets a working copy too. Unlike <see cref="Core.Debouncer"/> the quiet time can grow with what the action
/// costs. No timer exists while nothing is pending.
/// </summary>
internal sealed class SettleTimer(Func<TimeSpan> quiet, TimeSpan longest, Action action)
{
    private DispatcherTimer? _timer;
    private long _first;

    public bool IsPending => _timer is not null;

    public void Trigger()
    {
        if (_timer is null)
        {
            _first = Stopwatch.GetTimestamp();
            _timer = new DispatcherTimer(DispatcherPriority.Background);
            _timer.Tick += (_, _) =>
            {
                Cancel();
                action();
            };
        }
        var left = longest - Stopwatch.GetElapsedTime(_first);
        var wait = quiet();
        if (wait > left) wait = left;
        _timer.Stop();
        _timer.Interval = wait > TimeSpan.Zero ? wait : TimeSpan.Zero;
        _timer.Start();
    }

    public void Cancel()
    {
        _timer?.Stop();
        _timer = null;
    }
}
