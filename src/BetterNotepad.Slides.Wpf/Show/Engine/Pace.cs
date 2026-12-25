using System.Collections.Immutable;
using BetterNotepad.Slides.Timing;

namespace BetterNotepad.Slides.Wpf.Show.Engine;

/// <summary>How far something has come at a time: repeating, going back again, getting faster and slower.</summary>
internal static class Pace
{
    /// <summary>What the share of the time is as a share of the way when it starts slowly and ends slowly.</summary>
    /// <param name="accelerate">Share of the time spent getting faster.</param>
    public static double Smooth(double t, double accelerate, double decelerate)
    {
        if (accelerate <= 0 && decelerate <= 0) return t;
        if (accelerate + decelerate > 1) (accelerate, decelerate) = (accelerate / (accelerate + decelerate), decelerate / (accelerate + decelerate));
        var speed = 1 / (1 - accelerate / 2 - decelerate / 2);
        if (t < accelerate) return speed * t * t / (2 * accelerate);
        return t <= 1 - decelerate ? speed * (t - accelerate / 2) : 1 - speed * (1 - t) * (1 - t) / (2 * decelerate);
    }

    /// <summary>A tmFilter: straight lines between its points.</summary>
    public static double Bend(double t, ImmutableArray<(double Time, double Value)> filter)
    {
        if (filter.IsDefaultOrEmpty) return t;
        if (t <= filter[0].Time) return filter[0].Value;
        for (var i = 1; i < filter.Length; i++)
        {
            var (a, b) = (filter[i - 1], filter[i]);
            if (t <= b.Time) return b.Time > a.Time ? a.Value + (b.Value - a.Value) * (t - a.Time) / (b.Time - a.Time) : b.Value;
        }
        return filter[^1].Value;
    }

    /// <summary>One run and all its repetitions.</summary>
    public static double Whole(double duration, double repeat, bool reverse) => duration * (reverse ? 2 : 1) * repeat;

    /// <summary>
    /// The share of the way of a behavior at a time counted from the start of its effect; null = it does nothing (not begun, or over and
    /// nothing of it stays).
    /// </summary>
    public static double? Of(Behavior b, double time)
    {
        var t = time - b.Delay;
        if (t < 0) return null;
        double share;
        if (double.IsInfinity(b.Duration)) share = b is SetBehavior ? 1 : 0;
        else
        {
            var whole = Whole(b.Duration, b.Repeat, b.AutoReverse);
            if (t >= whole)
            {
                // what was set and is played backwards ends as if it had not been set
                if (!b.Holds || (b is SetBehavior && b.AutoReverse)) return null;
                share = b.AutoReverse ? 0 : b.Repeat % 1 is > 0 and var part ? part : 1;
            }
            else
            {
                share = t % (b.Duration * (b.AutoReverse ? 2 : 1)) / b.Duration;
                if (share > 1) share = 2 - share;
            }
        }
        if (b is SetBehavior) return 1;
        return Bend(Smooth(share, b.Accelerate, b.Decelerate), b.TimeFilter);
    }

    /// <summary>When the last of an effect's behaviors is over, one run of it, counted from its start.</summary>
    public static double LengthOf(AnimationEffect e)
    {
        var length = 0.0;
        foreach (var b in e.Behaviors)
            if (!b.ForBrowsers && b.Delay + Whole(b.Duration, double.IsFinite(b.Repeat) ? b.Repeat : 1, b.AutoReverse) is var end && double.IsFinite(end)) length = Math.Max(length, end);
        return length;
    }
}
