using System.Windows;

// The seam between the slide show and the app: the show knows slides, keys and pens; the app knows monitors, windows, what the user
// chose last time and how to keep the screen on.
namespace BetterNotepad.Slides.Wpf;

/// <summary>A monitor as the show needs it.</summary>
/// <param name="Id">Names the same monitor again after a restart or when it is plugged in again.</param>
/// <param name="Name">What people call it: "DELL U2720Q", "Built-in screen".</param>
/// <param name="Pixels">Its place on the desktop in physical pixels.</param>
/// <param name="Scale">1.5 = 150 %.</param>
public sealed record ShowScreen(string Id, string Name, Int32Rect Pixels, double Scale, bool IsPrimary)
{
    /// <summary>The app's window is on it: the one in front of the speaker.</summary>
    public bool HasApp { get; init; }
}

public enum ShowWindowRole
{
    /// <summary>What the audience sees: the whole monitor, nothing around, above everything else.</summary>
    Audience,
    /// <summary>The speaker's window with notes and the next slide: the whole monitor when it has one of its own, else an ordinary window.</summary>
    Presenter,
    /// <summary>A show in an ordinary window ("browsed by an individual").</summary>
    Window,
}

/// <summary>Which monitor shows what.</summary>
/// <param name="Presenter">Null = no presenter view (one monitor, or the user does without).</param>
public sealed record ShowPlan(ShowScreen Audience, ShowScreen? Presenter)
{
    /// <summary>The other way round: one key during the show.</summary>
    public ShowPlan Swapped => Presenter is { } p ? new ShowPlan(p, Audience) : this;
}

/// <summary>
/// What a slide show asks of the app around it. UI thread. A test instance has invented monitors and shows its windows on its hidden
/// desktop only.
/// </summary>
public interface IShowHost
{
    /// <summary>All monitors, the primary one first.</summary>
    IReadOnlyList<ShowScreen> Screens { get; }

    /// <summary>A monitor was plugged in or taken away, or its resolution changed: a show moves its windows (<see cref="Place"/>) or goes on with one.</summary>
    event Action? ScreensChanged;

    /// <summary>
    /// Which monitor the audience sees. With one there is nothing to ask; with several the user is asked once and the answer is kept for the
    /// next time, as long as that monitor is there.
    /// </summary>
    /// <param name="ask">Ask in any case (the user wants to change it).</param>
    /// <param name="presenter">
    /// True / false = with or without presenter view whatever the settings say (Alt+F5). With one monitor the plan has no place for it all the
    /// same; the show may open it as an ordinary window then.
    /// </param>
    /// <returns>Null = the user gave up.</returns>
    Task<ShowPlan?> PlanAsync(bool ask = false, bool? presenter = null);

    /// <summary>The user swapped the monitors during the show: that is the choice from now on.</summary>
    void Remember(ShowPlan plan);

    /// <summary>
    /// Makes a window and shows it. The app only gives it its place and frame: content, keys and closing are the show's. It is closed by
    /// <see cref="Window.Close"/>, or by the app when the tab goes. Null = it cannot be shown (a test outside of its hidden desktop).
    /// </summary>
    /// <param name="screen">The monitor it fills; null = an ordinary window over the app's.</param>
    Window? Open(ShowWindowRole role, FrameworkElement content, ShowScreen? screen, string title);

    /// <summary>Moves a window of the show to another monitor and lets it fill that.</summary>
    void Place(Window window, ShowScreen screen);

    /// <summary>The screen neither goes dark nor locks until the result is disposed of.</summary>
    IDisposable KeepAwake();
}
