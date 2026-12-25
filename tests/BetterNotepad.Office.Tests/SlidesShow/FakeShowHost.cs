using System.Windows;
using BetterNotepad.Office.Tests.WordViews;
using BetterNotepad.Slides.Wpf;

namespace BetterNotepad.Office.Tests.SlidesShow;

/// <summary>Invented screens, and windows that are made but never shown: nothing of a test can appear on a screen.</summary>
internal sealed class FakeShowHost : IShowHost
{
    public static readonly ShowScreen Laptop = new("laptop", "Laptop", new Int32Rect(0, 0, 1366, 768), 1, true) { HasApp = true }, Projector = new("projector", "Projector", new Int32Rect(1366, 0, 1280, 720), 1, false);

    public List<ShowScreen> Now { get; } = [Laptop];
    public bool Dark { get; init; } = true;
    public bool GivesUp { get; init; }
    public bool Refuses { get; init; }
    public List<(ShowWindowRole Role, Window Window, FrameworkElement Content)> Open { get; } = [];
    public Dictionary<Window, ShowScreen?> Places { get; } = [];
    public ShowPlan? Remembered { get; private set; }
    public int Awake { get; private set; }

    public IReadOnlyList<ShowScreen> Screens => Now;

    public event Action? ScreensChanged;

    public int Listeners => ScreensChanged?.GetInvocationList().Length ?? 0;

    public void Change(params ShowScreen[] screens)
    {
        Now.Clear();
        Now.AddRange(screens);
        ScreensChanged?.Invoke();
    }

    public Task<ShowPlan?> PlanAsync(bool ask = false, bool? presenter = null)
    {
        if (GivesUp) return Task.FromResult<ShowPlan?>(null);
        return Task.FromResult<ShowPlan?>(Now.Count == 1 ? new ShowPlan(Now[0], null) : new ShowPlan(Now[1], presenter == false ? null : Now[0]));
    }

    public void Remember(ShowPlan plan) => Remembered = plan;

    Window? IShowHost.Open(ShowWindowRole role, FrameworkElement content, ShowScreen? screen, string title)
    {
        if (Refuses) return null;
        // never shown: a window without Show() has no place on any desktop
        var w = new Window { Title = title, Content = content, Resources = Dark ? TestTheme.Aurora() : TestTheme.Daylight(), ShowActivated = false, ShowInTaskbar = false };
        w.Closed += (_, _) => Open.RemoveAll(o => ReferenceEquals(o.Window, w));
        Open.Add((role, w, content));
        Places[w] = screen;
        var (width, height) = screen is { } s ? (s.Pixels.Width, s.Pixels.Height) : (1100, 700);
        ShowHarness.Arrange(content, width, height);
        return w;
    }

    public void Place(Window window, ShowScreen screen)
    {
        Places[window] = screen;
        if (window.Content is FrameworkElement e) ShowHarness.Arrange(e, screen.Pixels.Width, screen.Pixels.Height);
    }

    public IDisposable KeepAwake()
    {
        Awake++;
        return new Rest(this);
    }

    private sealed class Rest(FakeShowHost of) : IDisposable
    {
        public void Dispose() => of.Awake--;
    }
}
