using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;
using BetterNotepad.Slides.Wpf;

namespace SlidesShowCheck;

/// <summary>Real windows for a show, but only on a desktop made for tests: everywhere else nothing is opened.</summary>
internal sealed partial class HiddenHost(Int32Rect audience, Int32Rect? presenter) : IShowHost
{
    public static readonly string? Desktop = NameOfDesktop();

    /// <summary>This process runs where nobody can see its windows. Anything else, also not knowing, counts as visible.</summary>
    public static bool IsHidden => Desktop?.StartsWith("BetterNotepadTest-", StringComparison.Ordinal) == true;

    public List<Window> Windows { get; } = [];

    public int Listeners { get; private set; }

    public int Awake { get; private set; }

    public IReadOnlyList<ShowScreen> Screens { get; } = presenter is { } p
        ? [new("own", "Own", p, 1, true) { HasApp = true }, new("big", "Projector", audience, 1, false)] : [new("big", "Projector", audience, 1, true)];

    public event Action? ScreensChanged
    {
        add => Listeners++;
        remove => Listeners--;
    }

    public Task<ShowPlan?> PlanAsync(bool ask = false, bool? presenter = null) => Task.FromResult<ShowPlan?>(new ShowPlan(Screens[^1], Screens.Count > 1 ? Screens[0] : null));

    public void Remember(ShowPlan plan)
    {
    }

    public Window? Open(ShowWindowRole role, FrameworkElement content, ShowScreen? screen, string title)
    {
        if (!IsHidden || screen is null) return null;
        var w = new Window { Title = title, Content = content, WindowStyle = WindowStyle.None, ResizeMode = ResizeMode.NoResize, ShowActivated = false, ShowInTaskbar = false, WindowStartupLocation = WindowStartupLocation.Manual, Background = role == ShowWindowRole.Audience ? Brushes.Black : null };
        w.Closed += (_, _) => Windows.Remove(w);
        Place(w, screen);
        Windows.Add(w);
        w.Show();
        return w;
    }

    public void Place(Window window, ShowScreen screen) => SetWindowPos(new WindowInteropHelper(window).EnsureHandle(), 0, screen.Pixels.X, screen.Pixels.Y, screen.Pixels.Width, screen.Pixels.Height, 0x14);

    public IDisposable KeepAwake()
    {
        Awake++;
        return new Rest(this);
    }

    private sealed class Rest(HiddenHost of) : IDisposable
    {
        public void Dispose() => of.Awake--;
    }

    private static unsafe string? NameOfDesktop()
    {
        var name = stackalloc char[256];
        return GetUserObjectInformation(GetThreadDesktop(GetCurrentThreadId()), 2, name, 512, out _) != 0 ? new string(name) : null;
    }

    [LibraryImport("user32.dll")]
    private static partial int SetWindowPos(nint window, nint after, int x, int y, int width, int height, uint flags);

    [LibraryImport("kernel32.dll")]
    private static partial uint GetCurrentThreadId();

    [LibraryImport("user32.dll")]
    private static partial nint GetThreadDesktop(uint thread);

    [LibraryImport("user32.dll", EntryPoint = "GetUserObjectInformationW")]
    private static unsafe partial int GetUserObjectInformation(nint handle, int index, char* info, uint length, out uint needed);
}
