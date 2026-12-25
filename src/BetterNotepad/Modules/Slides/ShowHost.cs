using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Media;
using BetterNotepad.Core;
using BetterNotepad.Core.Localization;
using BetterNotepad.Core.Settings;
using BetterNotepad.Modules.Office;
using BetterNotepad.Slides.Wpf;
using BetterNotepad.UI;
using BetterNotepad.UI.Controls;
using BetterNotepad.UI.Windows;

namespace BetterNotepad.Modules.Slides;

/// <summary>
/// The app's side of a slide show: monitors and which of them the audience sees, windows that fill them, a screen that stays on. One per
/// view of a presentation; holds nothing while no show runs.
/// </summary>
internal sealed class ShowHost(IOfficeHost host) : IShowHost
{
    private const int WM_DISPLAYCHANGE = 0x7E;

    private readonly List<Window> _open = [];
    private int _awake;

    /// <summary>The monitors of a test instance: it never looks at those of the computer it runs on.</summary>
    internal static IReadOnlyList<ShowScreen> TestScreens { get; set; } = OneScreen;

    internal static IReadOnlyList<ShowScreen> OneScreen => [new("test-1", "Test screen", new Int32Rect(0, 0, 1280, 720), 1, true)];

    internal static IReadOnlyList<ShowScreen> TwoScreens => [new("test-1", "Test screen", new Int32Rect(0, 0, 1280, 720), 1, true), new("test-2", "Projector", new Int32Rect(1280, 0, 1024, 768), 1, false)];

    public IReadOnlyList<ShowScreen> Screens
    {
        get
        {
            var all = AppEnv.TestMode ? TestScreens : Monitors.All();
            if (all.Count == 0) all = OneScreen;
            var own = host.Window is { } w && !AppEnv.TestMode ? Monitors.IdOf(w) : all[0].Id;
            return [.. all.Select((s, i) => s with { HasApp = s.Id == own, Name = s.Name.Length > 0 ? s.Name : Loc.T("office.show.screenNumber", i + 1) })];
        }
    }

    public event Action? ScreensChanged;

    /// <summary>Windows of the show that are open (tests).</summary>
    internal IReadOnlyList<Window> Windows => _open;

    internal bool IsAwake => _awake > 0;

    private static SlidesSettings Settings => SettingsService.I.Get<SlidesSettings>();

    // ───────────── which monitor ─────────────

    public async Task<ShowPlan?> PlanAsync(bool ask = false, bool? presenter = null)
    {
        var screens = Screens;
        if (screens.Count == 1) return new ShowPlan(screens[0], null);
        var wanted = presenter ?? Settings.PresenterView;
        var known = screens.FirstOrDefault(s => s.Id == Settings.AudienceScreen);
        if (known is null || ask)
        {
            if (host.Window is not MainWindow w) return PlanFor(known ?? Guess(screens), screens, wanted);
            if (await AskAsync(w, screens, known ?? Guess(screens), wanted, ask) is not { } answer) return null;
            (known, wanted) = answer;
            if (presenter is null || ask) Settings.PresenterView = wanted;
            Keep(known);
        }
        return PlanFor(known, screens, wanted);
    }

    /// <summary>The projector is hardly ever the monitor one works on.</summary>
    private static ShowScreen Guess(IReadOnlyList<ShowScreen> screens) => screens.FirstOrDefault(static s => s is { HasApp: false, IsPrimary: false }) ?? screens.FirstOrDefault(static s => !s.HasApp) ?? screens[0];

    /// <summary>The speaker sits where the app is, unless the audience looks at that very monitor.</summary>
    internal static ShowPlan PlanFor(ShowScreen audience, IReadOnlyList<ShowScreen> screens, bool presenter) =>
        new(audience, !presenter ? null : screens.Where(s => s.Id != audience.Id).OrderByDescending(static s => s.HasApp).ThenByDescending(static s => s.IsPrimary).FirstOrDefault());

    public void Remember(ShowPlan plan) => Keep(plan.Audience);

    private static void Keep(ShowScreen s) => (Settings.AudienceScreen, Settings.AudienceScreenName) = (s.Id, s.Name);

    private static async Task<(ShowScreen Audience, bool Presenter)?> AskAsync(MainWindow w, IReadOnlyList<ShowScreen> screens, ShowScreen first, bool presenter, bool only)
    {
        var form = new StackPanel();
        var choices = new List<RadioButton>();
        foreach (var s in screens)
        {
            var name = SettingsUi.Label(s.Name, 13, "Brush.Text");
            var detail = SettingsUi.Label($"{s.Pixels.Width} × {s.Pixels.Height}" + (s.HasApp ? " · " + Loc.T("office.show.screenApp") : ""), 12, "Brush.TextDim");
            var texts = new StackPanel { Margin = new Thickness(12, 0, 0, 0), Children = { name, detail } };
            var row = new StackPanel { Orientation = Orientation.Horizontal, Children = { SettingsUi.Glyph("\uE7F4", 20, null), texts } };
            var choice = new RadioButton { Content = row, GroupName = "show.screen", IsChecked = s == first, Tag = s, Uid = "show.screen." + s.Id };
            choice.SetResourceReference(FrameworkElement.StyleProperty, "NavItem");
            AutomationProperties.SetName(choice, s.Name);
            choices.Add(choice);
            form.Children.Add(choice);
        }
        var second = new CheckBox { IsChecked = presenter, Uid = "show.presenter" };
        second.SetResourceReference(FrameworkElement.StyleProperty, "Switch");
        AutomationProperties.SetName(second, Loc.T("office.show.withPresenter"));
        var text = SettingsUi.Label(Loc.T("office.show.withPresenter"), 13, "Brush.Text");
        text.Margin = new Thickness(12, 0, 0, 0);
        form.Children.Add(new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(12, 12, 0, 0), Children = { second, text } });
        var answer = await w.DialogLayer.Show(Loc.T("office.show.screenTitle"), Loc.T("office.show.screenText"),
        [
            new DialogButton("ok", Loc.T(only ? "office.show.keep" : "office.show.go"), DialogButtonKind.Primary, IsDefault: true),
            new DialogButton("cancel", Loc.T("common.cancel"), DialogButtonKind.Ghost, IsCancel: true),
        ], form, Glyphs.Slides);
        return answer == "ok" && choices.FirstOrDefault(static c => c.IsChecked == true)?.Tag is ShowScreen picked ? (picked, second.IsChecked == true) : null;
    }

    // ───────────── windows ─────────────

    public Window? Open(ShowWindowRole role, FrameworkElement content, ShowScreen? screen, string title)
    {
        if (AppEnv.TestMode && !Monitors.OnHiddenDesktop)
        {
            Log.Info("show: a test instance opens no window outside of its own desktop");
            return null;
        }
        var fills = screen is not null && role != ShowWindowRole.Window;
        var w = new Window
        {
            Title = title, Content = content, Background = role == ShowWindowRole.Audience ? Brushes.Black : null, UseLayoutRounding = true, ShowActivated = !AppEnv.TestMode, Icon = host.Window?.Icon,
            WindowStartupLocation = fills ? WindowStartupLocation.Manual : WindowStartupLocation.CenterOwner, WindowStyle = fills ? WindowStyle.None : WindowStyle.SingleBorderWindow,
            ResizeMode = fills ? ResizeMode.NoResize : ResizeMode.CanResize, Topmost = role == ShowWindowRole.Audience,
        };
        if (role != ShowWindowRole.Audience) w.SetResourceReference(Control.BackgroundProperty, "Brush.Bg");
        w.SetResourceReference(Control.FontFamilyProperty, "Font.Ui");
        if (!fills)
        {
            (w.Width, w.Height, w.MinWidth, w.MinHeight) = (1100, 700, 480, 320);
            if (host.Window is { IsVisible: true } owner) w.Owner = owner;
            else w.WindowStartupLocation = WindowStartupLocation.CenterScreen;
        }
        var handle = new WindowInteropHelper(w).EnsureHandle();
        if (!fills) WindowEffects.Apply(w);
        HwndSource.FromHwnd(handle)?.AddHook(Hook);
        if (fills)
        {
            Place(w, screen!);
            // Windows offers another size when the window arrives on a monitor with another scale
            w.DpiChanged += (_, _) => w.Dispatcher.BeginInvoke(() =>
            {
                if (_open.Contains(w) && w.Tag is ShowScreen now) Place(w, now);
            });
        }
        w.Closed += (_, _) => _open.Remove(w);
        _open.Add(w);
        w.Show();
        if (!AppEnv.TestMode && role != ShowWindowRole.Presenter) w.Activate();
        return w;
    }

    public void Place(Window window, ShowScreen screen)
    {
        window.Tag = screen;
        Monitors.Fill(window, screen.Pixels);
    }

    /// <summary>
    /// Something the user asked for opens outside of the show (a web page, a document in a tab): the audience's window lets it come in front
    /// until somebody goes back to the show.
    /// </summary>
    public void StepAside()
    {
        foreach (var w in _open.Where(static w => w.Topmost).ToList())
        {
            w.Topmost = false;
            void Back(object? sender, EventArgs e)
            {
                w.Activated -= Back;
                w.Topmost = true;
            }
            // (it may still be on its way to losing the keyboard)
            w.Dispatcher.BeginInvoke(() => w.Activated += Back, System.Windows.Threading.DispatcherPriority.ApplicationIdle);
        }
    }

    private nint Hook(nint hwnd, int msg, nint w, nint l, ref bool handled)
    {
        // every window hears of it, one word is enough
        if (msg == WM_DISPLAYCHANGE && _open.Count > 0 && new WindowInteropHelper(_open[0]).Handle == hwnd) _open[0].Dispatcher.BeginInvoke(RaiseScreensChanged);
        return 0;
    }

    internal void RaiseScreensChanged() => ScreensChanged?.Invoke();

    /// <summary>The tab goes: so do its windows.</summary>
    public void CloseAll()
    {
        foreach (var w in _open.ToList()) w.Close();
        while (_awake > 0) Rest();
    }

    // ───────────── screen on ─────────────

    public IDisposable KeepAwake()
    {
        if (_awake++ == 0) Monitors.StayOn(true);
        return new Awake(this);
    }

    private void Rest()
    {
        if (_awake > 0 && --_awake == 0) Monitors.StayOn(false);
    }

    private sealed class Awake(ShowHost of) : IDisposable
    {
        private bool _done;

        public void Dispose()
        {
            if (_done) return;
            _done = true;
            of.Rest();
        }
    }
}
