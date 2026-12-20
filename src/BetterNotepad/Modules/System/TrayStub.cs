using System.Diagnostics;
using System.Runtime;
using System.Runtime.InteropServices;
using BetterNotepad.Core;
using static BetterNotepad.Modules.Sys.SysNative;

namespace BetterNotepad.Modules.Sys;

/// <summary>What ended the light tray mode: the full program acts on it once it is up (<see cref="SystemModule.AfterLightTray"/>).</summary>
internal enum TrayWake
{
    None,
    /// <summary>Click on the tray icon (or its notification).</summary>
    Show,
    /// <summary>Right click on the tray icon.</summary>
    Menu,
    /// <summary>The global hotkey: window up with a note ready.</summary>
    Summon,
    /// <summary>The ghost-mode hotkey.</summary>
    Ghost,
    /// <summary>The program was started again (a file from Explorer, a plain second start).</summary>
    Message,
    /// <summary>The daily check found a newer release.</summary>
    Update,
    /// <summary>"--quit" from the uninstaller, or the message loop ended.</summary>
    Quit,
}

/// <summary>
/// The light way to wait in the tray after an autostart with Windows. Nothing of the program is loaded — no UI
/// framework, no settings, no session, no graphics device: only the tray icon, the global hotkeys, the pipe a second
/// start talks to and the timer of the daily update check (the check itself runs in a short-lived process of its own).
/// Whatever the user does next — a click on the icon, the hotkey, a file opened from Explorer — ends this mode and the
/// full program starts in this very process, exactly as an autostart always did, and then does what was asked.
/// What it needs to know comes from <see cref="TrayState"/>. Used only when nothing has to be on screen at startup (one
/// window in the session) and no file was passed; in every other case, or when anything here fails, the full program starts.
/// Nothing in this class may touch a WPF type: that would load the framework this mode exists to avoid.
/// </summary>
internal static unsafe partial class TrayStub
{
    // the icon identity SystemTray uses: it takes the icon over instead of adding a second one
    private const uint IconId = 1;
    private const int CallbackMessage = WM_APP + 1;
    private const int InstanceMessageArrived = WM_APP + 2;
    private const int UpdateCheckDone = WM_APP + 3;
    private const int WM_TIMER = 0x0113;
    private const int SummonId = 0x4E40, GhostId = 0x4E41;
    private const nuint UpdateTimer = 1, SettleTimer = 2, TestTimer = 3;

    /// <summary>Exit codes of the update check process (<see cref="UpdateService.CheckInOwnProcess"/>).</summary>
    public const int CheckUpToDate = 0, CheckFailed = 2, CheckDisabled = 3, CheckAvailable = 10;

    private static readonly MessageHook HookDelegate = Hook;
    private static readonly Queue<InstanceMessage> Messages = new();

    private static TrayState _state = new();
    private static nint _hwnd;
    private static nint _icon;
    private static bool _iconOwned, _iconAdded, _summonBound, _checking;
    private static uint _taskbarCreated;
    private static DateTime _notBeforeUtc;
    private static TrayWake _testWake;

    /// <summary>The light mode ran in this process (the main window then starts hidden, as after any autostart).</summary>
    public static bool Ran { get; private set; }

    public static TrayWake Reason { get; private set; }

    /// <summary>
    /// Autostart ("--minimized") with the tray on, no file to open and a session that shows nothing at startup.
    /// A test instance only on request (BETTERNOTEPAD_STUB=1); it gets no tray icon and no hotkeys.
    /// </summary>
    public static bool ShouldRun(string[] args)
    {
        if (Array.FindIndex(args, a => a.Equals("--minimized", StringComparison.OrdinalIgnoreCase)) < 0) return false;
        if (Program.Args.Length > 0 || Program.Instance is not { IsPrimary: true }) return false;
        if (AppEnv.TestMode && Environment.GetEnvironmentVariable("BETTERNOTEPAD_STUB") != "1") return false;
        return TrayState.Load() is { TrayEnabled: true, Windows: <= 1 };
    }

    /// <summary>Waits in the tray until something needs the program. False: quit now (asked to); true: start the full program.</summary>
    public static bool Run()
    {
        try
        {
            if (TrayState.Load() is not { } state) return true;
            _state = state;
            Ran = true;
            Log.Info("tray: light mode, the program loads when it is first needed");
            _hwnd = MessageWindow.Handle;
            MessageWindow.AddHook(HookDelegate);
            if (!AppEnv.TestMode)
            {
                _taskbarCreated = RegisterWindowMessage("TaskbarCreated");
                RegisterHotkeys();
                AddIcon();
            }
            else if (Environment.GetEnvironmentVariable("BETTERNOTEPAD_STUB_WAKE") is { Length: > 0 } wake)
            {
                // tests: "<milliseconds>:<reason>" ends the mode by itself
                var parts = wake.Split(':');
                if (parts.Length == 2 && uint.TryParse(parts[0], out var ms) && Enum.TryParse(parts[1], ignoreCase: true, out _testWake)) SetTimer(_hwnd, TestTimer, ms, 0);
            }
            Program.Instance!.Listen(OnInstanceMessage);
            ScheduleUpdateCheck();
            SetTimer(_hwnd, SettleTimer, 3000, 0);

            MSG msg;
            while (Reason == TrayWake.None)
            {
                if (GetMessageW(&msg, 0, 0, 0) <= 0)
                {
                    Reason = TrayWake.Quit; // WM_QUIT or a broken queue
                    break;
                }
                TranslateMessage(&msg);
                DispatchMessageW(&msg);
            }
        }
        catch (Exception ex)
        {
            Log.Error("tray: light mode failed, starting the program", ex);
        }

        if (_hwnd != 0)
        {
            KillTimer(_hwnd, UpdateTimer);
            KillTimer(_hwnd, SettleTimer);
            KillTimer(_hwnd, TestTimer);
            UnregisterHotKey(_hwnd, SummonId);
            UnregisterHotKey(_hwnd, GhostId);
            MessageWindow.RemoveHook(HookDelegate);
        }
        Log.Info($"tray: light mode ends ({Reason})");
        if (AppEnv.TestMode) Log.Info("tray: light mode had loaded: " + LoadedAssemblies()); // tests: nothing of the UI framework may be here
        if (Reason != TrayWake.Quit) return true;
        DropIcon();
        MessageWindow.Dispose();
        return false;
    }

    private static string LoadedAssemblies()
    {
        var names = new List<string>();
        foreach (var a in AppDomain.CurrentDomain.GetAssemblies()) names.Add(a.GetName().Name ?? "?");
        names.Sort(StringComparer.Ordinal);
        return names.Count + ": " + string.Join(", ", names);
    }

    private static void Wake(TrayWake reason)
    {
        if (Reason == TrayWake.None) Reason = reason;
    }

    private static nint Hook(nint hwnd, int msg, nint wParam, nint lParam, ref bool handled)
    {
        switch (msg)
        {
            case CallbackMessage:
                handled = true;
                switch ((int)(lParam & 0xFFFF))
                {
                    case WM_LBUTTONUP or NIN_BALLOONUSERCLICK:
                        Wake(TrayWake.Show);
                        break;
                    case WM_RBUTTONUP or WM_CONTEXTMENU:
                        Wake(TrayWake.Menu);
                        break;
                }
                break;
            case WM_HOTKEY:
                handled = true;
                Wake((int)wParam == GhostId ? TrayWake.Ghost : TrayWake.Summon);
                break;
            case InstanceMessageArrived:
                handled = true;
                Wake(QuitRequested() ? TrayWake.Quit : TrayWake.Message);
                break;
            case UpdateCheckDone:
                handled = true;
                OnUpdateCheckDone((int)wParam);
                break;
            case WM_TIMER:
                handled = true;
                KillTimer(hwnd, (nuint)wParam);
                switch ((nuint)wParam)
                {
                    case UpdateTimer:
                        StartUpdateCheck();
                        break;
                    case SettleTimer:
                        Settle();
                        break;
                    case TestTimer:
                        Wake(_testWake);
                        break;
                }
                break;
            default:
                // Explorer restarted (or the taskbar was not ready at logon): the icon has to be added again
                if (_taskbarCreated != 0 && (uint)msg == _taskbarCreated) AddIcon();
                break;
        }
        return 0;
    }

    /// <summary>Startup is over: what it left behind goes back to Windows. After this nothing runs until a message arrives.</summary>
    private static void Settle()
    {
        GCSettings.LargeObjectHeapCompactionMode = GCLargeObjectHeapCompactionMode.CompactOnce;
        GC.Collect(2, GCCollectionMode.Aggressive, blocking: true, compacting: true);
        GC.WaitForPendingFinalizers();
        UI.Native.ReleaseFreeHeapMemory();
        UI.Native.EmptyWorkingSet(UI.Native.CurrentProcess);
        if (AppEnv.TestMode) Log.Info("tray: light mode at rest: " + ProcessCounters.Summary()); // tests: the numbers from the inside
    }

    // ───────────── tray icon ─────────────

    private static string Tip() => _summonBound && _state.SummonText.Length > 0 ? $"{AppInfo.ProductName} ({_state.SummonText})" : AppInfo.ProductName;

    private static NOTIFYICONDATA Data(uint flags) => new()
    {
        cbSize = sizeof(NOTIFYICONDATA),
        hWnd = _hwnd,
        uID = IconId,
        uFlags = flags,
        uCallbackMessage = CallbackMessage,
        hIcon = _icon,
    };

    private static void AddIcon()
    {
        if (_icon == 0) _icon = LoadSmallAppIcon(SysEnv.CurrentExe, out _iconOwned);
        var d = Data(NIF_MESSAGE | NIF_ICON | NIF_TIP);
        CopyTo(d.szTip, Tip(), 128);
        _iconAdded = Shell_NotifyIcon(NIM_ADD, ref d) || Shell_NotifyIcon(NIM_MODIFY, ref d);
        if (!_iconAdded) Log.Warn("tray: icon not added yet (taskbar not ready); will retry on TaskbarCreated");
    }

    /// <summary>
    /// The full program's tray icon continues the one shown here (same window, same id — no flicker, same place in the
    /// tray). Returns false when this mode did not run; the icon handle then belongs to the caller.
    /// </summary>
    public static bool TakeIcon(out nint icon, out bool owned)
    {
        icon = _icon;
        owned = _iconOwned;
        if (!Ran || _icon == 0) return false;
        _icon = 0;
        _iconAdded = false;
        return true;
    }

    /// <summary>Removes the icon if nobody took it over (quit, or the full program runs without a tray icon after all).</summary>
    public static void DropIcon()
    {
        if (_iconAdded)
        {
            var d = Data(0);
            Shell_NotifyIcon(NIM_DELETE, ref d);
            _iconAdded = false;
        }
        if (_iconOwned && _icon != 0) DestroyIcon(_icon);
        _icon = 0;
    }

    private static void RegisterHotkeys()
    {
        // unusable or taken combinations simply do not register; the full program reports that when it runs
        if (_state.SummonKey != 0) _summonBound = RegisterHotKey(_hwnd, SummonId, _state.SummonModifiers | MOD_NOREPEAT, _state.SummonKey);
        if (_state.GhostKey != 0) RegisterHotKey(_hwnd, GhostId, _state.GhostModifiers | MOD_NOREPEAT, _state.GhostKey);
    }

    // ───────────── second start ─────────────

    /// <summary>Runs on a pool thread: the message waits in the queue, the window is told.</summary>
    private static void OnInstanceMessage(InstanceMessage message)
    {
        lock (Messages) Messages.Enqueue(message);
        PostMessageW(_hwnd, InstanceMessageArrived, 0, 0);
    }

    private static bool QuitRequested()
    {
        lock (Messages)
        {
            foreach (var m in Messages)
                if (Array.FindIndex(m.Args, a => a.Equals("--quit", StringComparison.OrdinalIgnoreCase)) >= 0) return true;
        }
        return false;
    }

    /// <summary>Messages from second starts that arrived while this mode ran or ended; the full program handles them.</summary>
    public static List<InstanceMessage> TakeMessages()
    {
        lock (Messages)
        {
            var all = new List<InstanceMessage>(Messages);
            Messages.Clear();
            return all;
        }
    }

    // ───────────── daily update check ─────────────

    private static void ScheduleUpdateCheck()
    {
        if (_state.UpdateMode == "off") return;
        // a test instance makes no network calls unless a local fake is configured (UpdateService.ApiUrl)
        if (AppEnv.TestMode && string.IsNullOrEmpty(Environment.GetEnvironmentVariable("BETTERNOTEPAD_UPDATE_URL"))) return;
        var wait = UpdateSchedule.NextDelay(_state.LastCheckUtc, DateTime.UtcNow, _notBeforeUtc);
        SetTimer(_hwnd, UpdateTimer, (uint)Math.Min(wait.TotalMilliseconds, int.MaxValue), 0);
    }

    /// <summary>The check runs in a process of its own, so the network libraries never stay in this one.</summary>
    private static void StartUpdateCheck()
    {
        if (_checking) return;
        _checking = true;
        var hwnd = _hwnd;
        var thread = new Thread(() =>
        {
            var code = CheckFailed;
            try
            {
                var psi = new ProcessStartInfo(SysEnv.CurrentExe!) { UseShellExecute = false, CreateNoWindow = true };
                psi.ArgumentList.Add(UpdateService.CheckFlag);
                var args = Environment.GetCommandLineArgs();
                for (var i = 1; i < args.Length; i++)
                {
                    if (args[i].Equals("--test-mode", StringComparison.OrdinalIgnoreCase)) psi.ArgumentList.Add(args[i]);
                    else if (args[i].Equals("--data-dir", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length)
                    {
                        psi.ArgumentList.Add(args[i]);
                        psi.ArgumentList.Add(args[++i]);
                    }
                }
                using var p = Process.Start(psi);
                if (p is not null)
                {
                    if (p.WaitForExit(60000)) code = p.ExitCode;
                    else p.Kill();
                }
            }
            catch (Exception ex)
            {
                Log.Warn("tray: update check not run: " + ex.Message);
            }
            PostMessageW(hwnd, UpdateCheckDone, code, 0);
        })
        {
            IsBackground = true,
            Name = "Update check",
        };
        thread.Start();
    }

    private static void OnUpdateCheckDone(int code)
    {
        _checking = false;
        SetTimer(_hwnd, SettleTimer, 3000, 0); // starting the check left a little behind
        switch (code)
        {
            case CheckAvailable:
                Wake(TrayWake.Update); // the program takes it from here: notification, dialog or automatic install
                break;
            case CheckUpToDate:
                _state.LastCheckUtc = DateTime.UtcNow;
                _state.Save();
                ScheduleUpdateCheck();
                break;
            case CheckDisabled:
                break;
            default:
                _notBeforeUtc = DateTime.UtcNow.AddHours(1); // offline or failed: quietly try again later
                ScheduleUpdateCheck();
                break;
        }
    }

    // ───────────── Win32 ─────────────

    [StructLayout(LayoutKind.Sequential)]
    private struct MSG
    {
        public nint hwnd;
        public uint message;
        public nint wParam;
        public nint lParam;
        public uint time;
        public int x;
        public int y;
        public uint lPrivate;
    }

    [LibraryImport("user32.dll")]
    private static partial int GetMessageW(MSG* msg, nint hwnd, uint min, uint max);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool TranslateMessage(MSG* msg);

    [LibraryImport("user32.dll")]
    private static partial nint DispatchMessageW(MSG* msg);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool PostMessageW(nint hwnd, uint msg, nint wParam, nint lParam);

    [LibraryImport("user32.dll")]
    private static partial nuint SetTimer(nint hwnd, nuint id, uint milliseconds, nint callback);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool KillTimer(nint hwnd, nuint id);
}
