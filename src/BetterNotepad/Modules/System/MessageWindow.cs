using System.ComponentModel;
using System.Runtime.InteropServices;
using BetterNotepad.Core;

namespace BetterNotepad.Modules.Sys;

/// <summary>A message handler of <see cref="MessageWindow"/>; sets <paramref name="handled"/> to stop the others and the default handling.</summary>
internal delegate nint MessageHook(nint hwnd, int msg, nint wParam, nint lParam, ref bool handled);

/// <summary>
/// Invisible top-level window shared by the tray icon and the global hotkeys (created on first use, never in test mode).
/// It is a real (never shown) window, not a message-only one: only top-level windows receive the "TaskbarCreated"
/// broadcast that tells the tray icon to re-add itself after Explorer restarted.
/// A plain Win32 window with nothing of WPF behind it: the light tray mode (<see cref="TrayStub"/>) owns it before any UI
/// is loaded and hands it over to the full program, so the tray icon stays registered to the same window. Its messages
/// are dispatched by whatever loop runs on the thread that created it (the stub's own, later the WPF dispatcher).
/// </summary>
internal static unsafe partial class MessageWindow
{
    private const string ClassName = "BetterNotepad.Messages";

    private static nint _hwnd;
    private static bool _classRegistered;
    private static MessageHook[] _hooks = [];

    public static nint Handle
    {
        get
        {
            if (_hwnd == 0) Create();
            return _hwnd;
        }
    }

    /// <summary>False until something needs it (a test instance never creates it).</summary>
    public static bool Exists => _hwnd != 0;

    public static void AddHook(MessageHook hook)
    {
        _ = Handle;
        var hooks = new MessageHook[_hooks.Length + 1];
        _hooks.CopyTo(hooks, 0);
        hooks[^1] = hook;
        _hooks = hooks;
    }

    public static void RemoveHook(MessageHook hook)
    {
        var i = Array.IndexOf(_hooks, hook);
        if (i < 0) return;
        var hooks = new MessageHook[_hooks.Length - 1];
        Array.Copy(_hooks, 0, hooks, 0, i);
        Array.Copy(_hooks, i + 1, hooks, i, hooks.Length - i);
        _hooks = hooks;
    }

    public static void Dispose()
    {
        if (_hwnd != 0) DestroyWindow(_hwnd);
        _hwnd = 0;
        _hooks = [];
    }

    private static void Create()
    {
        var instance = GetModuleHandleW(null);
        fixed (char* name = ClassName)
        {
            if (!_classRegistered)
            {
                var wc = new WNDCLASSEXW
                {
                    cbSize = (uint)sizeof(WNDCLASSEXW),
                    lpfnWndProc = &WndProc,
                    hInstance = instance,
                    lpszClassName = name,
                };
                if (RegisterClassExW(&wc) == 0) throw new Win32Exception(Marshal.GetLastPInvokeError());
                _classRegistered = true;
            }
            // WS_POPUP without WS_VISIBLE: never shown; WS_EX_TOOLWINDOW: no taskbar button
            _hwnd = CreateWindowExW(0x00000080, name, name, 0x80000000, 0, 0, 0, 0, 0, 0, instance, 0);
        }
        if (_hwnd == 0) throw new Win32Exception(Marshal.GetLastPInvokeError());
    }

    [UnmanagedCallersOnly]
    private static nint WndProc(nint hwnd, uint msg, nint wParam, nint lParam)
    {
        try
        {
            var handled = false;
            foreach (var hook in _hooks)
            {
                var result = hook(hwnd, (int)msg, wParam, lParam, ref handled);
                if (handled) return result;
            }
        }
        catch (Exception ex)
        {
            Log.Error("message window", ex); // an exception must not travel back into Windows
        }
        return DefWindowProcW(hwnd, msg, wParam, lParam);
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct WNDCLASSEXW
    {
        public uint cbSize;
        public uint style;
        public delegate* unmanaged<nint, uint, nint, nint, nint> lpfnWndProc;
        public int cbClsExtra;
        public int cbWndExtra;
        public nint hInstance;
        public nint hIcon;
        public nint hCursor;
        public nint hbrBackground;
        public char* lpszMenuName;
        public char* lpszClassName;
        public nint hIconSm;
    }

    [LibraryImport("kernel32.dll")]
    private static partial nint GetModuleHandleW(char* name);

    [LibraryImport("user32.dll", SetLastError = true)]
    private static partial ushort RegisterClassExW(WNDCLASSEXW* wc);

    [LibraryImport("user32.dll", SetLastError = true)]
    private static partial nint CreateWindowExW(uint exStyle, char* className, char* windowName, uint style, int x, int y, int width, int height, nint parent, nint menu, nint instance, nint param);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool DestroyWindow(nint hwnd);

    [LibraryImport("user32.dll")]
    private static partial nint DefWindowProcW(nint hwnd, uint msg, nint wParam, nint lParam);
}
