#if DEBUG
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;

namespace BetterNotepad.Modules.Office;

/// <summary>
/// Real keyboard, mouse and drop input for the self test: messages posted to a window of this process, on the hidden desktop. The
/// keyboard and mouse of the user are neither read nor moved; key states and the layout are set for this thread alone.
/// </summary>
internal static partial class OwnWindowInput
{
    private const int KeyDown = 0x100, KeyUp = 0x101, MouseMove = 0x200, LeftDown = 0x201, LeftUp = 0x202;

    [LibraryImport("user32.dll", EntryPoint = "PostMessageW")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool PostMessage(IntPtr window, int message, IntPtr w, IntPtr l);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool SetKeyboardState([In] byte[] state);

    [LibraryImport("user32.dll")]
    private static partial int GetKeyboardLayoutList(int count, [Out] IntPtr[]? list);

    [LibraryImport("user32.dll")]
    private static partial IntPtr ActivateKeyboardLayout(IntPtr layout, uint flags);

    [LibraryImport("user32.dll", EntryPoint = "MapVirtualKeyW")]
    private static partial uint MapVirtualKey(uint code, uint kind);

    [LibraryImport("user32.dll")]
    private static partial IntPtr SetFocus(IntPtr window);

    /// <summary>A layout of a language (0x0415 = Polish) for this thread, when Windows has it loaded already; none is ever added.</summary>
    public static bool UseLayout(int language)
    {
        var list = new IntPtr[GetKeyboardLayoutList(0, null)];
        GetKeyboardLayoutList(list.Length, list);
        foreach (var l in list)
            if (((long)l & 0xFFFF) == language) return ActivateKeyboardLayout(l, 0) != IntPtr.Zero;
        return false;
    }

    private static IntPtr HandleOf(Visual v) => ((HwndSource)PresentationSource.FromVisual(v)!).Handle;

    [LibraryImport("user32.dll")]
    private static partial IntPtr GetCapture();

    /// <summary>What holds the mouse although it is none of the main window: a menu or form somebody forgot to close. Null = nothing.</summary>
    public static string? Holding(Window w)
    {
        var h = GetCapture();
        if (h == IntPtr.Zero || h == new WindowInteropHelper(w).Handle) return null;
        return HwndSource.FromHwnd(h)?.RootVisual is FrameworkElement root ? Describe(root) : h.ToString();
    }

    private static string Describe(FrameworkElement root)
    {
        var names = new List<string>();
        for (DependencyObject? d = root; d is not null && names.Count < 9; d = VisualTreeHelper.GetChildrenCount(d) > 0 ? VisualTreeHelper.GetChild(d, 0) : null) names.Add(d.GetType().Name);
        return string.Join(" > ", names);
    }

    public static void Focus(Visual v) => SetFocus(HandleOf(v));

    /// <summary>A key as the keyboard sends it: Windows makes the character of it, dead keys included.</summary>
    /// <param name="brief">
    /// Goes on as soon as the key was handled. For dead keys: Windows keeps the one that waits for its letter for all programs and
    /// desktops together, so the next key anybody types takes it.
    /// </param>
    public static async Task KeyAsync(Visual v, int key, bool ctrl = false, bool alt = false, bool shift = false, bool brief = false)
    {
        var state = new byte[256];
        void Hold(bool on, params int[] keys)
        {
            foreach (var k in keys)
                if (on) state[k] = 0x80;
        }
        Hold(ctrl, 0x11, 0xA2);
        Hold(alt, 0x12, ctrl ? 0xA5 : 0xA4); // with Ctrl it is AltGr, the right one
        Hold(shift, 0x10, 0xA0);
        SetKeyboardState(state);
        try
        {
            var scan = (int)MapVirtualKey((uint)key, 0) << 16;
            var h = HandleOf(v);
            PostMessage(h, KeyDown, key, scan | 1);
            PostMessage(h, KeyUp, key, unchecked((int)0xC0000001) | scan);
            if (brief) await v.Dispatcher.InvokeAsync(static () => { }, System.Windows.Threading.DispatcherPriority.ApplicationIdle);
            else await Task.Delay(60);
        }
        finally
        {
            SetKeyboardState(new byte[256]);
        }
    }

    /// <summary>Client coordinates in pixels, packed as in the messages.</summary>
    private static IntPtr At(FrameworkElement e, Point? at)
    {
        var source = PresentationSource.FromVisual(e)!;
        var p = source.CompositionTarget!.TransformToDevice.Transform(e.TransformToAncestor(source.RootVisual).Transform(at ?? new Point(e.ActualWidth / 2, e.ActualHeight / 2)));
        return (int)p.Y << 16 | (int)p.X & 0xFFFF;
    }

    [LibraryImport("user32.dll")]
    private static partial IntPtr SetCapture(IntPtr window);

    /// <summary>
    /// The pointer over an element. WPF believes a mouse message only when the real pointer is over the window or the window has the
    /// mouse: so it gets it. On the hidden desktop that concerns nobody else.
    /// </summary>
    public static async Task HoverAsync(FrameworkElement e, Point? at = null)
    {
        SetCapture(HandleOf(e));
        PostMessage(HandleOf(e), MouseMove, 0, At(e, at));
        await Task.Delay(40);
    }

    public static async Task ClickAsync(FrameworkElement e, Point? at = null, int times = 1)
    {
        await HoverAsync(e, at);
        for (var i = 0; i < times; i++)
        {
            PostMessage(HandleOf(e), LeftDown, 1, At(e, at));
            PostMessage(HandleOf(e), LeftUp, 0, At(e, at));
        }
        await Task.Delay(80);
    }

    /// <summary>A click on one of WPF's own controls: those look whether the button is down at that moment.</summary>
    /// <param name="letGo">Where the button is let go, when not there.</param>
    public static async Task PressAsync(FrameworkElement e, Point? at = null, Point? letGo = null)
    {
        await HoverAsync(e, at);
        var (h, place) = (HandleOf(e), At(e, at));
        var keys = new byte[256];
        keys[1] = 0x80; // the left button
        SetKeyboardState(keys);
        try
        {
            PostMessage(h, LeftDown, 1, place);
            await Task.Delay(40);
            if (letGo is not null)
            {
                PostMessage(h, MouseMove, 1, place = At(e, letGo));
                await Task.Delay(40);
            }
        }
        finally
        {
            SetKeyboardState(new byte[256]);
        }
        PostMessage(h, LeftUp, 0, place);
        await Task.Delay(80);
    }

    /// <summary>Something dragged in from another program and let go: the way it comes from OLE, through WPF's own drop target.</summary>
    public static async Task<DragDropEffects> DropAsync(FrameworkElement e, IDataObject data, Point at)
    {
        var type = typeof(DragDrop).Assembly.GetType("System.Windows.OleDropTarget", throwOnError: true)!;
        var target = Activator.CreateInstance(type, BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public, null, [HandleOf(e)], null)!;
        var contract = type.GetInterfaces().First(i => i.Name == "IOleDropTarget");
        var map = type.GetInterfaceMap(contract);
        var screen = e.PointToScreen(at);
        var where = (long)(int)screen.Y << 32 | (uint)(int)screen.X;
        const int all = (int)(DragDropEffects.Copy | DragDropEffects.Move | DragDropEffects.Link);
        int Call(string name, params object?[] arguments)
        {
            map.TargetMethods[Array.FindIndex(map.InterfaceMethods, m => m.Name == name)].Invoke(target, arguments);
            return (int)arguments[^1]!;
        }
        Call("OleDragEnter", data, 1, where, all);
        await Task.Delay(30);
        var effect = Call("OleDragOver", 1, where, all);
        if (effect != 0) effect = Call("OleDrop", data, 0, where, effect);
        await Task.Delay(120);
        return (DragDropEffects)effect;
    }
}
#endif
