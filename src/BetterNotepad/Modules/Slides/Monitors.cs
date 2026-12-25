using System.Buffers.Binary;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows;
using System.Windows.Interop;
using BetterNotepad.Core;
using BetterNotepad.Core.Localization;
using BetterNotepad.Slides.Wpf;
using BetterNotepad.UI;

namespace BetterNotepad.Modules.Slides;

/// <summary>What Windows says about the monitors, their names as in its display settings, and the few calls a slide show needs.</summary>
internal static partial class Monitors
{
    /// <summary>All monitors, the primary one first, then from left to right.</summary>
    public static unsafe IReadOnlyList<ShowScreen> All()
    {
        var handles = new List<nint>();
        var list = GCHandle.Alloc(handles);
        try
        {
            EnumDisplayMonitors(0, 0, &OnMonitor, GCHandle.ToIntPtr(list));
        }
        finally
        {
            list.Free();
        }
        var names = Names();
        var found = new List<ShowScreen>();
        foreach (var h in handles)
        {
            if (Info(h) is not { } i) continue;
            var (id, name) = names.GetValueOrDefault(i.Device, (i.Device, ""));
            var scale = GetDpiForMonitor(h, 0, out var dpi, out _) == 0 ? dpi / 96.0 : 1;
            found.Add(new ShowScreen(id, name, i.Pixels, scale, i.Primary));
        }
        return [.. found.OrderByDescending(static s => s.IsPrimary).ThenBy(static s => s.Pixels.X).ThenBy(static s => s.Pixels.Y)];
    }

    /// <summary>The monitor most of a window is on, as <see cref="ShowScreen.Id"/>.</summary>
    public static string? IdOf(Window w)
    {
        var handle = new WindowInteropHelper(w).Handle;
        return handle != 0 && Info(Native.MonitorFromWindow(handle, 2)) is { } i ? Names().GetValueOrDefault(i.Device, (i.Device, "")).Item1 : null;
    }

    [UnmanagedCallersOnly]
    private static int OnMonitor(nint monitor, nint dc, nint rect, nint list)
    {
        ((List<nint>)GCHandle.FromIntPtr(list).Target!).Add(monitor);
        return 1;
    }

    private static unsafe (string Device, Int32Rect Pixels, bool Primary)? Info(nint monitor)
    {
        // MONITORINFOEXW: size, monitor, work area, flags, name of the device
        Span<byte> b = stackalloc byte[104];
        b.Clear();
        BinaryPrimitives.WriteInt32LittleEndian(b, b.Length);
        fixed (byte* p = b)
            if (GetMonitorInfoRaw(monitor, p) == 0) return null;
        int I(ReadOnlySpan<byte> x, int at) => BinaryPrimitives.ReadInt32LittleEndian(x[at..]);
        int left = I(b, 4), top = I(b, 8), right = I(b, 12), bottom = I(b, 16);
        return (Text(b[40..]), new Int32Rect(left, top, Math.Max(0, right - left), Math.Max(0, bottom - top)), (I(b, 36) & 1) != 0);
    }

    private static string Text(ReadOnlySpan<byte> utf16)
    {
        var s = Encoding.Unicode.GetString(utf16);
        var end = s.IndexOf('\0');
        return end < 0 ? s : s[..end];
    }

    /// <summary>For every display device ("\\.\DISPLAY1") what is plugged in there: an id that stays, and the monitor's own name.</summary>
    private static unsafe Dictionary<string, (string Id, string Name)> Names()
    {
        const int pathSize = 72, modeSize = 64;
        const uint onlyActive = 2;
        var found = new Dictionary<string, (string, string)>(StringComparer.OrdinalIgnoreCase);
        for (var attempt = 0; attempt < 3; attempt++)
        {
            if (GetDisplayConfigBufferSizes(onlyActive, out var paths, out var modes) != 0) return found;
            var path = new byte[Math.Max(1, paths) * pathSize];
            var mode = new byte[Math.Max(1, modes) * modeSize];
            int error;
            fixed (byte* p = path, m = mode) error = QueryDisplayConfig(onlyActive, ref paths, p, ref modes, m, 0);
            if (error == 122) continue; // a monitor came in between
            if (error != 0) return found;
            for (var i = 0; i < paths; i++)
            {
                var one = path.AsSpan(i * pathSize, pathSize);
                // source: adapter (8), id (4), …; target 20 bytes further on
                if (Ask(1, 84, one[..12]) is not { } source || Ask(2, 420, one.Slice(20, 12)) is not { } target) continue;
                var name = Text(target.AsSpan(36, 128)).Trim();
                var id = Text(target.AsSpan(164, 256));
                var technology = BinaryPrimitives.ReadUInt32LittleEndian(target.AsSpan(24));
                if (technology is 0x80000000 or 6 or 11 or 13) name = Loc.T("office.show.screenBuiltIn"); // internal, LVDS, embedded DisplayPort / UDI: a laptop's own
                var device = Text(source.AsSpan(20, 64));
                found.TryAdd(device, (id.Length > 0 ? id : device, name));
            }
            return found;
        }
        return found;

        static byte[]? Ask(uint what, int size, ReadOnlySpan<byte> adapterAndId)
        {
            var b = new byte[size];
            BinaryPrimitives.WriteUInt32LittleEndian(b, what);
            BinaryPrimitives.WriteInt32LittleEndian(b.AsSpan(4), size);
            adapterAndId.CopyTo(b.AsSpan(8));
            fixed (byte* p = b) return DisplayConfigGetDeviceInfo(p) == 0 ? b : null;
        }
    }

    /// <summary>Lets a window cover a rectangle of the desktop, in physical pixels: monitors may have different scales.</summary>
    public static void Fill(Window w, Int32Rect to)
    {
        const uint noActivate = 0x10, noOrder = 0x4;
        var handle = new WindowInteropHelper(w).EnsureHandle();
        // twice: the first move may change the window's scale, and with it the size Windows gives it
        SetWindowPos(handle, 0, to.X, to.Y, to.Width, to.Height, noActivate | noOrder);
        SetWindowPos(handle, 0, to.X, to.Y, to.Width, to.Height, noActivate | noOrder);
    }

    /// <summary>The screen saver and the energy settings wait. A test leaves the computer alone.</summary>
    public static void StayOn(bool on)
    {
        const uint continuous = 0x80000000, system = 1, display = 2;
        if (!AppEnv.TestMode) SetThreadExecutionState(on ? continuous | system | display : continuous);
    }

    /// <summary>This process runs on a desktop nobody sees (tests), not on the one the user works on.</summary>
    public static unsafe bool OnHiddenDesktop
    {
        get
        {
            Span<byte> b = stackalloc byte[512];
            b.Clear();
            fixed (byte* p = b)
                if (GetUserObjectInformation(GetThreadDesktop(GetCurrentThreadId()), 2, p, (uint)b.Length, out _) == 0) return false;
            return Text(b).StartsWith("BetterNotepadTest-", StringComparison.Ordinal);
        }
    }

    [LibraryImport("user32.dll")]
    private static unsafe partial int EnumDisplayMonitors(nint dc, nint clip, delegate* unmanaged<nint, nint, nint, nint, int> each, nint data);

    [LibraryImport("user32.dll", EntryPoint = "GetMonitorInfoW")]
    private static unsafe partial int GetMonitorInfoRaw(nint monitor, byte* info);

    [LibraryImport("shcore.dll")]
    private static partial int GetDpiForMonitor(nint monitor, int type, out uint x, out uint y);

    [LibraryImport("user32.dll")]
    private static partial int GetDisplayConfigBufferSizes(uint flags, out uint paths, out uint modes);

    [LibraryImport("user32.dll")]
    private static unsafe partial int QueryDisplayConfig(uint flags, ref uint pathCount, byte* paths, ref uint modeCount, byte* modes, nint topology);

    [LibraryImport("user32.dll")]
    private static unsafe partial int DisplayConfigGetDeviceInfo(byte* request);

    [LibraryImport("user32.dll")]
    private static partial int SetWindowPos(nint hwnd, nint after, int x, int y, int width, int height, uint flags);

    [LibraryImport("kernel32.dll")]
    private static partial uint SetThreadExecutionState(uint flags);

    [LibraryImport("kernel32.dll")]
    private static partial uint GetCurrentThreadId();

    [LibraryImport("user32.dll")]
    private static partial nint GetThreadDesktop(uint thread);

    [LibraryImport("user32.dll", EntryPoint = "GetUserObjectInformationW")]
    private static unsafe partial int GetUserObjectInformation(nint handle, int index, byte* info, uint length, out uint needed);
}
