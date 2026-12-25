using System.Drawing;
using System.Runtime.InteropServices;

namespace System.Windows.Forms;

/// <summary>The mouse pointer: what the text editor calls to hide it while the user types.</summary>
public static class Cursor
{
    public static void Hide() => _ = ShowCursor(false);

    public static void Show() => _ = ShowCursor(true);

    [DllImport("user32.dll")]
    private static extern int ShowCursor([MarshalAs(UnmanagedType.Bool)] bool show);
}

/// <summary>A monitor: what the text editor asks for to keep its completion list on the screen.</summary>
public sealed class Screen
{
    private Screen(Rectangle workingArea) => WorkingArea = workingArea;

    /// <summary>Without the taskbar, in device pixels.</summary>
    public Rectangle WorkingArea { get; }

    /// <summary>The monitor at the point, else the closest one.</summary>
    public static Screen FromPoint(Point point) => new(GetWorkingArea(point));

    public static Rectangle GetWorkingArea(Point point)
    {
        var info = new MonitorInfo { Size = Marshal.SizeOf<MonitorInfo>() };
        return GetMonitorInfoW(MonitorFromPoint(point, 2 /* MONITOR_DEFAULTTONEAREST */), ref info) ? Rectangle.FromLTRB(info.Work.Left, info.Work.Top, info.Work.Right, info.Work.Bottom) : default;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct Edges
    {
        public int Left, Top, Right, Bottom;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct MonitorInfo
    {
        public int Size;
        public Edges Monitor, Work;
        public uint Flags;
    }

    [DllImport("user32.dll")]
    private static extern nint MonitorFromPoint(Point point, uint flags);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool GetMonitorInfoW(nint monitor, ref MonitorInfo info);
}
