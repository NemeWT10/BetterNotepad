using System.Globalization;
using System.Runtime.InteropServices;

namespace BetterNotepad.Core;

/// <summary>
/// This process's memory counters in one line, for test logs. On its own and free of any UI type: the light tray mode
/// logs it, and a class that mentions the UI framework would load it there.
/// </summary>
internal static partial class ProcessCounters
{
    public static string Summary()
    {
        var c = new PROCESS_MEMORY_COUNTERS_EX2 { cb = (uint)Marshal.SizeOf<PROCESS_MEMORY_COUNTERS_EX2>() };
        if (!GetProcessMemoryInfo(-1, ref c, c.cb)) return "counters not available";
        return $"private bytes {Mb(c.PrivateUsage)} MB, section commit {Mb((nuint)c.SharedCommitUsage)} MB, private working set {Mb(c.PrivateWorkingSetSize)} MB, working set {Mb(c.WorkingSetSize)} MB";
    }

    private static string Mb(nuint bytes) => (bytes / 1048576.0).ToString("0.0", CultureInfo.InvariantCulture);

    [StructLayout(LayoutKind.Sequential)]
    private struct PROCESS_MEMORY_COUNTERS_EX2
    {
        public uint cb;
        public uint PageFaultCount;
        public nuint PeakWorkingSetSize;
        public nuint WorkingSetSize;
        public nuint QuotaPeakPagedPoolUsage;
        public nuint QuotaPagedPoolUsage;
        public nuint QuotaPeakNonPagedPoolUsage;
        public nuint QuotaNonPagedPoolUsage;
        public nuint PagefileUsage;
        public nuint PeakPagefileUsage;
        public nuint PrivateUsage;
        public nuint PrivateWorkingSetSize;
        public ulong SharedCommitUsage;
    }

    [LibraryImport("psapi.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool GetProcessMemoryInfo(nint process, ref PROCESS_MEMORY_COUNTERS_EX2 counters, uint cb);
}
