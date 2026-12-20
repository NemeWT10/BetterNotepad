using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace BetterNotepad.Core;

/// <summary>
/// A note the running copy leaves for copies started later: its version, process id and start time (instance.info in
/// the local data folder). A copy started while another one runs hands its files over and exits — but when the running
/// one is an older version, the newer copy takes its place instead (<see cref="Program"/>). Otherwise an exe updated by
/// hand would only ever wake the old program that still sits in the tray.
/// Versions before 0.7.4 leave no note, and a note whose process is gone is stale: both mean "older".
/// Free of any UI type: the light tray mode writes it too.
/// </summary>
internal static partial class InstanceInfo
{
    private const string Header = "BetterNotepad instance 1";

    public static string FilePath => Path.Combine(AppEnv.LocalDir, "instance.info");

    /// <summary>This build's version, three parts (the assembly version; no attribute lookup, no other library).</summary>
    public static Version Mine { get; } = ThreeParts(typeof(InstanceInfo).Assembly.GetName().Version);

    private static Version ThreeParts(Version? v) => v is null ? new Version(0, 0, 0) : new Version(v.Major, Math.Max(v.Minor, 0), Math.Max(v.Build, 0));

    public static string Format(Version version, int processId, long startedFileTime)
        => string.Create(CultureInfo.InvariantCulture, $"{Header}\nversion={version.Major}.{version.Minor}.{Math.Max(version.Build, 0)}\npid={processId}\nstarted={startedFileTime}\n");

    /// <summary>Null for anything that is not a complete note.</summary>
    public static (Version Version, int ProcessId, long StartedFileTime)? Parse(string? text)
    {
        if (string.IsNullOrEmpty(text)) return null;
        var lines = text.Split('\n');
        if (lines[0].TrimEnd('\r') != Header) return null;
        Version? version = null;
        int pid = 0;
        long started = 0;
        for (var i = 1; i < lines.Length; i++)
        {
            var line = lines[i].TrimEnd('\r');
            var eq = line.IndexOf('=');
            if (eq <= 0) continue;
            var value = line[(eq + 1)..];
            switch (line[..eq])
            {
                case "version":
                    if (!Version.TryParse(value, out var v)) return null;
                    version = ThreeParts(v);
                    break;
                case "pid":
                    if (!int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out pid)) return null;
                    break;
                case "started":
                    if (!long.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out started)) return null;
                    break;
            }
        }
        return version is null || pid <= 0 || started <= 0 ? null : (version, pid, started);
    }

    /// <summary>Called by the copy that owns the single-instance lock. Never throws.</summary>
    public static void Write()
    {
        try
        {
            if (!GetProcessTimes(-1, out var created, out _, out _, out _)) return;
            File.WriteAllText(FilePath, Format(Mine, Environment.ProcessId, created), new UTF8Encoding(false));
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            Log.Warn("instance note not written: " + ex.Message);
        }
    }

    /// <summary>On a clean exit; a note left behind by a crash is recognized as stale anyway.</summary>
    public static void Clear()
    {
        try
        {
            if (Parse(Read()) is { } note && note.ProcessId == Environment.ProcessId) File.Delete(FilePath);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // stays; stale as soon as this process is gone
        }
    }

    private static string? Read()
    {
        try
        {
            var path = FilePath;
            return File.Exists(path) ? File.ReadAllText(path, Encoding.UTF8) : null;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            return null;
        }
    }

    /// <summary>The version of the copy that is running now, or null when no note of a live process says so.</summary>
    public static Version? RunningVersion()
        => Parse(Read()) is { } note && IsAlive(note.ProcessId, note.StartedFileTime) ? note.Version : null;

    /// <summary>
    /// The copy that holds the single-instance lock is older than this one. With no valid note it is a version from
    /// before notes existed — older by definition.
    /// </summary>
    public static bool RunningIsOlder() => IsOlder(RunningVersion(), Mine);

    internal static bool IsOlder(Version? running, Version mine) => running is null || running < mine;

    /// <summary>The process with this id exists, has not ended and is the one that started at that time (ids are reused).</summary>
    private static bool IsAlive(int processId, long startedFileTime)
    {
        var handle = OpenProcess(0x1000 /* PROCESS_QUERY_LIMITED_INFORMATION */, false, (uint)processId);
        if (handle == 0) return false;
        try
        {
            return GetProcessTimes(handle, out var created, out _, out _, out _) && created == startedFileTime
                && GetExitCodeProcess(handle, out var code) && code == 259 /* STILL_ACTIVE */;
        }
        finally
        {
            CloseHandle(handle);
        }
    }

    [LibraryImport("kernel32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool GetProcessTimes(nint process, out long creation, out long exit, out long kernel, out long user);

    [LibraryImport("kernel32.dll")]
    private static partial nint OpenProcess(uint access, [MarshalAs(UnmanagedType.Bool)] bool inherit, uint processId);

    [LibraryImport("kernel32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool GetExitCodeProcess(nint process, out uint code);

    [LibraryImport("kernel32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool CloseHandle(nint handle);
}
