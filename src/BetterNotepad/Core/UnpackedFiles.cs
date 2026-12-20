using System.IO;
using Microsoft.Win32.SafeHandles;

namespace BetterNotepad.Core;

/// <summary>
/// The release exe is one compressed file that unpacks itself once into <c>%TEMP%\.net\BetterNotepad\&lt;build id&gt;</c> and
/// runs from there (see the project file: libraries mapped from disk cost far less memory than libraries unpacked into
/// memory on every start). This class looks after that folder:
/// <list type="bullet">
/// <item><see cref="Hold"/> keeps every unpacked file open while the program runs, so a disk cleaner cannot remove a
/// library that is not loaded yet — it would be missing when a PDF or a preview is first opened days later. Files removed
/// while the program is not running are unpacked again at the next start.</item>
/// <item><see cref="Sweep"/> removes the folders of other builds that nobody has started for a week; each update would
/// otherwise leave its ~170 MB behind.</item>
/// </list>
/// A dev build (exe next to its dlls) has no such folder and nothing happens.
/// </summary>
internal static class UnpackedFiles
{
    /// <summary>How long a folder of another build stays after its last start.</summary>
    internal static readonly TimeSpan KeepUnused = TimeSpan.FromDays(7);

    private static readonly List<SafeFileHandle> Held = new();

    /// <summary>The folder this process was unpacked into, or null (dev build, or any layout that is not the host's).</summary>
    public static string? Folder { get; } = Find(Environment.ProcessPath, AppContext.BaseDirectory, Environment.GetEnvironmentVariable("DOTNET_BUNDLE_EXTRACT_BASE_DIR"));

    /// <summary>The folder that holds the unpacked builds of this exe (<c>…\.net\BetterNotepad</c>), or null.</summary>
    public static string? Root => Folder is null ? null : Path.GetDirectoryName(Folder);

    /// <summary>
    /// The unpack folder for an exe and its application base: only <c>&lt;base&gt;\&lt;exe name&gt;\&lt;build id&gt;</c> where the base is the
    /// host's default (a folder named <c>.net</c>) or the one from DOTNET_BUNDLE_EXTRACT_BASE_DIR. Anything else is not ours.
    /// </summary>
    internal static string? Find(string? exe, string? appBase, string? extractBase)
    {
        try
        {
            if (string.IsNullOrEmpty(exe) || string.IsNullOrEmpty(appBase)) return null;
            var folder = Path.GetFullPath(appBase).TrimEnd('\\', '/');
            if (string.Equals(folder, Path.GetDirectoryName(Path.GetFullPath(exe)), StringComparison.OrdinalIgnoreCase)) return null;
            var root = Path.GetDirectoryName(folder);
            var parent = root is null ? null : Path.GetDirectoryName(root);
            if (root is null || parent is null) return null;
            if (!string.Equals(Path.GetFileName(root), Path.GetFileNameWithoutExtension(exe), StringComparison.OrdinalIgnoreCase)) return null;
            var hostDefault = string.Equals(Path.GetFileName(parent), ".net", StringComparison.OrdinalIgnoreCase);
            var configured = !string.IsNullOrWhiteSpace(extractBase)
                && string.Equals(Path.GetFullPath(extractBase).TrimEnd('\\', '/'), parent, StringComparison.OrdinalIgnoreCase);
            return hostDefault || configured ? folder : null;
        }
        catch
        {
            return null;
        }
    }

    /// <summary>Holds the files and sweeps old folders on a background thread: nothing here may slow the start down.</summary>
    public static void LookAfter()
    {
        if (Folder is not { } folder) return;
        var thread = new Thread(() =>
        {
            try
            {
                var held = Hold(folder);
                // a test instance removes nothing outside the test area: it sweeps only a folder the test tools pointed it at
                if (AppEnv.TestMode && string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("DOTNET_BUNDLE_EXTRACT_BASE_DIR"))) return;
                var swept = Sweep(Path.GetDirectoryName(folder)!, folder, DateTime.UtcNow);
                if (swept.Count > 0) Log.Info($"unpacked files: {held} held, removed {swept.Count} unused folder(s) of other builds");
            }
            catch (Exception ex)
            {
                Log.Warn("unpacked files: " + ex.Message);
            }
        })
        {
            IsBackground = true,
            Priority = ThreadPriority.BelowNormal,
            Name = "Unpacked files",
        };
        thread.Start();
    }

    /// <summary>Opens every file under <paramref name="folder"/> for reading (others may read, nobody may delete). Returns how many are held.</summary>
    internal static int Hold(string folder)
    {
        foreach (var file in Directory.EnumerateFiles(folder, "*", SearchOption.AllDirectories))
        {
            try
            {
                var handle = File.OpenHandle(file, FileMode.Open, FileAccess.Read, FileShare.Read);
                lock (Held) Held.Add(handle);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                // opened exclusively by someone else right now: skip it
            }
        }
        lock (Held) return Held.Count;
    }

    /// <summary>Lets go of the held files (tests).</summary>
    internal static void Release()
    {
        lock (Held)
        {
            foreach (var h in Held) h.Dispose();
            Held.Clear();
        }
    }

    /// <summary>
    /// Stamps <paramref name="own"/> as used now and removes the other unpacked builds under <paramref name="root"/> whose
    /// stamp is older than <see cref="KeepUnused"/>. A folder somebody runs from is never removed: it is renamed first, and a
    /// folder with a file in use cannot be renamed. Returns the removed folders.
    /// </summary>
    internal static List<string> Sweep(string root, string own, DateTime nowUtc)
    {
        var removed = new List<string>();
        try
        {
            Directory.SetLastWriteTimeUtc(own, nowUtc);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // read-only location: the folder just keeps its age
        }
        foreach (var dir in Directory.GetDirectories(root))
        {
            try
            {
                if (string.Equals(dir.TrimEnd('\\'), own.TrimEnd('\\'), StringComparison.OrdinalIgnoreCase)) continue;
                var leftover = dir.EndsWith(Doomed, StringComparison.OrdinalIgnoreCase); // renamed earlier, the delete did not finish
                if (!leftover)
                {
                    if (!LooksUnpacked(dir) || nowUtc - Directory.GetLastWriteTimeUtc(dir) < KeepUnused) continue;
                    var doomed = dir + Doomed;
                    if (Directory.Exists(doomed)) Directory.Delete(doomed, recursive: true);
                    Directory.Move(dir, doomed);
                    Directory.Delete(doomed, recursive: true);
                }
                else
                {
                    Directory.Delete(dir, recursive: true);
                }
                removed.Add(dir);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                // in use by a running copy, or not ours to remove: leave it
            }
        }
        return removed;
    }

    private const string Doomed = ".remove";

    /// <summary>A folder the host unpacked a self-contained build into always holds the runtime.</summary>
    private static bool LooksUnpacked(string dir) => File.Exists(Path.Combine(dir, "coreclr.dll"));
}
