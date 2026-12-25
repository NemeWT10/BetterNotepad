using System.IO;
using System.Text;

namespace BetterNotepad.Core;

public static class FileUtil
{
    private static readonly UTF8Encoding Utf8NoBom = new(false);

    /// <summary>Writes through a temp file and swaps it in, so a crash never leaves half a file.</summary>
    public static void WriteAllTextAtomic(string path, string text) => WriteAllBytesAtomic(path, Utf8NoBom.GetBytes(text));

    public static void WriteAllBytesAtomic(string path, ReadOnlySpan<byte> bytes)
    {
        var tmp = TempFor(path);
        using (var fs = new FileStream(tmp, FileMode.Create, FileAccess.Write, FileShare.None, 64 * 1024, FileOptions.WriteThrough))
            fs.Write(bytes);
        SwapIn(tmp, path);
    }

    /// <summary>The same for content that is written piece by piece. A failure of <paramref name="write"/> leaves the file as it was.</summary>
    public static void WriteAtomic(string path, Action<Stream> write)
    {
        var tmp = TempFor(path);
        try
        {
            using var fs = new FileStream(tmp, FileMode.Create, FileAccess.Write, FileShare.None, 64 * 1024);
            write(fs);
            fs.Flush(flushToDisk: true);
        }
        catch
        {
            TryDelete(tmp);
            throw;
        }
        SwapIn(tmp, path);
    }

    private static string TempFor(string path)
    {
        var dir = Path.GetDirectoryName(Path.GetFullPath(path))!;
        Directory.CreateDirectory(dir);
        return Path.Combine(dir, "." + Path.GetFileName(path) + "." + Environment.ProcessId + ".tmp");
    }

    private static void SwapIn(string tmp, string path)
    {
        try
        {
            if (File.Exists(path))
            {
                try
                {
                    File.Replace(tmp, path, null, ignoreMetadataErrors: true);
                    return;
                }
                catch (IOException)
                {
                    // e.g. a different volume or a filter driver refusing ReplaceFile — fall back to a plain move
                }
            }
            File.Move(tmp, path, overwrite: true);
        }
        catch
        {
            TryDelete(tmp); // the file is in use or protected: nothing of ours stays next to it
            throw;
        }
    }

    private static void TryDelete(string file)
    {
        try
        {
            File.Delete(file);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // best effort
        }
    }

    /// <summary>Some program has the file open (asked after a write to it failed: a lock and missing rights look alike).</summary>
    public static bool IsInUse(string path)
    {
        try
        {
            using var h = File.OpenHandle(path, FileMode.Open, FileAccess.Read, FileShare.None);
            return false;
        }
        catch (IOException ex)
        {
            return (ex.HResult & 0xFFFF) is 32 or 33; // sharing violation, lock violation
        }
        catch (UnauthorizedAccessException)
        {
            return false;
        }
    }

    /// <summary>The path itself when nothing is there, else the first free one with a number: "slides (2)", "slides (2).png".</summary>
    public static string FreePath(string path)
    {
        var free = path;
        for (var i = 2; File.Exists(free) || Directory.Exists(free); i++) free = Path.Combine(Path.GetDirectoryName(path) ?? "", $"{Path.GetFileNameWithoutExtension(path)} ({i}){Path.GetExtension(path)}");
        return free;
    }

    public static bool PathEquals(string? a, string? b)
        => a is not null && b is not null && string.Equals(Normalize(a), Normalize(b), StringComparison.OrdinalIgnoreCase);

    public static string Normalize(string path)
    {
        try { return Path.GetFullPath(path).TrimEnd('\\', '/'); }
        catch { return path; }
    }

    public static string FormatSize(long bytes)
    {
        string[] units = ["B", "KB", "MB", "GB", "TB"];
        double v = bytes;
        var u = 0;
        while (v >= 1024 && u < units.Length - 1) { v /= 1024; u++; }
        return u == 0 ? $"{bytes} B" : $"{v:0.#} {units[u]}";
    }
}
