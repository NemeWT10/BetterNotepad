using System.Collections.Concurrent;
using System.IO;
using BetterNotepad.Office.Package;

namespace BetterNotepad.Slides.Wpf.Show.Media;

/// <summary>
/// The player of Windows wants files: films and sounds of the presentation are written into the app's own folder for the time of the show
/// and deleted after it. What a crash has left there goes with the next show.
/// </summary>
internal sealed class MediaFiles : IDisposable
{
    private const string Prefix = "show-";

    /// <summary>So long a file is tried to be deleted. Usually it is free after a quarter of a second; on a very busy computer it may take many.</summary>
    internal TimeSpan Patience { get; init; } = TimeSpan.FromMinutes(2);

    /// <summary>What was held even longer, by the player or by another program: tried again with each film that comes later.</summary>
    private static readonly ConcurrentDictionary<string, bool> Left = new(StringComparer.OrdinalIgnoreCase);

    private readonly OfficePackage _package;
    private readonly string _folder;
    private readonly string _own = $"{Prefix}{Environment.ProcessId}-{Guid.NewGuid():N}";
    private readonly Dictionary<string, Task<string?>> _files = new(StringComparer.OrdinalIgnoreCase);
    private bool _gone;

    public MediaFiles(OfficePackage package, string folder)
    {
        (_package, _folder) = (package, folder);
        Task.Run(() =>
        {
            foreach (var path in Left.Keys)
                if (Delete(path)) Left.TryRemove(path, out _);
            Sweep(folder);
        });
    }

    /// <summary>The path of a source; written when it is asked for the first time. Null = it cannot be read.</summary>
    public Task<string?> Get(MediaSource source)
    {
        if (source.Path is { } outside) return Task.FromResult<string?>(outside);
        if (source.Part is not { } part) return Task.FromResult<string?>(null);
        lock (_files)
        {
            if (_gone) return Task.FromResult<string?>(null);
            if (_files.TryGetValue(part, out var known)) return known;
            var name = Path.Combine(_folder, $"{_own}-{_files.Count}{Extension(part)}");
            return _files[part] = Task.Run(() => Write(part, name));
        }
    }

    /// <summary>Only what can be a plain ending: the name comes from the file.</summary>
    private static string Extension(string part) => Path.GetExtension(part).ToLowerInvariant() is { Length: > 1 and < 7 } e && e.Skip(1).All(char.IsAsciiLetterOrDigit) ? e : ".bin";

    private string? Write(string part, string path)
    {
        var begun = false;
        try
        {
            Directory.CreateDirectory(_folder);
            using var from = _package.OpenRead(part);
            using var to = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.Read);
            begun = true;
            from.CopyTo(to);
            return path;
        }
        catch (Exception)
        {
            // damaged, the disk is full, the presentation was closed meanwhile: such a film is not played, and the half of it that is there goes
            if (begun && !Delete(path)) Left[path] = true;
            return null;
        }
    }

    public void Dispose()
    {
        Task<string?>[] files;
        lock (_files)
        {
            _gone = true;
            files = [.. _files.Values];
            _files.Clear();
        }
        // the player lets go of a file a moment after it was closed
        if (files.Length > 0) Gone = Task.Run(async () =>
        {
            foreach (var f in files)
            {
                if (await f.ConfigureAwait(false) is not { } path) continue;
                var since = System.Diagnostics.Stopwatch.StartNew();
                for (var pause = 50.0; !Delete(path) && since.Elapsed < Patience; pause = Math.Min(pause * 1.3, 2000)) await Task.Delay((int)pause).ConfigureAwait(false);
                if (File.Exists(path)) Left[path] = true;
            }
        });
    }

    /// <summary>All files are deleted (tests).</summary>
    internal Task Gone { get; private set; } = Task.CompletedTask;

    private static bool Delete(string path)
    {
        try
        {
            File.Delete(path);
            return true;
        }
        catch (DirectoryNotFoundException)
        {
            return true; // somebody took the whole folder away
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            return false;
        }
    }

    /// <summary>Deletes what shows of programs that are not running any more have left.</summary>
    internal static void Sweep(string folder)
    {
        try
        {
            if (!Directory.Exists(folder)) return;
            foreach (var f in Directory.EnumerateFiles(folder, Prefix + "*"))
            {
                var id = Path.GetFileName(f)[Prefix.Length..].Split('-')[0];
                if (int.TryParse(id, out var process) && process != Environment.ProcessId && !Runs(process)) Delete(f);
            }
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            // next time
        }

        static bool Runs(int id)
        {
            try
            {
                using var p = System.Diagnostics.Process.GetProcessById(id);
                return true;
            }
            catch (ArgumentException)
            {
                return false;
            }
        }
    }
}
