using System.IO;
using System.Text.Json;
using BetterNotepad.Core;
using BetterNotepad.Documents;

namespace BetterNotepad.Modules.Office;

/// <summary>What the working copy of an unsaved document needs besides its content.</summary>
/// <param name="Path">The file it belongs to, null = untitled.</param>
/// <param name="Type">Format of the data ("Docx", "Xlsm"…).</param>
/// <param name="Converted">It came from a format that is only read (.doc, .xlsb…): saving asks for a new name.</param>
/// <param name="Length">Stamp of the file the content is based on (a change made meanwhile is noticed).</param>
/// <param name="State">View state at the time of writing.</param>
/// <param name="Losses">The file is OpenDocument or RTF (its name says which; the data is the docx / xlsx / pptx made from it): what of it could not be taken over. Null for other files.</param>
internal sealed record OfficeNote(string? Path, OfficeFileType Type, bool Converted, long Length, DateTime WriteUtc, string? State, int Version = 1, string[]? Losses = null);

/// <summary>
/// Unsaved Word, Excel and PowerPoint documents on disk, next to the text backups (session\backup): "&lt;id&gt;.office.data" — the document
/// as it would be saved (a protected one stays encrypted) — and "&lt;id&gt;.office.json", the note about it. Keyed by the document
/// id, so the session's own entry finds them again. The data is written in the background and swapped in only when nothing
/// was saved, reloaded or closed meanwhile.
/// </summary>
internal sealed class OfficeBackup(Guid id)
{
    private readonly Lock _lock = new();
    private readonly BackupPair _files = new(FileOf(id, "data"), FileOf(id, "json"));
    private int _epoch;
    /// <summary>The files are to go: whoever comes to them next deletes them first.</summary>
    private volatile bool _leaves;

    public string DataFile => _files.Data;

    public string NoteFile => _files.Note;

    /// <summary>A write started now is dropped when <see cref="Delete"/> runs before it is done.</summary>
    public int Epoch => Volatile.Read(ref _epoch);

    private static string FileOf(Guid id, string what) => Path.Combine(AppEnv.BackupDir, id.ToString("N") + ".office." + what);

    /// <summary>Folder of private copies of large files and of hidden tabs' documents.</summary>
    public static string CopyDir => Path.Combine(AppEnv.CacheDir, "office");

    public static string NewCopyFile() => Path.Combine(CopyDir, Guid.NewGuid().ToString("N") + ".src");

    /// <summary>Pictures of several slides on the clipboard are files: here, until the next ones or the next start.</summary>
    public static string ClipboardDir => Path.Combine(AppEnv.CacheDir, "clipboard");

    public static void ClearClipboardFiles()
    {
        try
        {
            if (Directory.Exists(ClipboardDir)) Directory.Delete(ClipboardDir, recursive: true);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            Log.Warn($"office: {ex.Message}"); // another program still reads one of them
        }
    }

    /// <summary>Films and sounds of a presentation while its show runs: the player of Windows wants files.</summary>
    public static string ShowDir => Path.Combine(AppEnv.CacheDir, "show");

    /// <summary>The same for films that play on a slide while editing.</summary>
    public static string FilmDir => Path.Combine(AppEnv.CacheDir, "film");

    /// <summary>False: something is still held by the player.</summary>
    public static bool ClearShowFiles() => Clear(ShowDir);

    /// <summary>No presentation is open: at the start and when the app quits.</summary>
    public static bool ClearFilmFiles() => Clear(FilmDir);

    private static bool Clear(string folder)
    {
        try
        {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
            return true;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            return false;
        }
    }

    /// <summary>Background thread (or the UI thread while quitting). False = overtaken by <see cref="Delete"/>.</summary>
    public bool Write(int epoch, OfficeNote note, Action<Stream> content)
    {
        Directory.CreateDirectory(AppEnv.BackupDir);
        // (an announced copy is whole and must not be written over)
        lock (_lock)
        {
            Leave();
            _files.Settle();
        }
        var tmp = _files.NewData;
        var announced = false;
        try
        {
            using (var fs = new FileStream(tmp, FileMode.Create, FileAccess.Write, FileShare.None, 64 << 10))
            {
                content(fs);
                fs.Flush(flushToDisk: true);
            }
            lock (_lock)
            {
                if (epoch != _epoch) return false;
                _files.Announce(JsonSerializer.Serialize(note));
                announced = true;
                _files.PlaceData();
                _files.PlaceNote();
                return true;
            }
        }
        finally
        {
            // an error behind the announcement: the data is good, the next reading or writing finishes it
            if (!announced) TryDelete(tmp);
        }
    }

    /// <summary>Only the note (the caret moved, the file's stamp changed); nothing when there is no data.</summary>
    public void UpdateNote(OfficeNote note)
    {
        lock (_lock)
        {
            Leave();
            _files.WriteNote(JsonSerializer.Serialize(note));
        }
    }

    /// <summary>The note of an unsaved document, null when there is none (or no data with it).</summary>
    public OfficeNote? Read()
    {
        for (var attempt = 0;; attempt++)
        {
            try
            {
                lock (_lock)
                {
                    Leave();
                    _files.Settle();
                    return _files.Exists ? JsonSerializer.Deserialize<OfficeNote>(File.ReadAllText(NoteFile)) : null;
                }
            }
            catch (Exception ex) when (ex is (IOException or UnauthorizedAccessException) && attempt < 10)
            {
                Thread.Sleep(30); // a virus scanner looks at it, or it is being replaced: unsaved work must not go unnoticed for that
            }
            catch (Exception ex)
            {
                Log.Warn($"office backup: unreadable note {id}: {ex.Message}");
                return null;
            }
        }
    }

    /// <summary>
    /// The copy is not needed any more. The window never waits for a slow disk here: is a write putting its files in place right now, they
    /// go in the background as soon as it is done.
    /// </summary>
    public void Delete()
    {
        _leaves = true;
        Interlocked.Increment(ref _epoch);
        if (!_lock.TryEnter())
        {
            Task.Run(() =>
            {
                lock (_lock) Leave();
            });
            return;
        }
        try
        {
            Leave();
        }
        finally
        {
            _lock.Exit();
        }
    }

    private void Leave()
    {
        if (!_leaves) return;
        _leaves = false;
        foreach (var f in _files.Leaving) TryDelete(f);
    }

    /// <summary>After the session restored: working copies no open document refers to, private copies a crash left behind.</summary>
    public static void DeleteOrphans()
    {
        try
        {
            var open = DocumentManager.I.Documents.OfType<OfficeDocument>().Select(d => d.Id.ToString("N")).ToHashSet(StringComparer.OrdinalIgnoreCase);
            if (Directory.Exists(AppEnv.BackupDir))
                foreach (var f in Directory.EnumerateFiles(AppEnv.BackupDir, "*.office.*"))
                    if (!open.Contains(Path.GetFileName(f).Split('.')[0])) TryDelete(f);
            ClearClipboardFiles();
            ClearShowFiles();
            ClearFilmFiles();
            var used = DocumentManager.I.Documents.OfType<OfficeDocument>().Select(d => d.CopyFile).OfType<string>().ToHashSet(StringComparer.OrdinalIgnoreCase);
            if (Directory.Exists(CopyDir))
                foreach (var f in Directory.EnumerateFiles(CopyDir, "*.src"))
                    if (!used.Contains(f)) TryDelete(f);
        }
        catch (Exception ex)
        {
            Log.Warn($"office backup: orphan cleanup failed: {ex.Message}");
        }
    }

    internal static void TryDelete(string file)
    {
        try
        {
            if (File.Exists(file)) File.Delete(file);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            Log.Warn($"office backup: delete {Path.GetFileName(file)}: {ex.Message}");
        }
    }
}
