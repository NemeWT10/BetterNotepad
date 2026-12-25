using System.IO;
using BetterNotepad.Core;

namespace BetterNotepad.Modules.Office;

/// <summary>
/// A working copy and the note about it: two files that only make sense together. They are replaced so that whenever the program is torn
/// away, either the pair from before or the new pair is found, never one without the other:
/// 1. the data is written beside the old one, complete and on the disk; 2. the new note is put beside the old one and says by being there
/// that step 1 is done; 3. the data takes its place; 4. the note takes its place. After a stop behind 2 or 3 <see cref="Settle"/> does the
/// rest. The caller keeps threads apart. No UI (linked into the unit tests).
/// </summary>
internal sealed class BackupPair(string data, string note)
{
    public string Data => data;

    public string Note => note;

    /// <summary>Where the new data is written; without the new note it is worth nothing.</summary>
    public string NewData => data + ".new";

    private string NewNote => note + ".new";

    /// <summary>Both are there.</summary>
    public bool Exists => File.Exists(data) && File.Exists(note);

    /// <summary>Finishes a replacement that was interrupted. Before every reading, and before new data is begun.</summary>
    public void Settle()
    {
        if (!File.Exists(NewNote)) return;
        PlaceData();
        PlaceNote();
    }

    /// <summary>The new data is complete: from here on it is the one that counts.</summary>
    public void Announce(string text) => FileUtil.WriteAllTextAtomic(NewNote, text);

    public void PlaceData()
    {
        if (File.Exists(NewData)) File.Move(NewData, data, overwrite: true);
    }

    public void PlaceNote() => File.Move(NewNote, note, overwrite: true);

    /// <summary>Another note about the same data.</summary>
    public void WriteNote(string text)
    {
        Settle();
        if (File.Exists(data)) FileUtil.WriteAllTextAtomic(note, text);
    }

    /// <summary>Files in the order in which they are deleted: after a stop in between there is a pair that belongs together, or none.</summary>
    public IEnumerable<string> Leaving => [note, NewNote, NewData, data];
}
