using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Writing;

namespace BetterNotepad.Sheet;

/// <summary>The lock of a workbook: with a locked structure sheets are not added, deleted, renamed, moved, copied, hidden or shown.</summary>
public sealed record WorkbookProtection
{
    public bool Structure { get; init; }
    public bool HasPassword => Key is not null;
    internal SheetKey? Key { get; init; }
    /// <summary>The start tag it was read from: what else it says (windows, revisions) stays.</summary>
    internal string? Tag { get; init; }

    /// <summary>The same with a password (null or empty = without one).</summary>
    public WorkbookProtection WithPassword(string? password) => this with { Key = string.IsNullOrEmpty(password) ? null : SheetKey.Of(password) };

    /// <summary>Whether this password ends the protection; null when the file keeps it in a way not known here.</summary>
    public bool? Opens(string password) => Key is null ? true : Key.Fits(password);

    internal static WorkbookProtection? Read(XElem? e, string xml) => e is null ? null : new WorkbookProtection
    {
        Structure = e.Bool("lockStructure") ?? false, Tag = xml[e.Start..e.ContentStart],
        Key = e["workbookHashValue"] is { Length: > 0 } hash ? new SheetKey(e["workbookAlgorithmName"] ?? "", hash, e["workbookSaltValue"], e.Int("workbookSpinCount") ?? 0) : e["workbookPassword"] is { Length: > 0 } old ? new SheetKey(null, old) : null,
    };

    /// <summary>The element for the file, empty when it would say nothing.</summary>
    internal string Write(string prefix)
    {
        var t = Tag is null ? new StartTag(prefix + "workbookProtection") : StartTag.Parse(Tag);
        var hashed = Key is { Algorithm: not null };
        t.Set("workbookPassword", Key is { Algorithm: null } old ? old.Hash : null).Set("workbookAlgorithmName", Key?.Algorithm).Set("workbookHashValue", hashed ? Key!.Hash : null).Set("workbookSaltValue", Key?.Salt)
            .Set("workbookSpinCount", hashed ? Key!.Spins : (int?)null).Flag("lockStructure", Structure);
        var text = t.Write(true);
        return text.Contains('=') ? text : "";
    }
}
