using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>The key of a protected sheet or workbook: a hash both formats can hold in some cases.</summary>
internal static class OdsPassword
{
    public const string Sha1 = "http://www.w3.org/2000/09/xmldsig#sha1", Excel = "http://docs.oasis-open.org/office/ns/table/legacy-hash-excel";

    /// <summary>The key as attributes of sheetProtection or workbookProtection; "" for one Excel cannot check: then the sheet is protected without a password.</summary>
    public static string Attributes(XElem holder, string kind)
    {
        if (holder["table:protection-key"] is not { Length: > 0 } key) return "";
        // several ways of hashing after each other cannot be told apart by Excel
        if (holder["table:protection-key-digest-algorithm-2"] is { Length: > 0 } || holder["loext:protection-key-digest-algorithm-2"] is { Length: > 0 }) return "";
        var how = holder["table:protection-key-digest-algorithm"] ?? Sha1;
        try
        {
            var hash = Convert.FromBase64String(key);
            if (how == Excel && hash.Length == 2) return $" {(kind == "workbook" ? "workbookPassword" : "password")}=\"{hash[0]:X2}{hash[1]:X2}\"";
            if (how == Sha1 && hash.Length == 20) return kind == "workbook" ? $" workbookAlgorithmName=\"SHA-1\" workbookHashValue=\"{key}\" workbookSpinCount=\"0\"" : $" algorithmName=\"SHA-1\" hashValue=\"{key}\" spinCount=\"0\"";
        }
        catch (FormatException) { }
        return "";
    }

    /// <summary>
    /// The way back: the key as attributes of a table or spreadsheet. Only one that came from an OpenDocument file is written: Excel opens no .ods with
    /// such a key at all, so that of a workbook would shut the file for the program it came from. The protection stays, its password goes, and that is said.
    /// </summary>
    public static string Key(string? old, string? algorithm, string? hash, string? salt, string? spins, OdfLosses losses)
    {
        if (string.IsNullOrEmpty(old) && string.IsNullOrEmpty(hash)) return "";
        if (algorithm == "SHA-1" && string.IsNullOrEmpty(salt) && spins is null or "0" && hash is { Length: > 0 }) return $" table:protection-key=\"{XmlText.Attr(hash)}\" table:protection-key-digest-algorithm=\"{Sha1}\"";
        losses.Add(LossKind.ProtectionPassword);
        return "";
    }
}
