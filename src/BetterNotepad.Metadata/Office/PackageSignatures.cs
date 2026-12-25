using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace BetterNotepad.Metadata;

/// <summary>
/// Digital signatures inside of document packages (Office and OpenDocument). One that no longer fits its document only alarms whoever
/// opens the file, so it goes together with the first change.
/// </summary>
internal static class PackageSignatures
{
    private const string OfficeFolder = "_xmlsignatures/";

    /// <summary>The parts of OpenDocument: of the document, of its macros, of the package.</summary>
    public static readonly string[] OpenDocument = ["META-INF/documentsignatures.xml", "META-INF/macrosignatures.xml", "META-INF/packagesignatures.xml"];

    public static bool IsPart(string name) => name.StartsWith(OfficeFolder, StringComparison.OrdinalIgnoreCase) || OpenDocument.Contains(name, StringComparer.Ordinal);

    public static bool Is(ZipArchive z) => z.Entries.Any(static e => IsPart(e.FullName));

    /// <summary>False when there was none.</summary>
    public static bool Remove(ZipArchive z)
    {
        var parts = z.Entries.Where(static e => IsPart(e.FullName)).ToList();
        if (parts.Count == 0) return false;
        foreach (var p in parts) p.Delete();
        // what pointed at them: the relationship of the package and the types of the parts
        Without(z, "_rels/.rels", static e => ((string?)e.Attribute("Type"))?.Contains("/digital-signature/", StringComparison.Ordinal) == true);
        Without(z, "[Content_Types].xml", static e => (string?)e.Attribute("PartName") is { } part && IsPart(part.TrimStart('/')));
        return true;
    }

    private static void Without(ZipArchive z, string part, Func<XElement, bool> gone)
    {
        if (z.GetEntry(part) is not { } entry) return;
        XDocument doc;
        using (var s = entry.Open()) doc = XDocument.Load(s, LoadOptions.PreserveWhitespace);
        var found = doc.Root?.Elements().Where(gone).ToList() ?? [];
        if (found.Count == 0) return;
        foreach (var e in found) e.Remove();
        using var to = entry.Open();
        to.SetLength(0);
        using var w = System.Xml.XmlWriter.Create(to, new System.Xml.XmlWriterSettings { Encoding = new UTF8Encoding(false) });
        doc.Save(w);
    }
}
