using System.IO;
using BetterNotepad.Office.Package;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>Title and author of an Office file, for the PDF made from it.</summary>
public static class DocumentProperties
{
    public static (string? Title, string? Author) Read(OfficePackage package)
    {
        try
        {
            if (package.PartByKind("", "core-properties") is not { } part || package.ReadXml(part) is not { } root) return default;
            return (Of("dc:title"), Of("dc:creator"));

            string? Of(string name) => root.Children.FirstOrDefault(c => c.Name == name || c.Local == name[3..])?.Text.Trim() is { Length: > 0 } s ? s : null;
        }
        catch (Exception ex) when (ex is IOException or InvalidDataException)
        {
            return default; // damaged properties do not matter for the pages
        }
    }
}
