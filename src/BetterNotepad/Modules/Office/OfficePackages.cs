using System.IO;
using BetterNotepad.Office.Package;

namespace BetterNotepad.Modules.Office;

/// <summary>
/// The few things the app itself does with docx / xlsx / pptx packages. The only file of this folder that uses the Office assembly:
/// it is loaded with the first call from here.
/// </summary>
internal static class OfficePackages
{
    private const string WordPrefix = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
    private const string SheetPrefix = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
    private const string SlidesPrefix = "application/vnd.openxmlformats-officedocument.presentationml.";
    private const string SlidesMacroPrefix = "application/vnd.ms-powerpoint.";

    public static OfficePackage Open(OfficeSource source) => source.Bytes is { } b ? OfficePackage.Open(b) : OfficePackage.Open(source.CopyPath!);

    /// <summary>The format by the content, not the name; null for something that is no document of these kinds. Damaged → InvalidDataException.</summary>
    public static OfficeFileType? TypeOf(OfficeSource source)
    {
        // OpenDocument is a zip too, but no package of parts; its first file normally says so
        if (OfficeSniffer.OpenDocumentStart(source.Head(160)) is { } odf) return odf;
        try
        {
            using var p = Open(source);
            return TypeOf(p);
        }
        catch (InvalidDataException) when (OfficeSniffer.OpenDocumentPackage(source) is { } other)
        {
            return other;
        }
    }

    private static OfficeFileType? TypeOf(OfficePackage p)
    {
        var main = p.MainPart;
        bool In(string folder) => main.StartsWith(folder, StringComparison.OrdinalIgnoreCase);
        return p.ContentTypeOf(main) switch
        {
            WordPrefix + "document.main+xml" => OfficeFileType.Docx,
            WordPrefix + "template.main+xml" => OfficeFileType.Dotx,
            "application/vnd.ms-word.document.macroEnabled.main+xml" => OfficeFileType.Docm,
            "application/vnd.ms-word.template.macroEnabledTemplate.main+xml" => OfficeFileType.Dotm,
            SheetPrefix + "sheet.main+xml" => OfficeFileType.Xlsx,
            SheetPrefix + "template.main+xml" => OfficeFileType.Xltx,
            "application/vnd.ms-excel.sheet.macroEnabled.main+xml" => OfficeFileType.Xlsm,
            "application/vnd.ms-excel.template.macroEnabled.main+xml" => OfficeFileType.Xltm,
            SlidesPrefix + "presentation.main+xml" => OfficeFileType.Pptx,
            SlidesPrefix + "template.main+xml" => OfficeFileType.Potx,
            SlidesPrefix + "slideshow.main+xml" => OfficeFileType.Ppsx,
            SlidesMacroPrefix + "presentation.macroEnabled.main+xml" => OfficeFileType.Pptm,
            SlidesMacroPrefix + "template.macroEnabled.main+xml" => OfficeFileType.Potm,
            SlidesMacroPrefix + "slideshow.macroEnabled.main+xml" => OfficeFileType.Ppsm,
            "application/vnd.ms-excel.sheet.binary.macroEnabled.main" => OfficeFileType.Xlsb,
            // written by other programs with a sloppy content type: the part's place says enough
            _ when In("xl/") && main.EndsWith(".bin", StringComparison.OrdinalIgnoreCase) => OfficeFileType.Xlsb,
            _ => In("word/") ? OfficeFileType.Docx : In("xl/") ? OfficeFileType.Xlsx : In("ppt/") ? OfficeFileType.Pptx : null,
        };
    }

    private const string Signatures = "_xmlsignatures/";

    public static bool IsSigned(OfficeSource source)
    {
        using var p = Open(source);
        return p.PartNames.Any(static n => n.StartsWith(Signatures, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>
    /// Without what has no place in a file for others: what a converter keeps for its own format, and a digital signature, which is for
    /// the document as it was before.
    /// </summary>
    public static byte[] ForFile(byte[] package)
    {
        using var p = OfficePackage.Open(package);
        var parts = p.PartNames.Where(static n => n.StartsWith(BetterNotepad.Office.Formats.ForeignFormats.KeepFolder, StringComparison.OrdinalIgnoreCase) || n.StartsWith(Signatures, StringComparison.OrdinalIgnoreCase)).ToList();
        if (parts.Count == 0) return package;
        foreach (var rel in p.RelsOf("").Where(static r => r.Type.Contains("/digital-signature/", StringComparison.Ordinal)).ToList()) p.RemoveRel("", rel.Id);
        foreach (var n in parts) p.RemovePart(n);
        return p.ToBytes();
    }

    private static string MainContentType(OfficeFileType t) => t switch
    {
        OfficeFileType.Docx => WordPrefix + "document.main+xml", OfficeFileType.Dotx => WordPrefix + "template.main+xml",
        OfficeFileType.Docm => "application/vnd.ms-word.document.macroEnabled.main+xml", OfficeFileType.Dotm => "application/vnd.ms-word.template.macroEnabledTemplate.main+xml",
        OfficeFileType.Xlsx => SheetPrefix + "sheet.main+xml", OfficeFileType.Xltx => SheetPrefix + "template.main+xml",
        OfficeFileType.Xlsm => "application/vnd.ms-excel.sheet.macroEnabled.main+xml", OfficeFileType.Xltm => "application/vnd.ms-excel.template.macroEnabled.main+xml",
        OfficeFileType.Pptx => SlidesPrefix + "presentation.main+xml", OfficeFileType.Potx => SlidesPrefix + "template.main+xml", OfficeFileType.Ppsx => SlidesPrefix + "slideshow.main+xml",
        OfficeFileType.Pptm => SlidesMacroPrefix + "presentation.macroEnabled.main+xml", OfficeFileType.Potm => SlidesMacroPrefix + "template.macroEnabled.main+xml",
        OfficeFileType.Ppsm => SlidesMacroPrefix + "slideshow.macroEnabled.main+xml",
        _ => throw new NotSupportedException(),
    };

    /// <summary>
    /// The same document in another format of its family (docx ↔ dotx, docm → docx…): the content type of the main part, and
    /// without macros also the macro parts (Word refuses a .docx that has them, PowerPoint a .pptx).
    /// </summary>
    public static byte[] ChangeType(byte[] package, OfficeFileType to)
    {
        using var p = OfficePackage.Open(package);
        if (TypeOf(p) == to) return package;
        var main = p.MainPart;
        p.SetPart(main, p.ReadBytes(main), MainContentType(to));
        if (!to.HasMacros())
            foreach (var project in p.RelsOf(main).Where(r => !r.External && r.Kind == "vbaProject").ToList())
            {
                foreach (var data in p.RelsOf(project.Target).Where(r => !r.External).ToList()) p.RemovePart(data.Target);
                p.RemoveRel(main, project.Id);
                p.RemovePart(project.Target);
            }
        return p.ToBytes();
    }
}
