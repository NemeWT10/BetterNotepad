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

    /// <summary>The format by the content, not the name; null for something that is no Word, Excel or PowerPoint document. Damaged → InvalidDataException.</summary>
    public static OfficeFileType? TypeOf(OfficeSource source)
    {
        using var p = Open(source);
        return TypeOf(p);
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
            // written by other programs with a sloppy content type: the part's place says enough
            _ => In("word/") ? OfficeFileType.Docx : In("xl/") && !main.EndsWith(".bin", StringComparison.OrdinalIgnoreCase) ? OfficeFileType.Xlsx : In("ppt/") ? OfficeFileType.Pptx : null,
        };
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
