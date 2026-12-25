using System.IO;
using BetterNotepad.Documents;

namespace BetterNotepad.Modules.Office;

/// <summary>The file formats of Word, Excel and PowerPoint tabs. Working copies keep the numbers: new ones go to the end.</summary>
public enum OfficeFileType
{
    Docx, Docm, Dotx, Dotm,
    /// <summary>Word 97–2003, read only: saving makes a .docx.</summary>
    Doc,
    Xlsx, Xlsm, Xltx, Xltm,
    /// <summary>Excel 97–2003, read only: saving makes an .xlsx.</summary>
    Xls,
    /// <summary>One sheet as text, written only ("Save as").</summary>
    Csv,
    Pptx, Pptm, Potx, Potm,
    /// <summary>A presentation that PowerPoint starts as a show when it is opened from Explorer.</summary>
    Ppsx, Ppsm,
    /// <summary>PowerPoint 97–2003, read only: saving makes a .pptx.</summary>
    Ppt, Pps,
    /// <summary>All slides as a PDF, written only ("Save as").</summary>
    Pdf,
    /// <summary>One slide or all of them as pictures, written only ("Save as").</summary>
    Png,
    /// <summary>Templates of Office 97–2003, read only: a new document is made from them.</summary>
    Dot, Xlt, Pot,
    /// <summary>Excel's binary workbook, read only: saving makes an .xlsx.</summary>
    Xlsb,
    Rtf,
    /// <summary>OpenDocument (LibreOffice): documents, templates and the same as one XML file.</summary>
    Odt, Ott, Fodt,
    Ods, Ots, Fods,
    Odp, Otp, Fodp,
}

/// <summary>What the formats have to do with each other: extensions, templates, macros, what "Save as" offers. No Office types, no UI (linked into the unit tests).</summary>
public static class OfficeFileTypes
{
    /// <summary>The format a file name stands for, null when it is none of ours (CSV is a text tab, PDF and PNG have tabs of their own).</summary>
    public static OfficeFileType? FromName(string? name) => Path.GetExtension(name ?? "").ToLowerInvariant() switch
    {
        ".docx" => OfficeFileType.Docx, ".docm" => OfficeFileType.Docm, ".dotx" => OfficeFileType.Dotx, ".dotm" => OfficeFileType.Dotm, ".doc" => OfficeFileType.Doc,
        ".xlsx" => OfficeFileType.Xlsx, ".xlsm" => OfficeFileType.Xlsm, ".xltx" => OfficeFileType.Xltx, ".xltm" => OfficeFileType.Xltm, ".xls" => OfficeFileType.Xls,
        ".pptx" => OfficeFileType.Pptx, ".pptm" => OfficeFileType.Pptm, ".potx" => OfficeFileType.Potx, ".potm" => OfficeFileType.Potm, ".ppsx" => OfficeFileType.Ppsx, ".ppsm" => OfficeFileType.Ppsm,
        ".ppt" => OfficeFileType.Ppt, ".pps" => OfficeFileType.Pps,
        ".dot" => OfficeFileType.Dot, ".xlt" => OfficeFileType.Xlt, ".pot" => OfficeFileType.Pot, ".xlsb" => OfficeFileType.Xlsb, ".rtf" => OfficeFileType.Rtf,
        ".odt" => OfficeFileType.Odt, ".ott" => OfficeFileType.Ott, ".fodt" => OfficeFileType.Fodt,
        ".ods" => OfficeFileType.Ods, ".ots" => OfficeFileType.Ots, ".fods" => OfficeFileType.Fods,
        ".odp" => OfficeFileType.Odp, ".otp" => OfficeFileType.Otp, ".fodp" => OfficeFileType.Fodp,
        _ => null,
    };

    public static string Extension(this OfficeFileType t) => "." + t.ToString().ToLowerInvariant();

    /// <summary>The kind of tab a format belongs to; for one that is only written, the tab that offers it.</summary>
    public static DocumentKind Kind(this OfficeFileType t) => t switch
    {
        <= OfficeFileType.Doc or OfficeFileType.Dot or OfficeFileType.Rtf or OfficeFileType.Odt or OfficeFileType.Ott or OfficeFileType.Fodt => DocumentKind.Word,
        <= OfficeFileType.Csv or OfficeFileType.Xlt or OfficeFileType.Xlsb or OfficeFileType.Ods or OfficeFileType.Ots or OfficeFileType.Fods => DocumentKind.Sheet,
        _ => DocumentKind.Slides,
    };

    /// <summary>The program the files of a kind come from, by its name.</summary>
    public static string Program(DocumentKind kind) => kind switch { DocumentKind.Word => "Word", DocumentKind.Sheet => "Excel", _ => "PowerPoint" };

    /// <summary>Opened through a conversion and never written: the binary formats. Saving makes a file of the plain format.</summary>
    public static bool IsReadOnly(this OfficeFileType t) => t is OfficeFileType.Doc or OfficeFileType.Xls or OfficeFileType.Ppt or OfficeFileType.Pps or OfficeFileType.Dot or OfficeFileType.Xlt or OfficeFileType.Pot or OfficeFileType.Xlsb;

    public static bool IsOpenDocument(this OfficeFileType t) => t is OfficeFileType.Odt or OfficeFileType.Ott or OfficeFileType.Fodt or OfficeFileType.Ods or OfficeFileType.Ots or OfficeFileType.Fods
        or OfficeFileType.Odp or OfficeFileType.Otp or OfficeFileType.Fodp;

    /// <summary>
    /// Written by a converter from the docx / xlsx / pptx the tab works on: OpenDocument and RTF. Such a format may not have a place for
    /// everything; the user is told before it is written.
    /// </summary>
    public static bool IsForeign(this OfficeFileType t) => t == OfficeFileType.Rtf || t.IsOpenDocument();

    /// <summary>The file is text (RTF, flat XML): it can also be opened as such.</summary>
    public static bool IsText(this OfficeFileType t) => t is OfficeFileType.Rtf or OfficeFileType.Fodt or OfficeFileType.Fods or OfficeFileType.Fodp;

    /// <summary>It can be protected with a password. Text has no place for one.</summary>
    public static bool CanProtect(this OfficeFileType t) => !t.IsText() && !t.IsExport();

    public static bool HasMacros(this OfficeFileType t) => t is OfficeFileType.Docm or OfficeFileType.Dotm or OfficeFileType.Xlsm or OfficeFileType.Xltm or OfficeFileType.Pptm or OfficeFileType.Potm or OfficeFileType.Ppsm;

    /// <summary>Written only: the document itself is as (un)saved after it as before.</summary>
    public static bool IsExport(this OfficeFileType t) => t is OfficeFileType.Csv or OfficeFileType.Pdf or OfficeFileType.Png;

    /// <summary>A file to start new ones from: opening it gives a new document, as in Office and LibreOffice.</summary>
    public static bool IsTemplate(this OfficeFileType t) => t.FromTemplate() != t;

    /// <summary>A presentation meant to be shown at once.</summary>
    public static bool IsShow(this OfficeFileType t) => t is OfficeFileType.Ppsx or OfficeFileType.Ppsm or OfficeFileType.Pps;

    /// <summary>The plain format of a kind: .docx, .xlsx, .pptx.</summary>
    public static OfficeFileType Plain(DocumentKind kind) => kind switch { DocumentKind.Word => OfficeFileType.Docx, DocumentKind.Sheet => OfficeFileType.Xlsx, _ => OfficeFileType.Pptx };

    /// <summary>The format the content is written in: its own, for a binary file the plain one (of a template the template).</summary>
    public static OfficeFileType Written(this OfficeFileType t) => t switch
    {
        OfficeFileType.Dot => OfficeFileType.Dotx, OfficeFileType.Xlt => OfficeFileType.Xltx, OfficeFileType.Pot => OfficeFileType.Potx,
        _ => t.IsReadOnly() ? Plain(t.Kind()) : t,
    };

    /// <summary>What a template turns into when a document is made from it.</summary>
    public static OfficeFileType FromTemplate(this OfficeFileType t) => t switch
    {
        OfficeFileType.Dotx or OfficeFileType.Dot => OfficeFileType.Docx, OfficeFileType.Dotm => OfficeFileType.Docm, OfficeFileType.Ott => OfficeFileType.Odt,
        OfficeFileType.Xltx or OfficeFileType.Xlt => OfficeFileType.Xlsx, OfficeFileType.Xltm => OfficeFileType.Xlsm, OfficeFileType.Ots => OfficeFileType.Ods,
        OfficeFileType.Potx or OfficeFileType.Pot => OfficeFileType.Pptx, OfficeFileType.Potm => OfficeFileType.Pptm, OfficeFileType.Otp => OfficeFileType.Odp,
        _ => t,
    };

    /// <summary>
    /// "Save as" for a document of this format, the first entry preselected: its own format (templates and files with macros
    /// keep their type), the plain one, a template, OpenDocument, for Word RTF, for Excel the current sheet as CSV, for PowerPoint a show, PDF and pictures.
    /// </summary>
    public static IReadOnlyList<OfficeFileType> SaveChoices(this OfficeFileType t)
    {
        var kind = t.Kind();
        var list = new List<OfficeFileType> { t.Written() };
        void Offer(params ReadOnlySpan<OfficeFileType> some)
        {
            foreach (var o in some)
                if (!list.Contains(o)) list.Add(o);
        }
        Offer(Plain(kind));
        switch (kind)
        {
            case DocumentKind.Word:
                if (t.HasMacros()) Offer(OfficeFileType.Docm, OfficeFileType.Dotm);
                Offer(OfficeFileType.Dotx, OfficeFileType.Odt, OfficeFileType.Ott, OfficeFileType.Rtf);
                break;
            case DocumentKind.Sheet:
                if (t.HasMacros()) Offer(OfficeFileType.Xlsm, OfficeFileType.Xltm);
                Offer(OfficeFileType.Xltx, OfficeFileType.Ods, OfficeFileType.Ots, OfficeFileType.Csv);
                break;
            default:
                if (t.HasMacros()) Offer(OfficeFileType.Pptm, OfficeFileType.Potm, OfficeFileType.Ppsm);
                Offer(OfficeFileType.Potx, OfficeFileType.Ppsx, OfficeFileType.Odp, OfficeFileType.Otp, OfficeFileType.Pdf, OfficeFileType.Png);
                break;
        }
        return list;
    }

    /// <summary>
    /// The format and final path of a "Save as" answer: the typed extension when it is one of the choices, else the picked
    /// filter (1-based) with its extension added ("report.v2" → "report.v2.docx"; "report.doc" → "report.docx").
    /// </summary>
    public static (OfficeFileType Type, string Path) Resolve(string path, int filterIndex, IReadOnlyList<OfficeFileType> choices)
    {
        var ext = System.IO.Path.GetExtension(path);
        foreach (var c in choices)
            if (string.Equals(ext, c.Extension(), StringComparison.OrdinalIgnoreCase)) return (c, path);
        var type = choices[filterIndex >= 1 && filterIndex <= choices.Count ? filterIndex - 1 : 0];
        return (type, FromName(path) is not null ? System.IO.Path.ChangeExtension(path, type.Extension()) : path + type.Extension());
    }

    /// <summary>
    /// The little file Word, Excel or PowerPoint puts next to a document while it is open ("~$oposal.docx" for "proposal.docx"): the
    /// names it may have. One of them existing says which program holds the file.
    /// </summary>
    public static IEnumerable<string> OwnerFiles(string path)
    {
        var dir = System.IO.Path.GetDirectoryName(path) ?? "";
        var name = System.IO.Path.GetFileName(path);
        var stem = System.IO.Path.GetFileNameWithoutExtension(path).Length;
        yield return System.IO.Path.Combine(dir, "~$" + name);
        if (stem >= 8) yield return System.IO.Path.Combine(dir, "~$" + name[2..]);
        else if (stem == 7) yield return System.IO.Path.Combine(dir, "~$" + name[1..]);
    }

    /// <summary>The file LibreOffice puts next to a document while it is open (".~lock.report.odt#").</summary>
    public static string LibreOfficeLock(string path) => System.IO.Path.Combine(System.IO.Path.GetDirectoryName(path) ?? "", ".~lock." + System.IO.Path.GetFileName(path) + "#");
}
