using System.IO;
using BetterNotepad.Documents;

namespace BetterNotepad.Modules.Office;

/// <summary>The file formats of Word, Excel and PowerPoint tabs.</summary>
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
        _ => null,
    };

    public static string Extension(this OfficeFileType t) => "." + t.ToString().ToLowerInvariant();

    /// <summary>The kind of tab a format belongs to; for one that is only written, the tab that offers it.</summary>
    public static DocumentKind Kind(this OfficeFileType t) => t switch
    {
        <= OfficeFileType.Doc => DocumentKind.Word,
        <= OfficeFileType.Csv => DocumentKind.Sheet,
        _ => DocumentKind.Slides,
    };

    /// <summary>The program the files of a kind come from, by its name.</summary>
    public static string Program(DocumentKind kind) => kind switch { DocumentKind.Word => "Word", DocumentKind.Sheet => "Excel", _ => "PowerPoint" };

    /// <summary>The binary formats of Office 97–2003: opened through a conversion, never written.</summary>
    public static bool IsOld(this OfficeFileType t) => t is OfficeFileType.Doc or OfficeFileType.Xls or OfficeFileType.Ppt or OfficeFileType.Pps;

    public static bool HasMacros(this OfficeFileType t) => t is OfficeFileType.Docm or OfficeFileType.Dotm or OfficeFileType.Xlsm or OfficeFileType.Xltm or OfficeFileType.Pptm or OfficeFileType.Potm or OfficeFileType.Ppsm;

    /// <summary>Written only: the document itself is as (un)saved after it as before.</summary>
    public static bool IsExport(this OfficeFileType t) => t is OfficeFileType.Csv or OfficeFileType.Pdf or OfficeFileType.Png;

    /// <summary>A presentation to start new ones from: opening it gives a new presentation, as in PowerPoint.</summary>
    public static bool IsSlidesTemplate(this OfficeFileType t) => t is OfficeFileType.Potx or OfficeFileType.Potm;

    /// <summary>A presentation meant to be shown at once.</summary>
    public static bool IsShow(this OfficeFileType t) => t is OfficeFileType.Ppsx or OfficeFileType.Ppsm or OfficeFileType.Pps;

    /// <summary>The plain format of a kind: .docx, .xlsx, .pptx.</summary>
    public static OfficeFileType Plain(DocumentKind kind) => kind switch { DocumentKind.Word => OfficeFileType.Docx, DocumentKind.Sheet => OfficeFileType.Xlsx, _ => OfficeFileType.Pptx };

    /// <summary>The format the content is written in: its own, for an old binary file the plain one.</summary>
    public static OfficeFileType Written(this OfficeFileType t) => t.IsOld() ? Plain(t.Kind()) : t;

    /// <summary>What a template turns into when a document is made from it.</summary>
    public static OfficeFileType FromTemplate(this OfficeFileType t) => t switch { OfficeFileType.Potx => OfficeFileType.Pptx, OfficeFileType.Potm => OfficeFileType.Pptm, _ => t };

    /// <summary>
    /// "Save as" for a document of this format, the first entry preselected: its own format (templates and files with macros
    /// keep their type), the plain one, a template, for Excel the current sheet as CSV, for PowerPoint a show, PDF and pictures.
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
                Offer(OfficeFileType.Dotx);
                break;
            case DocumentKind.Sheet:
                if (t.HasMacros()) Offer(OfficeFileType.Xlsm, OfficeFileType.Xltm);
                Offer(OfficeFileType.Xltx, OfficeFileType.Csv);
                break;
            default:
                if (t.HasMacros()) Offer(OfficeFileType.Pptm, OfficeFileType.Potm, OfficeFileType.Ppsm);
                Offer(OfficeFileType.Potx, OfficeFileType.Ppsx, OfficeFileType.Pdf, OfficeFileType.Png);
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
}
