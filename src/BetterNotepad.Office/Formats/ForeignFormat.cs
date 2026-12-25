namespace BetterNotepad.Office.Formats;

/// <summary>
/// File formats that are not Office Open XML. A tab works on the docx / xlsx / pptx made from such a file; the numbers travel between
/// two processes and never change.
/// </summary>
public enum ForeignFormat : byte
{
    // Office 97–2003, documents and templates alike
    Word = 0,
    Excel = 1,
    PowerPoint = 2,

    /// <summary>Excel's binary workbook: a zip package with BIFF12 parts. Read only.</summary>
    Xlsb = 10,
    Rtf = 11,

    // OpenDocument: document, template, one flat XML file
    Odt = 20, Ott = 21, Fodt = 22,
    Ods = 30, Ots = 31, Fods = 32,
    Odp = 40, Otp = 41, Fodp = 42,
}

/// <summary>What the formats have in common.</summary>
public static class ForeignFormats
{
    /// <summary>
    /// A place in the package for what a converter wants back when the file is written again (settings of another program, its thumbnail…):
    /// parts below it are kept by every edit and in the working copy, and dropped when the document is saved as docx / xlsx / pptx.
    /// </summary>
    public const string KeepFolder = "foreign/";

    /// <summary>Office Open XML family of the package: "docx", "xlsx" or "pptx".</summary>
    public static string Package(this ForeignFormat f) => f switch
    {
        ForeignFormat.Word or ForeignFormat.Rtf or ForeignFormat.Odt or ForeignFormat.Ott or ForeignFormat.Fodt => "docx",
        ForeignFormat.Excel or ForeignFormat.Xlsb or ForeignFormat.Ods or ForeignFormat.Ots or ForeignFormat.Fods => "xlsx",
        _ => "pptx",
    };

    public static bool IsOpenDocument(this ForeignFormat f) => f >= ForeignFormat.Odt;

    /// <summary>The program can write it, not only read it.</summary>
    public static bool CanWrite(this ForeignFormat f) => f == ForeignFormat.Rtf || f.IsOpenDocument();

    /// <summary>It can be protected with a password: the package formats of OpenDocument (flat XML and RTF have no such thing).</summary>
    public static bool CanProtect(this ForeignFormat f) => f.IsOpenDocument() && f is not (ForeignFormat.Fodt or ForeignFormat.Fods or ForeignFormat.Fodp);
}
