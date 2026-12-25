using BetterNotepad.Office.Formats;
using BetterNotepad.OpenDocument.Common;

namespace BetterNotepad.OpenDocument;

/// <summary>What an OpenDocument file holds.</summary>
public enum OdfKind : byte
{
    Text,
    Spreadsheet,
    Presentation,
}

/// <summary>
/// The nine OpenDocument formats: texts, spreadsheets and presentations, each as a package, a template and one flat XML file. What they share
/// is in Common; the three kinds have a folder each.
/// </summary>
public sealed class OpenDocumentConverter : IForeignConverter
{
    /// <summary>All formats this class is registered for.</summary>
    public static readonly ForeignFormat[] Formats =
    [
        ForeignFormat.Odt, ForeignFormat.Ott, ForeignFormat.Fodt, ForeignFormat.Ods, ForeignFormat.Ots, ForeignFormat.Fods, ForeignFormat.Odp, ForeignFormat.Otp, ForeignFormat.Fodp,
    ];

    public static OdfKind KindOf(ForeignFormat format) => format switch
    {
        ForeignFormat.Odt or ForeignFormat.Ott or ForeignFormat.Fodt => OdfKind.Text,
        ForeignFormat.Ods or ForeignFormat.Ots or ForeignFormat.Fods => OdfKind.Spreadsheet,
        ForeignFormat.Odp or ForeignFormat.Otp or ForeignFormat.Fodp => OdfKind.Presentation,
        _ => throw new ForeignException(ForeignProblem.Unsupported, "Not an OpenDocument format."),
    };

    public static bool IsTemplate(ForeignFormat format) => format is ForeignFormat.Ott or ForeignFormat.Ots or ForeignFormat.Otp;

    public static bool IsFlat(ForeignFormat format) => format is ForeignFormat.Fodt or ForeignFormat.Fods or ForeignFormat.Fodp;

    public ForeignResult Read(ForeignFormat format, byte[] file, ForeignOptions options)
    {
        var losses = new OdfLosses();
        var package = OdfPackage.Open(file, options.Password);
        // the name of a file may lie (a flat file named .odt, a template saved as a document), its kind may not
        if (package.Kind != KindOf(format)) throw new ForeignException(ForeignProblem.Unsupported, "The file holds another kind of document than its name says.");
        if (package.IsSigned) losses.Add(LossKind.Signatures);
        var bytes = package.Kind switch
        {
            OdfKind.Text => Text.OdtReader.Read(package, options, losses),
            OdfKind.Spreadsheet => Sheets.OdsReader.Read(package, options, losses),
            OdfKind.Presentation => Slides.DeckReader.Read(package, options, losses),
            _ => throw new ForeignException(ForeignProblem.Unsupported, "This kind of OpenDocument file is not read yet."),
        };
        return new ForeignResult(bytes, losses.ToList());
    }

    public ForeignResult Write(ForeignFormat format, byte[] package, ForeignOptions options)
    {
        var losses = new OdfLosses();
        var to = new OdfPackageWriter(KindOf(format), IsTemplate(format));
        switch (to.Kind)
        {
            case OdfKind.Text: Text.OdtWriter.Write(package, to, options, losses); break;
            case OdfKind.Spreadsheet: Sheets.OdsWriter.Write(package, to, options, losses); break;
            case OdfKind.Presentation: Slides.DeckWriter.Write(package, to, options, losses); break;
            default: throw new ForeignException(ForeignProblem.Unsupported, "This kind of OpenDocument file is not written yet.");
        }
        if (IsFlat(format) && options.Password is not null) losses.Add(LossKind.Password);
        return new ForeignResult(IsFlat(format) ? to.ToFlat() : to.ToBytes(options.Password), losses.ToList());
    }
}

/// <summary>Collects what a conversion leaves out.</summary>
public sealed class OdfLosses
{
    private readonly SortedDictionary<LossKind, int> _found = [];

    public void Add(LossKind kind, int count = 1)
    {
        if (count > 0) _found[kind] = _found.GetValueOrDefault(kind) + count;
    }

    public bool Has(LossKind kind) => _found.ContainsKey(kind);

    public List<ForeignLoss> ToList() => [.. _found.Select(f => new ForeignLoss(f.Key, f.Value))];
}
