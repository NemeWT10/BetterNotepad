using BetterNotepad.Documents;
using BetterNotepad.Modules.Office;

namespace BetterNotepad.Modules.Sheet;

/// <summary>Excel tabs: .xlsx and its relatives, old .xls. The engine is made with the first one shown.</summary>
internal static class SheetModule
{
    public static void Register()
    {
        DocumentManager.I.RegisterFactory(new Factory());
        OfficeEngines.Register(DocumentKind.Sheet, () => new SheetEngine());
    }

    private sealed class Factory : IDocumentFactory
    {
        public DocumentKind Kind => DocumentKind.Sheet;

        public Document Create(string path, Guid? id = null) => new SheetFile(path, id);

        public Document CreateUntitled(Guid? id = null) => new SheetFile(null, id);
    }
}

/// <summary>An Excel workbook in a tab.</summary>
public sealed class SheetFile(string? path, Guid? id = null) : OfficeDocument(path, id)
{
    public override DocumentKind Kind => DocumentKind.Sheet;
}
