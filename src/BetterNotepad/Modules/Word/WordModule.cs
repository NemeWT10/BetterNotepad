using BetterNotepad.Documents;
using BetterNotepad.Modules.Office;

namespace BetterNotepad.Modules.Word;

/// <summary>Word tabs: .docx and its relatives, old .doc. The engine is made with the first one shown.</summary>
internal static class WordModule
{
    public static void Register()
    {
        DocumentManager.I.RegisterFactory(new Factory());
        OfficeEngines.Register(DocumentKind.Word, () => new WordEngine());
    }

    private sealed class Factory : IDocumentFactory
    {
        public DocumentKind Kind => DocumentKind.Word;

        public Document Create(string path, Guid? id = null) => new WordFile(path, id);

        public Document CreateUntitled(Guid? id = null) => new WordFile(null, id);
    }
}

/// <summary>A Word document in a tab.</summary>
public sealed class WordFile(string? path, Guid? id = null) : OfficeDocument(path, id)
{
    public override DocumentKind Kind => DocumentKind.Word;
}
