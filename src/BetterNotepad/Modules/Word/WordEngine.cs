using BetterNotepad.Core.Localization;
using BetterNotepad.Modules.Office;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.View;
using BetterNotepad.Word.Writing;

namespace BetterNotepad.Modules.Word;

/// <summary>Word documents: the document model and its editor behind the seam, the page view with the ribbon in front.</summary>
internal sealed class WordEngine : IOfficeEngine
{
    private readonly Lazy<WindowsSpelling?> _spelling = new(WindowsSpelling.Create);

    public void Prepare(double dpi)
    {
        LibraryTexts.Add(WordViewTexts.All);
        RibbonedContent.PrepareRibbon(static () => WordRibbon.Definition);
    }

    public byte[] CreateBlank(OfficeNewOptions options) => BlankWordFile.Create(options);

    public IOfficeSession Open(OfficeSource source, CancellationToken cancel)
    {
        var package = OfficePackages.Open(source);
        try
        {
            var document = WordReader.Read(package);
            cancel.ThrowIfCancellationRequested();
            return new WordSession(new DocumentEditor(document, package) { Labels = Words(document.Styles.DefaultRun.Lang) });
        }
        catch
        {
            package.Dispose();
            throw;
        }
    }

    /// <summary>What fields write goes into the document, so it follows the document's language and not the app's.</summary>
    private static WordLabels Words(string? language)
    {
        var polish = language?.StartsWith("pl", StringComparison.OrdinalIgnoreCase) ?? Loc.I.IsPolish;
        string T(string key) => polish ? Loc.AllEntries[key].Pl : Loc.AllEntries[key].En;
        return new WordLabels { Above = T("office.word.above"), Below = T("office.word.below"), NoContents = T("office.word.noContents") };
    }

    public IOfficeContent CreateContent(IOfficeSession session, OfficeViewOptions options, IOfficeHost host) => new WordContent((WordSession)session, options, host, _spelling);

    public void ReleaseShared()
    {
        LayoutEngine.Trim();
        MathFactory.Trim();
    }
}

/// <summary>An open Word document. Its content never changes in place, so a snapshot is a reference to the version of that moment.</summary>
internal sealed class WordSession : IOfficeSession
{
    private DocumentEditor? _editor;

    public WordSession(DocumentEditor editor)
    {
        _editor = editor;
        editor.Changed += OnChanged;
    }

    public DocumentEditor Editor => _editor ?? throw new ObjectDisposedException(nameof(WordSession));

    public bool IsModified => _editor is { IsModified: true };

    public bool HasHistory => _editor is { } e && (e.CanUndo || e.CanRedo);

    public event Action? Changed;

    private void OnChanged(DocumentChange change) => Changed?.Invoke();

    public IOfficeSnapshot Capture() => new Snapshot(Editor.Document, Editor.Package);

    public void MarkSaved(IOfficeSnapshot snapshot)
    {
        _editor?.MarkSaved(((Snapshot)snapshot).Document);
        Changed?.Invoke();
    }

    public void Dispose()
    {
        if (_editor is not { } e) return;
        _editor = null;
        e.Changed -= OnChanged;
        e.Package.Dispose();
    }

    private sealed class Snapshot(WordDocument document, OfficePackage package) : IOfficeSnapshot
    {
        public WordDocument Document { get; } = document;

        public void Write(System.IO.Stream to) => WordWriter.SaveTo(to, Document, package);
    }
}
