using BetterNotepad.Office.Package;
using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.Layout;

/// <summary>
/// Lays a document out into pages. One instance per open document: it keeps the shaped text of every paragraph, so the pass after
/// an edit measures only what changed. Passes run one at a time on any thread; the results are immutable and may be used on another.
/// </summary>
public sealed class LayoutEngine
{
    private readonly OfficePackage? _package;
    private readonly IDrawingFactory _drawings;
    private readonly IMathFactory _math;
    private readonly ShapeCache _shapes = new();
    private readonly Lock _lock = new();
    private HyphenRules? _hyphens;

    /// <param name="package">Where pictures come from; null = drawings show as boxes.</param>
    /// <param name="drawings">Null = a <see cref="DrawingFactory"/> with its defaults. Make the engine on the UI thread then: pictures report there when they are ready.</param>
    /// <param name="math">Null = a <see cref="MathFactory"/> with the document's settings for equations.</param>
    public LayoutEngine(OfficePackage? package, IDrawingFactory? drawings = null, IMathFactory? math = null)
    {
        _package = package;
        _drawings = drawings ?? (package is null ? PlainFactory.Instance : new DrawingFactory());
        _math = math ?? new MathFactory(SettingsOf(package));
    }

    private static MathSettings? SettingsOf(OfficePackage? package) =>
        package?.PartByKind(package.MainPart, "settings") is { } part && package.ReadXml(part)?.Child("m:mathPr") is { } m ? OmmlReader.ReadSettings(m) : null;

    /// <summary>
    /// Lays out a document. Give the result of the pass before as <paramref name="previous"/>: pages the edit did not touch are taken
    /// over from it. <paramref name="progress"/> gets unfinished layouts: the first as soon as the first page stands, then more in
    /// growing steps; it is called on the calling thread and must not take long.
    /// </summary>
    public DocumentLayout Layout(WordDocument document, DocumentLayout? previous = null, Action<DocumentLayout>? progress = null, CancellationToken cancel = default)
    {
        lock (_lock) return new Paginator(Context(document, cancel), previous, progress).Run();
    }

    /// <summary>The same on the thread pool; a cancelled pass throws <see cref="OperationCanceledException"/>.</summary>
    public Task<DocumentLayout> LayoutAsync(WordDocument document, DocumentLayout? previous = null, Action<DocumentLayout>? progress = null, CancellationToken cancel = default) =>
        Task.Run(() => Layout(document, previous, progress, cancel), cancel);

    /// <summary>Drops what is remembered about tables and drawings of all documents (no Word document is on screen any more).</summary>
    public static void Trim()
    {
        TableFiller.Trim();
        TablePlan.Trim();
        DrawingPlace.Trim();
    }

    /// <summary>Drops the shaped text (the tab is hidden). The next pass measures everything again.</summary>
    public void Release()
    {
        lock (_lock)
        {
            _shapes.Clear();
            _hyphens = null;
        }
    }

    private LayoutContext Context(WordDocument document, CancellationToken cancel) => new()
    {
        Hyphens = _hyphens = !document.Settings.AutoHyphenation ? null : _hyphens?.Fits(document.Settings) == true ? _hyphens : new HyphenRules(document.Settings).Load(document.Styles.DefaultRun.Lang),
        Document = document, Package = _package, Drawings = _drawings, Math = _math, Labels = new ListLabels(document), Notes = NoteNumbers.Count(document), Cache = _shapes, Story = document.Body, Cancel = cancel,
    };
}
