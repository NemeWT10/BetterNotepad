using System.IO;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;

namespace BetterNotepad.Word.Wpf.Printing;

/// <summary>
/// The print panel's model of a Word document. Paper, orientation and margins are tried on a copy of the document, laid out in the
/// background; they go into the document, as one step to undo, when the user prints, saves a PDF or leaves (<see cref="Keep"/>).
/// </summary>
public sealed class WordPrintModel : PrintModel
{
    private const double TwipsPerCm = 1440 / 2.54;

    /// <summary>Upright, in twips.</summary>
    private static readonly (string Name, int Width, int Height)[] Papers = [("A4", 11906, 16838), ("A5", 8391, 11906), ("A3", 16838, 23811), ("Letter", 12240, 15840), ("Legal", 12240, 20160)];

    /// <summary>Word's own sets: side and top / bottom in twips.</summary>
    private static readonly (string Key, int Side, int End)[] MarginSets = [("margins.normal", 1417, 1417), ("margins.narrow", 720, 720), ("margins.wide", 2880, 1440)];

    private readonly DocumentEditor _editor;
    private readonly LayoutEngine _engine;
    private readonly DocRange _selection;
    private readonly TaskScheduler _ui;
    private readonly string _name;
    private readonly int _currentPage;
    private readonly List<Func<SectionProps, SectionProps>> _changes = [];
    private WordDocument _document;
    private DocumentLayout? _layout;
    private CancellationTokenSource? _laying;
    private string _what = "document";
    private bool _two;

    /// <param name="layout">The finished layout the view shows; null (or an unfinished one) = laid out here first.</param>
    /// <param name="currentPage">The page the user looks at.</param>
    /// <param name="path">The file, for the title of a PDF; null = not saved yet.</param>
    public WordPrintModel(DocumentEditor editor, LayoutEngine engine, DocumentLayout? layout, PrintLabels labels, int currentPage, string title, string? path = null) : base(labels)
    {
        (_editor, _engine, _selection, _document, _currentPage) = (editor, engine, editor.Selection, editor.Document, currentPage);
        _name = Path.GetFileNameWithoutExtension(path ?? title);
        _ui = SynchronizationContext.Current is null ? TaskScheduler.Current : TaskScheduler.FromCurrentSynchronizationContext();
        StartPage = currentPage;
        Job = Job with { Name = title };
        Rows = MakeRows();
        if (layout is { Complete: true } && ReferenceEquals(layout.Document, _document)) Take(layout);
        else Lay();
    }

    public override IReadOnlyList<PrintRow> Rows { get; }

    public override PdfExportOptions Information => WordPrinting.Information(_document, _editor.Package, _name);

    /// <summary>The section the current page belongs to, with what was changed here.</summary>
    private SectionProps Section => _layout is { Pages.Count: > 0 } l ? l.Pages[Math.Clamp(_currentPage, 0, l.Pages.Count - 1)].Section : _document.LastSection;

    public override string Summary
    {
        get
        {
            if (Pages.Count == 0) return Labels[IsWorking ? "working" : "nothing"];
            var parts = new List<string> { Labels.Count("pages", Pages.Count) };
            // documents may mix papers: the sentence tells the first page's
            var (width, height) = (Pages[0].Width, Pages[0].Height);
            var paper = Papers.FirstOrDefault(p => Near(p.Width, Math.Min(width, height) * 20) && Near(p.Height, Math.Max(width, height) * 20)).Name ?? Other(Math.Min(width, height) * 20, Math.Max(width, height) * 20);
            parts.Add(Labels.Format(width > height + 1 ? "summary.landscape" : "summary.portrait", paper));
            if (Job.Copies > 1) parts.Add(Labels.Count("copies", Job.Copies));
            return string.Join(", ", parts);
        }
    }

    private static bool Near(double a, double b) => Math.Abs(a - b) < 60; // a millimetre

    private string Other(double width, double height) => Labels.Format("paper.other", (width / TwipsPerCm).ToString("0.#", Labels.Culture), (height / TwipsPerCm).ToString("0.#", Labels.Culture));

    // ───────────── laying out ─────────────

    private void Lay()
    {
        _laying?.Cancel();
        var cancel = _laying = new CancellationTokenSource();
        IsWorking = true;
        var (document, previous) = (_document, _layout);
        Task.Run(() => _engine.Layout(document, previous, null, cancel.Token), cancel.Token).ContinueWith(t =>
        {
            if (cancel.IsCancellationRequested) return;
            _laying = null;
            Take(t.Result);
        }, CancellationToken.None, TaskContinuationOptions.OnlyOnRanToCompletion, _ui);
        RaiseChanged();
    }

    private void Take(DocumentLayout layout)
    {
        IsWorking = false;
        _layout = layout;
        Compose();
    }

    private void Compose()
    {
        if (_layout is not { } layout) return;
        var pages = WordPrinting.Pages(layout, _editor.Package);
        if (_what == "page") pages = [pages[Math.Clamp(_currentPage, 0, pages.Count - 1)]];
        Pages = _two ? PagesPerSheet.Two(pages) : pages;
        RaiseChanged();
    }

    /// <summary>The document with the changes made here, or only what was selected in it.</summary>
    private void Rebuild()
    {
        var trial = new DocumentEditor(_editor.Document, _editor.Package);
        foreach (var c in _changes) trial.ChangeSection(c, true);
        _document = _what == "selection" ? WordPrinting.Selection(trial.Document, _editor.Package, _selection) ?? trial.Document : trial.Document;
        Lay();
    }

    private void Change(Func<SectionProps, SectionProps> change)
    {
        _changes.Add(change);
        Rebuild();
    }

    // ───────────── controls ─────────────

    private PrintRow[] MakeRows()
    {
        var l = Labels;
        return
        [
            new ChoiceRow("what", l["what"], () =>
            [
                new("document", l["what.document"]), new("page", l["what.page"], (_currentPage + 1).ToString(l.Culture)), .. _selection.IsEmpty ? [] : new PrintChoice[] { new("selection", l["what.selection"]) },
            ], () => _what, SetWhat),
            new SegmentsRow("orientation", l["orientation"], [l["portrait"], l["landscape"]], () => Section.PageWidth > Section.PageHeight ? 1 : 0, Turn),
            new ChoiceRow("paper", l["paper"], () => [.. Papers.Select(p => new PrintChoice(p.Name, p.Name, $"{(p.Width / TwipsPerCm).ToString("0.#", l.Culture)} × {(p.Height / TwipsPerCm).ToString("0.#", l.Culture)} cm"))], PaperName, v => SetPaper((string)v))
            {
                Beside = true, Other = () => Other(Math.Min(Section.PageWidth, Section.PageHeight), Math.Max(Section.PageWidth, Section.PageHeight)),
            },
            new ChoiceRow("margins", l["margins"], () => [.. MarginSets.Select((m, i) => new PrintChoice(i, l[m.Key], $"{(m.Side / TwipsPerCm).ToString("0.#", l.Culture)} × {(m.End / TwipsPerCm).ToString("0.#", l.Culture)} cm"))], () => MarginIndex() is >= 0 and var i ? i : null, v => SetMarginSet((int)v)) { Other = () => l["margins.own"] },
            new CheckRow("two", l["two"], () => _two, on =>
            {
                _two = on;
                Compose();
            }),
            new CheckRow("gray", l["gray"], () => Job.Gray, on => Job = Job with { Gray = on }),
        ];
    }

    private void SetWhat(object value)
    {
        var (before, now) = (_what, (string)value);
        if (before == now) return;
        _what = now;
        if (before == "selection" || now == "selection") Rebuild();
        else Compose();
    }

    private object? PaperName() => Papers.FirstOrDefault(p => Near(p.Width, Math.Min(Section.PageWidth, Section.PageHeight)) && Near(p.Height, Math.Max(Section.PageWidth, Section.PageHeight))).Name;

    private void SetPaper(string name)
    {
        var p = Papers.First(x => x.Name == name);
        Change(s => s.PageWidth > s.PageHeight ? s with { PageWidth = p.Height, PageHeight = p.Width } : s with { PageWidth = p.Width, PageHeight = p.Height });
    }

    /// <summary>The margins turn with the page, as in Word.</summary>
    private void Turn(int to) => Change(s => s.PageWidth > s.PageHeight == (to == 1) ? s : s with
    {
        PageWidth = s.PageHeight, PageHeight = s.PageWidth, Landscape = to == 1, MarginTop = s.MarginLeft, MarginBottom = s.MarginRight, MarginLeft = Math.Abs(s.MarginBottom), MarginRight = Math.Abs(s.MarginTop),
    });

    private int MarginIndex() => Section is var s ? Array.FindIndex(MarginSets, m => Same(s.MarginLeft, m.Side) && Same(s.MarginRight, m.Side) && Same(s.MarginTop, m.End) && Same(s.MarginBottom, m.End)) : -1;

    private static bool Same(int a, int b) => Math.Abs(a - b) <= 2;

    private void SetMarginSet(int index)
    {
        var m = MarginSets[index];
        Change(s => s with { MarginLeft = m.Side, MarginRight = m.Side, MarginTop = m.End, MarginBottom = m.End });
    }

    public override void Keep()
    {
        if (_changes.Count == 0) return;
        var all = _changes.ToArray();
        _changes.Clear();
        _editor.ChangeSection(s => all.Aggregate(s, (x, c) => c(x)), true);
    }

    public override void Dispose()
    {
        _laying?.Cancel();
        base.Dispose();
    }
}

/// <summary>The print view of a Word document: its pages (<see cref="Pages"/>) to show over the document and the panel to put beside them.</summary>
public sealed class WordPrintSession : IDisposable
{
    /// <inheritdoc cref="WordPrintModel(DocumentEditor, LayoutEngine, DocumentLayout?, PrintLabels, int, string, string?)"/>
    public WordPrintSession(DocumentEditor editor, LayoutEngine engine, DocumentLayout? layout, IPrinters printers, PrintLabels labels, int currentPage, string title, string? path = null)
    {
        Model = new WordPrintModel(editor, engine, layout, labels, currentPage, title, path);
        Pages = new PageGallery(Model);
        Panel = new PrintPanel(Model, printers, preview: false);
    }

    public WordPrintModel Model { get; }

    /// <summary>Goes over the document (<see cref="PrintHost.Show"/>).</summary>
    public PageGallery Pages { get; }

    public PrintPanel Panel { get; }

    public void Dispose()
    {
        Model.Keep();
        Panel.Dispose();
        Pages.Dispose();
        Model.Dispose();
    }
}
