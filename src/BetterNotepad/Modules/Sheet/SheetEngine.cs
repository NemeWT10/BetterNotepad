using System.Globalization;
using BetterNotepad.Core.Localization;
using BetterNotepad.Core.Settings;
using BetterNotepad.Modules.Office;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf;
using BetterNotepad.Sheet.Wpf.Printing;

namespace BetterNotepad.Modules.Sheet;

/// <summary>Excel workbooks: the workbook with its editor and calculation behind the seam, the grid with the ribbon in front.</summary>
internal sealed class SheetEngine : IOfficeEngine
{
    public void Prepare(double dpi)
    {
        LibraryTexts.Add(SheetTexts.All);
        RibbonedContent.PrepareRibbon(static () => SheetRibbon.Definition);
    }

    public byte[] CreateBlank(OfficeNewOptions options) => BlankSheetFile.Create(options);

    public IOfficeSession Open(OfficeSource source, CancellationToken cancel)
    {
        var package = OfficePackages.Open(source);
        try
        {
            // numbers and dates as Windows writes them, function names as the user wants them
            var polish = SettingsService.I.Get<OfficeSettings>().ViewOptions(readOnly: false, compact: false).PolishFunctions;
            return new SheetSession(Workbook.Open(package, SheetCulture.From(CultureInfo.CurrentCulture, polish)));
        }
        catch
        {
            package.Dispose();
            throw;
        }
    }

    private readonly Lazy<WindowsSpelling?> _spelling = new(WindowsSpelling.Create);

    public IOfficeContent CreateContent(IOfficeSession session, OfficeViewOptions options, IOfficeHost host) =>
        new SheetTabContent((SheetSession)session, options, host, _spelling.Value is { } s ? new CellSpelling(s) : null);

    public void ReleaseShared() => WorkbookView.TrimShared();

    /// <summary>Cells do not say which language they are in: words may be right in the one of the program, in Polish or in English.</summary>
    private sealed class CellSpelling(WindowsSpelling windows) : ISheetSpelling
    {
        private static string Language => Loc.I.IsPolish ? "pl-PL" : "en-US";

        public IReadOnlyList<(int Start, int Length)> Check(string text) => SpellingRules.Check(text, Language, windows.Check, windows.Supports);

        private string LanguageOf(string text) => SpellingRules.LanguageOf(text, Language, windows.Check, windows.Supports);

        public IReadOnlyList<string> Suggest(string word, string text) => windows.Suggest(word, LanguageOf(text));

        public void AddToDictionary(string word, string text) => windows.AddToDictionary(word, LanguageOf(text));

        public void Ignore(string word) => windows.Ignore(word, Language);
    }
}

/// <summary>
/// An open workbook. The sheet in front is read as soon as a view shows it (row by row onto the screen), the others follow in the
/// background, so that the first edit finds everything its formulas may need.
/// </summary>
internal sealed class SheetSession : IOfficeSession
{
    private Workbook? _book;
    private Task? _all;

    public SheetSession(Workbook book)
    {
        _book = book;
        book.Changed += OnChanged;
    }

    /// <summary>Columns left out of the last print stay out while the workbook is open.</summary>
    public SheetPrintModel.Memory PrintMemory { get; } = new();

    public string FileName
    {
        set
        {
            if (_book is { } b && b.FileName != value) b.FileName = value;
        }
    }

    public Workbook Book => _book ?? throw new ObjectDisposedException(nameof(SheetSession));

    /// <summary>Asked for after the first view has started its sheet: that reading reports its progress, this one only waits for it.</summary>
    public Task FullyLoaded => _all ??= _book?.LoadAllAsync() ?? Task.CompletedTask;

    public void CompleteLoading()
    {
        if (_book is not { } b) return;
        if (b.NeedsCalculation) b.Editor.CalculateLoaded();
        // reports whose file asks for it are read again; a workbook without them stops at the first question
        if (b.PivotTables.Any(static p => p.Table.Cache.State == BetterNotepad.Sheet.Pivots.PivotCacheState.RefreshOnOpen)) b.Editor.RefreshLoadedPivots();
    }

    public bool IsModified => _book is { Editor.IsModified: true };

    public bool HasHistory => _book is { } b && (b.Editor.CanUndo || b.Editor.CanRedo);

    public event Action? Changed;

    private void OnChanged(object? sender, WorkbookChangedEventArgs e)
    {
        if (e.Kinds == ChangeKind.Loaded) return; // reading goes on; comes from its thread
        Changed?.Invoke();
    }

    /// <summary>
    /// The workbook changes in place: its changed parts are written first, in the background too, and an edit made in that moment waits
    /// for them. The fork of the package they end in keeps them whatever is edited afterwards.
    /// </summary>
    public IOfficeSnapshot Capture() => new Snapshot(Book.ForkUpdatedAsync(), Book.Editor.SavePoint);

    /// <summary>Which formula depends on which cell (45 MB for 100,000 formulas) is found out again by the next edit.</summary>
    public void ReleaseCaches() => _book?.Recalculator.Reset();

    public string ToCsv(char separator) => Book.Active.ToCsv(separator);

    public void MarkSaved(IOfficeSnapshot snapshot)
    {
        _book?.Editor.MarkSaved(((Snapshot)snapshot).Point);
        Changed?.Invoke();
    }

    public void Dispose()
    {
        if (_book is not { } b) return;
        _book = null;
        b.Changed -= OnChanged;
        b.Dispose();
    }

    private sealed class Snapshot(Task<OfficePackage> package, object point) : IOfficeSnapshot
    {
        /// <summary>The step of undo it was taken at.</summary>
        public object Point { get; } = point;

        public void Write(System.IO.Stream to) => package.GetAwaiter().GetResult().SaveTo(to);
    }
}
