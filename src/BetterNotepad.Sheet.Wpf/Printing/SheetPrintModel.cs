using System.IO;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Wpf.Printing;

namespace BetterNotepad.Sheet.Wpf.Printing;

/// <summary>
/// The print panel's model of a workbook. Changes are tried on a copy of the settings of each sheet and shown at once; they go into the
/// workbook, as one step to undo, when the user prints, saves a PDF or leaves (<see cref="Keep"/>). What is left out on paper only never
/// gets there: <see cref="Memory"/> keeps it as long as the workbook is open.
/// </summary>
public sealed class SheetPrintModel : PrintModel
{
    /// <summary>Rows and columns left out on paper, by sheet: give the same one again when the print view is opened again.</summary>
    public sealed class Memory
    {
        internal readonly System.Runtime.CompilerServices.ConditionalWeakTable<Worksheet, PrintSetup> LeftOut = [];
    }

    private static readonly int[] Papers = [9, 8, 11, 1, 5];
    private static readonly (string Key, double Side, double End, double Header)[] MarginSets = [("margins.normal", 0.7, 0.75, 0.3), ("margins.narrow", 0.25, 0.75, 0.3), ("margins.wide", 1, 1, 0.5)];

    private readonly Workbook _book;
    private readonly Memory _memory;
    private readonly Dictionary<Worksheet, PrintSetup> _tried = new(ReferenceEqualityComparer.Instance);
    private readonly DrawingFactory _drawings;
    private readonly string _fileName, _folder;
    private readonly Dictionary<Worksheet, PrintSource> _sources = new(ReferenceEqualityComparer.Instance);
    private readonly IReadOnlyList<CellRange> _selection;
    private readonly TaskScheduler _ui;
    private Worksheet _sheet;
    private object _what = "sheet";
    private IReadOnlyList<PrintNote> _notes = [];
    private int _turn, _noted;
    private bool _disposed;

    /// <param name="selection">The selected ranges of the sheet in front; one cell counts as nothing selected.</param>
    /// <param name="path">The file, for the codes of headers and the name of the job; null = not saved yet.</param>
    public SheetPrintModel(Workbook book, PrintLabels labels, IReadOnlyList<CellRange> selection, string title, string? path = null, Memory? memory = null, DrawingLabels? drawingLabels = null) : base(labels)
    {
        _book = book;
        _memory = memory ?? new Memory();
        _drawings = WorkbookView.MakeDrawings(book, drawingLabels);
        _sheet = book.Active;
        _selection = selection is [{ IsSingle: true }] ? [] : selection;
        _fileName = path is null ? title : Path.GetFileName(path);
        _folder = path is null ? "" : Path.GetDirectoryName(path) + "\\";
        _ui = SynchronizationContext.Current is null ? TaskScheduler.Current : TaskScheduler.FromCurrentSynchronizationContext();
        Job = Job with { Name = title };
        Rows = MakeRows();
        Update();
    }

    // ───────────── state ─────────────

    /// <summary>The sheet in front: the one the controls and the marks on the sheet are about.</summary>
    public Worksheet Sheet
    {
        get => _sheet;
        set
        {
            if (ReferenceEquals(_sheet, value)) return;
            _sheet = value;
            if (_what is not "book") _what = "sheet"; // a selection or table belongs to the sheet it is on
            Update();
        }
    }

    public PrintSetup Setup
    {
        get => SetupOf(_sheet);
        set
        {
            if (value == Setup) return;
            _tried[_sheet] = value;
            _memory.LeftOut.AddOrUpdate(_sheet, value);
            Update();
        }
    }

    private PrintSetup SetupOf(Worksheet sheet)
    {
        if (_tried.TryGetValue(sheet, out var s)) return s;
        var saved = PrintSetup.Of(sheet);
        return _memory.LeftOut.TryGetValue(sheet, out var m) ? saved with { SkippedRows = m.SkippedRows, SkippedColumns = m.SkippedColumns, ShowsHidden = m.ShowsHidden } : saved;
    }

    /// <summary>Takes settings with print areas: from now on these are printed, not the selection or table shown before.</summary>
    internal void Use(PrintSetup setup)
    {
        _what = "sheet";
        Setup = setup;
    }

    /// <summary>What other settings would give, without taking them.</summary>
    internal PrintPlan Try(PrintSetup setup) => new(_sources[_sheet], setup, Only);

    /// <summary>"sheet", "selection", "book", or a <see cref="SheetTable"/>.</summary>
    public object What
    {
        get => _what;
        set
        {
            if (_what.Equals(value)) return;
            _what = value;
            Update();
        }
    }

    /// <summary>Nothing is being worked out any more: pages and remarks are those of the settings (for tests).</summary>
    internal bool IsSettled => Plan is not null && !IsWorking && _noted == _turn;

    /// <summary>The ranges printed instead of the sheet's own, null = none.</summary>
    private IReadOnlyList<CellRange>? Only => _what switch { "selection" => _selection, SheetTable t => [t.Range], _ => null };

    /// <summary>How the sheet in front is divided, null while it is being looked at for the first time.</summary>
    public PrintPlan? Plan { get; private set; }

    public override string Summary
    {
        get
        {
            if (Plan is null) return Labels["working"];
            if (_what is not "book") return PrintWords.Summary(Plan, Labels);
            return Pages.Count == 0 ? Labels[IsWorking ? "working" : "nothing"] : Labels.Count("sheets", _book.Sheets.Count(s => s.Visibility == SheetVisibility.Visible && s.Kind != SheetKind.Other)) + ", " + Labels.Count("pages", Pages.Count);
        }
    }

    public override IReadOnlyList<PrintNote> Notes => _notes;

    public override PdfExportOptions Information => SheetPrinting.Information(_book, Path.GetFileNameWithoutExtension(_fileName));

    // ───────────── laying out ─────────────

    private void Update()
    {
        var turn = ++_turn;
        IReadOnlyList<Worksheet> needed = _what is "book" ? [.. _book.Sheets.Where(s => s.Visibility == SheetVisibility.Visible)] : [_sheet];
        var missing = needed.Append(_sheet).Distinct().Where(s => !_sources.ContainsKey(s)).ToList();
        if (missing.Count == 0)
        {
            Lay();
            return;
        }
        // a sheet seen for the first time: its end has to be found, which takes a moment when it is large
        IsWorking = true;
        if (!_sources.ContainsKey(_sheet)) Plan = null;
        Task.Run(() => missing.ConvertAll(s => new PrintSource(s))).ContinueWith(t =>
        {
            if (_disposed) return;
            foreach (var s in t.Result) _sources[s.Sheet] = s;
            if (turn == _turn) Lay();
        }, CancellationToken.None, TaskContinuationOptions.OnlyOnRanToCompletion, _ui);
        RaiseChanged();
    }

    private void Lay()
    {
        var plan = Plan = new PrintPlan(_sources[_sheet], Setup, Only);
        Pages = SheetPrinting.Pages(_book, new SheetPrintOptions
        {
            What = _what is "book" ? PrintWhat.Workbook : Only is null ? PrintWhat.Sheet : PrintWhat.Selection, Sheet = _sheet, Selection = Only ?? [], FileName = _fileName, Folder = _folder, Drawings = _drawings,
            Setups = SetupOf, Sources = s => _sources.GetValueOrDefault(s),
        });
        IsWorking = false;
        // what is wrong with it takes longer to find: the pages do not wait
        var turn = _turn;
        Task.Run(() => plan.Findings).ContinueWith(t =>
        {
            if (_disposed || turn != _turn) return;
            _noted = turn;
            _notes = _what is "book" ? [] : [.. t.Result.Select(f => PrintWords.Note(f, Labels, s => Setup = s))];
            RaiseChanged();
        }, CancellationToken.None, TaskContinuationOptions.OnlyOnRanToCompletion, _ui);
        RaiseChanged();
    }

    // ───────────── controls ─────────────

    public override IReadOnlyList<PrintRow> Rows { get; }

    private PageSetup Page => Setup.Page;

    private void SetPage(Func<PageSetup, PageSetup> change) => Setup = Setup with { Page = change(Page) };

    private PrintRow[] MakeRows()
    {
        var l = Labels;
        return
        [
            new ChoiceRow("what", l["what"], WhatChoices, () => _what, v => What = v),
            new TilesRow("size", l["size"],
            [
                new PrintTile("width", l["size.width"], l["size.width.tip"]), new PrintTile("page", l["size.page"], l["size.page.tip"]), new PrintTile("full", l["size.full"], l["size.full.tip"]), new PrintTile("own", l["size.own"]),
            ], () => SizeIndex, i => Setup = i switch { 0 => Setup.FitWidth(), 1 => Setup.OnOnePage(), 2 => Setup.Scaled(100), _ => Setup.Scaled(Plan?.Percent is { } p and not 100 ? p : 90) }),
            new NumberRow("scale", l["size.own"], "%", 10, 400, 5, () => Plan?.Percent ?? 100, v => Setup = Setup.Scaled(v)) { Shown = () => SizeIndex == 3 },
            new SegmentsRow("orientation", l["orientation"], [l["portrait"], l["landscape"]], () => Page.Landscape ? 1 : 0, i => SetPage(p => p with { Landscape = i == 1 })),
            new ChoiceRow("paper", l["paper"], PaperChoices, () => Paper, v => SetPage(p => p with { Paper = (int)v })) { Beside = true },
            new ChoiceRow("margins", l["margins"], () => [.. MarginSets.Select((m, i) => new PrintChoice(i, l[m.Key], Measures(m.Side, m.End)))], () => MarginIndex is >= 0 and var i ? i : null, v => SetMargins(MarginSets[(int)v])) { Other = () => l["margins.own"] },
            new CheckRow("titles", l["titles"], () => Setup.TitleRows is not null, on => Setup = Setup with { TitleRows = on ? HeaderRows() : null }) { Shown = () => _sheet.Kind != SheetKind.Chart },
            new CheckRow("gridlines", l["gridlines"], () => Page.GridLines, on => SetPage(p => p with { GridLines = on })) { Shown = () => _sheet.Kind != SheetKind.Chart },
            new CheckRow("headings", l["headings"], () => Page.Headings, on => SetPage(p => p with { Headings = on })) { Shown = () => _sheet.Kind != SheetKind.Chart },
            new CheckRow("center", l["center"], () => Page.CenterHorizontally, on => SetPage(p => p with { CenterHorizontally = on })) { Shown = () => _sheet.Kind != SheetKind.Chart },
            new CheckRow("gray", l["gray"], () => Job.Gray, on => Job = Job with { Gray = on }),
        ];

        string Measures(double side, double end) => $"{(side * 2.54).ToString("0.#", l.Culture)} × {(end * 2.54).ToString("0.#", l.Culture)} cm";
    }

    private int Paper => Page.IsDefaultPaper ? _book.UsualPaper : Page.Paper;

    private IReadOnlyList<PrintChoice> PaperChoices() => [.. Papers.Append(Paper).Distinct().Select(p => new PrintChoice(p, PrintWords.PaperName(p, Labels), SizeText(p)))];

    private string SizeText(int paper)
    {
        var (w, h) = PaperSize.Of(paper);
        return $"{(w * 2.54).ToString("0.#", Labels.Culture)} × {(h * 2.54).ToString("0.#", Labels.Culture)} cm";
    }

    private IReadOnlyList<PrintChoice> WhatChoices()
    {
        var list = new List<PrintChoice> { Setup.Areas.Count > 0 ? new("sheet", Labels.Format("what.sheet.area", Setup.Areas[0])) : new("sheet", Labels["what.sheet"]) };
        if (_selection.Count > 0 && ReferenceEquals(_sheet, _book.Active)) list.Add(new("selection", Labels["what.selection"], _selection.Count == 1 ? _selection[0].ToString() : null));
        foreach (var t in _sheet.Tables) list.Add(new(t, Labels.Format("what.table", t.Name), t.Range.ToString()));
        if (_book.Sheets.Count(s => s.Visibility == SheetVisibility.Visible) > 1) list.Add(new("book", Labels["what.book"]));
        return list;
    }

    private int SizeIndex => Page switch { { FitToPage: true, FitWidth: 1, FitHeight: 0 } => 0, { FitToPage: true, FitWidth: 1, FitHeight: 1 } => 1, { FitToPage: false, Scale: 100 } => 2, _ => 3 };

    private int MarginIndex => Array.FindIndex(MarginSets, m => Page.Left == m.Side && Page.Right == m.Side && Page.Top == m.End && Page.Bottom == m.End);

    private void SetMargins((string Key, double Side, double End, double Header) m) =>
        SetPage(p => p with { Left = m.Side, Right = m.Side, Top = m.End, Bottom = m.End, Header = m.Header, Footer = m.Header });

    private Band HeaderRows()
    {
        var range = Plan is { Areas.Count: > 0 } p ? p.Areas[0].Range : new CellRange(0, 0, 0, 0);
        return PrintFindings.HeaderOf(_sheet, range)?.Rows ?? new Band(range.Top, range.Top);
    }

    public override PageMargins? MarginsOf(int page) => _what is "book" ? null : new PageMargins(Page.Left * 72, Page.Top * 72, Page.Right * 72, Page.Bottom * 72);

    public override void SetMargins(int page, PageMargins m) => SetPage(p => p with
    {
        Left = m.Left / 72, Right = m.Right / 72, Top = m.Top / 72, Bottom = m.Bottom / 72,
        // the header stays between the paper's edge and the cells
        Header = Math.Min(p.Header, m.Top / 72), Footer = Math.Min(p.Footer, m.Bottom / 72),
    });

    public override void Keep()
    {
        foreach (var (sheet, setup) in _tried)
            if (sheet.Index >= 0) setup.Save(sheet);
    }

    public override void Dispose()
    {
        _disposed = true;
        base.Dispose();
    }
}
