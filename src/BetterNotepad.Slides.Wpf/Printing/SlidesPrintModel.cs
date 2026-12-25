using System.IO;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.Rendering;

namespace BetterNotepad.Slides.Wpf.Printing;

/// <summary>Where the user is when the print view opens.</summary>
/// <param name="Current">The slide in front, 0-based.</param>
/// <param name="Selected">Slides selected in the panel, 0-based.</param>
/// <param name="Title">The tab's name: that of the print job.</param>
/// <param name="Path">The file; null = not saved yet.</param>
public sealed record SlidesPrintStart(int Current, IReadOnlyList<int> Selected, string Title, string? Path = null)
{
    /// <summary>The options used last for this presentation; null = what its file says.</summary>
    public SlidesPrintOptions? Options { get; init; }

    /// <summary>What dates show; null = now.</summary>
    public DateTime? Now { get; init; }
}

/// <summary>The print panel's model of a presentation. Pages are put together in the background; the presentation itself is never changed.</summary>
public sealed partial class SlidesPrintModel : PrintModel
{
    private const string All = "all", Current = "current", Selection = "selection", Range = "range", Section = "section:";

    private static readonly PrintedLayout[] Layouts = [PrintedLayout.Slides, PrintedLayout.Handouts, PrintedLayout.Notes, PrintedLayout.Outline];

    private readonly PrintSource _source;
    private readonly SlideRenderer _renderer;
    private readonly SlidesPrintStart _start;
    private readonly string _name;
    private readonly TaskScheduler _ui;
    private SlidesPrintOptions _options;
    private string _what = All, _range = "";
    private IReadOnlyList<int> _typed = [];
    private CancellationTokenSource? _working;
    private Result? _result;

    /// <summary>What one round of work found: the pages, those for a PDF, which slides are on them, the remarks.</summary>
    private sealed record Result(IReadOnlyList<PrintPage> Pages, IReadOnlyList<PrintPage> Pdf, IReadOnlyList<int> Slides, bool Landscape, PrintFacts Facts);

    /// <param name="presentation">As it is now; edits made later are not in the print.</param>
    /// <param name="layouter">The one of the open presentation: what it has laid out already is used again.</param>
    public SlidesPrintModel(Presentation presentation, OfficePackage package, ITextLayouter layouter, PrintLabels labels, SlidesPrintStart start, SceneLabels? sceneLabels = null) : base(labels)
    {
        // a renderer of its own: pages for paper are drawn while the view goes on with its own
        _renderer = new SlideRenderer(package, layouter, sceneLabels);
        _source = new PrintSource(presentation, package, _renderer, layouter, labels) { Now = start.Now ?? DateTime.Now };
        _start = start;
        _options = start.Options ?? SlidesPrintOptions.Of(presentation);
        _name = Path.GetFileNameWithoutExtension(start.Path ?? start.Title);
        _ui = SynchronizationContext.Current is null ? TaskScheduler.Current : TaskScheduler.FromCurrentSynchronizationContext();
        Job = Job with { Name = start.Title, Gray = _options.Ink != PrintInk.Color };
        Rows = MakeRows();
        PrinterRows = MakePrinterRows();
        Work();
    }

    private Presentation Presentation => _source.Presentation;

    public override IReadOnlyList<PrintRow> Rows { get; }

    public override IReadOnlyList<PrintRow> PrinterRows { get; }

    public override bool HasPageRange => false;

    public override PdfExportOptions Information => SlidesPrinting.Information(Presentation, _source.Package, _name);

    public override IReadOnlyList<PrintPage> PdfPages => _result?.Pdf ?? [];

    public SlidesPrintOptions Options
    {
        get => _options;
        set
        {
            if (value == _options) return;
            _options = value;
            if (Job.Gray != (value.Ink != PrintInk.Color)) Job = Job with { Gray = value.Ink != PrintInk.Color };
            Work();
        }
    }

    /// <summary>The slides on the pages, 0-based.</summary>
    public IReadOnlyList<int> Slides => _result?.Slides ?? [];

    public override string Summary
    {
        get
        {
            if (_result is not { Pages.Count: > 0 } r) return Labels[IsWorking ? "working" : "nothing"];
            var parts = new List<string> { Labels.Count("slides.slides", r.Slides.Count) };
            if (_options.Layout is PrintedLayout.Notes or PrintedLayout.Outline) parts.Add(Labels[_options.Layout == PrintedLayout.Notes ? "slides.summary.notes" : "slides.summary.outline"]);
            parts.Add(Labels.Count("pages", r.Pages.Count));
            parts.Add(Labels.Format(r.Landscape ? "summary.landscape" : "summary.portrait", PrintPaper.Of(_options.Paper).Name));
            if (Job.Copies > 1) parts.Add(Labels.Count("copies", Job.Copies));
            return string.Join(", ", parts);
        }
    }

    public override IReadOnlyList<PrintNote> Notes => _notes;

    private IReadOnlyList<PrintNote> _notes = [];

    // ───────────── working ─────────────

    /// <summary>The chosen slides before hidden ones are left out.</summary>
    private IReadOnlyList<int> Wanted => _what switch
    {
        Current => [Math.Clamp(_start.Current, 0, Math.Max(0, Presentation.Slides.Length - 1))],
        Selection => [.. _start.Selected.Where(i => i >= 0 && i < Presentation.Slides.Length).Distinct().Order()],
        Range => _typed,
        _ when _what.StartsWith(Section, StringComparison.Ordinal) && Presentation.Sections.FirstOrDefault(s => s.Id == _what[Section.Length..]) is { } section => [.. Enumerable.Range(0, Presentation.Slides.Length).Where(i => section.Slides.Contains(Presentation.Slides[i].Id))],
        _ => [.. Enumerable.Range(0, Presentation.Slides.Length)],
    };

    private void Work()
    {
        _working?.Cancel();
        var cancel = _working = new CancellationTokenSource();
        IsWorking = true;
        var (options, wanted, source) = (_options, Wanted, _source);
        // the slide asked for by itself prints, hidden or not
        var always = _what == Current;
        Task<Result> work = null!;
        _ = StaTask.Run("BetterNotepad.PrintPages", () => work = Task.FromResult(Make()), cancel.Token).ContinueWith(t =>
        {
            if (cancel.IsCancellationRequested) return;
            _working = null;
            IsWorking = false;
            if (t.IsCompletedSuccessfully)
            {
                _result = work.Result;
                Pages = _result.Pages;
                _notes = Remarks(_result);
            }
            RaiseChanged();
        }, CancellationToken.None, TaskContinuationOptions.None, _ui);
        RaiseChanged();

        Result Make()
        {
            var hidden = always ? [] : wanted.Where(i => source.Presentation.Slides[i].Hidden).ToList();
            IReadOnlyList<int> slides = options.Hidden || hidden.Count == 0 ? wanted : [.. wanted.Except(hidden)];
            var silent = options.Layout == PrintedLayout.Notes ? slides.Where(i => string.IsNullOrWhiteSpace(source.Presentation.Slides[i].Notes?.Text)).ToList() : [];
            if (options.OnlyWithNotes && silent.Count < slides.Count) slides = [.. slides.Except(silent)];
            cancel.Token.ThrowIfCancellationRequested();
            var pages = SlidesPrinting.Pages(source, options, slides, false, cancel.Token);
            var pdf = SlidesPrinting.OwnSize(options, true) ? SlidesPrinting.Pages(source, options, slides, true, cancel.Token) : pages;
            var facts = PrintFacts.Of(source, options, slides, hidden, silent, cancel.Token);
            return new Result(pages, pdf, slides, slides.Count > 0 && SheetBuilder.IsLandscape(options, source), facts);
        }
    }

    // ───────────── controls ─────────────

    private string L(string key) => Labels["slides." + key];

    /// <summary>An example in numbers this presentation has.</summary>
    internal string RangeHint => Labels.Format("slides.range.hint", Presentation.NumberOf(0), Presentation.NumberOf(2), Presentation.NumberOf(4));

    private PrintRow[] MakeRows()
    {
        return
        [
            new ChoiceRow("what", Labels["what"], WhatChoices, () => _what, v => SetWhat((string)v)),
            new TextRow("slides", L("range"), RangeHint, () => _what == Range ? _range : "", SetRange) { Beside = true },
            new TilesRow("layout", L("layout"), [.. Layouts.Zip(["slide", "handout", "notes", "outline"], (k, art) => new PrintTile(art, L("layout." + k.ToString().ToLowerInvariant()), L($"layout.{k.ToString().ToLowerInvariant()}.tip")))],
                () => Array.IndexOf(Layouts, _options.Layout), i => Options = _options with { Layout = Layouts[i], Landscape = null }),
            new SegmentsRow("count", L("count"), [.. SlidesPrintOptions.Counts.Select(n => n.ToString(Labels.Culture))], () => Math.Max(0, Array.IndexOf([.. SlidesPrintOptions.Counts], _options.PerPage)), i => Options = _options with { PerPage = SlidesPrintOptions.Counts[i], Landscape = null })
            {
                Shown = () => _options.Layout == PrintedLayout.Handouts,
            },
            new SegmentsRow("order", L("order"), [L("order.across"), L("order.down")], () => _options.Down ? 1 : 0, i => Options = _options with { Down = i == 1 }) { Shown = () => _options is { Layout: PrintedLayout.Handouts, PerPage: 4 or 6 or 9 } },
            new ChoiceRow("paper", Labels["paper"], () => [.. PrintPaper.All.Select(p => new PrintChoice(p.Name, p.Name, $"{(p.Width / 72 * 2.54).ToString("0.#", Labels.Culture)} × {(p.Height / 72 * 2.54).ToString("0.#", Labels.Culture)} cm"))], () => PrintPaper.Of(_options.Paper).Name, v => Options = _options with { Paper = (string)v }),
            new SegmentsRow("orientation", Labels["orientation"], [Labels["portrait"], Labels["landscape"]], () => Presentation.Slides.Length > 0 && SheetBuilder.IsLandscape(_options, _source) ? 1 : 0, i => Options = _options with { Landscape = i == 1 }) { Shown = () => _options.Layout != PrintedLayout.Notes },
            new SegmentsRow("ink", L("ink"), [L("ink.color"), L("ink.gray"), L("ink.bw")], () => (int)_options.Ink, i => Options = _options with { Ink = (PrintInk)i }),
            Check("white", () => _options.WhiteBackground || _options.Ink == PrintInk.BlackAndWhite, (o, on) => o with { WhiteBackground = on }, HasSlides),
            Check("frame", () => _options.HasFrame, (o, on) => o with { Frame = on }, HasSlides, true),
            Check("fill", () => _options.Fill, (o, on) => o with { Fill = on }),
            Check("numbers", () => _options.SlideNumbers, (o, on) => o with { SlideNumbers = on }, () => _options.Layout == PrintedLayout.Handouts, true),
            Check("hidden", () => _options.Hidden, (o, on) => o with { Hidden = on }),
            Check("comments", () => _options.Comments, (o, on) => o with { Comments = on }, null, true),
            Check("date", () => _options.Date, (o, on) => o with { Date = on }, HasEdges),
            Check("pages", () => _options.PageNumbers, (o, on) => o with { PageNumbers = on }, HasEdges, true),
            Check("pdf.size", () => _options.PdfInSlideSize, (o, on) => o with { PdfInSlideSize = on }, () => _options.Layout == PrintedLayout.Slides),
            new TextRow("header", L("header"), L("text.hint"), () => _options.Header, t => Take(_options with { Header = t.Trim() })) { Shown = HasEdges },
            new TextRow("footer", L("footer"), L("text.hint"), () => _options.Footer, t => Take(_options with { Footer = t.Trim() })) { Shown = HasEdges, Beside = true },
        ];

        bool HasSlides() => _options.Layout != PrintedLayout.Outline;
        bool HasEdges() => _options.Layout != PrintedLayout.Slides;

        CheckRow Check(string key, Func<bool> on, Func<SlidesPrintOptions, bool, SlidesPrintOptions> set, Func<bool>? shown = null, bool beside = false) => new(key, L(key), on, v => Options = set(_options, v)) { Shown = shown, Beside = beside };

        bool Take(SlidesPrintOptions o)
        {
            Options = o;
            return true;
        }
    }

    private PrintRow[] MakePrinterRows()
    {
        return
        [
            new ChoiceRow("sides", L("sides"), () => [new(PrintSides.AsPrinter, L("sides.printer")), new(PrintSides.One, L("sides.one")), new(PrintSides.LongEdge, L("sides.long")), new(PrintSides.ShortEdge, L("sides.short"))], () => Job.Sides, v => Job = Job with { Sides = (PrintSides)v }),
            new CheckRow("collate", L("collate"), () => Job.Collate, on => Job = Job with { Collate = on }) { Shown = () => Job.Copies > 1 },
        ];
    }

    private IReadOnlyList<PrintChoice> WhatChoices()
    {
        var n = Presentation.Slides.Length;
        var list = new List<PrintChoice> { new(All, L("what.all"), n.ToString(Labels.Culture)) };
        if (n > 0) list.Add(new PrintChoice(Current, L("what.current"), _source.NumberOf(Math.Clamp(_start.Current, 0, n - 1))));
        if (_start.Selected.Count > 1) list.Add(new PrintChoice(Selection, L("what.selection"), _start.Selected.Count.ToString(Labels.Culture)));
        foreach (var s in Presentation.Sections)
            if (s.Slides.Length > 0) list.Add(new PrintChoice(Section + s.Id, Labels.Format("slides.what.section", s.Name), s.Slides.Length.ToString(Labels.Culture)));
        if (_what == Range) list.Add(new PrintChoice(Range, L("what.range"), _range));
        return list;
    }

    private void SetWhat(string what)
    {
        if (what == _what) return;
        _what = what;
        Work();
    }

    private bool SetRange(string text)
    {
        if (text.Trim().Length == 0)
        {
            if (_what == Range) SetWhat(All);
            return true;
        }
        if (Parse(text) is not { } slides) return false;
        (_what, _range, _typed) = (Range, text, slides);
        Work();
        return true;
    }

    /// <summary>"1-3; 5" in the numbers the slides show, which need not begin with 1.</summary>
    internal IReadOnlyList<int>? Parse(string text)
    {
        var off = Presentation.FirstNumber - 1;
        var bad = false;
        if (off != 0)
            text = Number().Replace(text, m =>
            {
                if (int.TryParse(m.Value, out var n) && n - off > 0) return (n - off).ToString(System.Globalization.CultureInfo.InvariantCulture);
                bad = true;
                return "";
            });
        return bad ? null : PageRanges.Parse(text, Presentation.Slides.Length);
    }

    [GeneratedRegex(@"\d+")]
    private static partial Regex Number();

    public override void Dispose()
    {
        _working?.Cancel();
        _renderer.Release();
        base.Dispose();
    }
}

/// <summary>The print view of a presentation: its pages to show over the slides and the panel to put beside them.</summary>
public sealed class SlidesPrintSession : IDisposable
{
    /// <inheritdoc cref="SlidesPrintModel(Presentation, OfficePackage, ITextLayouter, PrintLabels, SlidesPrintStart, SceneLabels?)"/>
    public SlidesPrintSession(Presentation presentation, OfficePackage package, ITextLayouter layouter, IPrinters printers, PrintLabels labels, SlidesPrintStart start, SceneLabels? sceneLabels = null)
    {
        Model = new SlidesPrintModel(presentation, package, layouter, labels, start, sceneLabels);
        Pages = new PageGallery(Model);
        Panel = new PrintPanel(Model, printers, preview: false);
    }

    /// <summary>Its options are worth keeping for the next time.</summary>
    public SlidesPrintModel Model { get; }

    /// <summary>Goes over the slides (<see cref="PrintHost.Show"/>).</summary>
    public PageGallery Pages { get; }

    public PrintPanel Panel { get; }

    public void Dispose()
    {
        Panel.Dispose();
        Pages.Dispose();
        Model.Dispose();
    }
}
