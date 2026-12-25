using System.IO;
using BetterNotepad.Core;
using BetterNotepad.Core.Localization;
using BetterNotepad.Modules.Office;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Wpf;
using BetterNotepad.Slides.Wpf.Printing;
using BetterNotepad.Slides.Wpf.Rendering;
using BetterNotepad.Slides.Wpf.View;
using BetterNotepad.Slides.Wpf.Typesetting;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Modules.Slides;

/// <summary>Presentations: the model and its editor behind the seam, slides with the ribbon in front.</summary>
internal sealed class SlidesEngine : IOfficeEngine
{
    public void Prepare(double dpi) => RibbonedContent.PrepareRibbon(static () => SlidesRibbon.Definition);

    public byte[] CreateBlank(OfficeNewOptions options)
    {
        using var p = NewPresentation.Create(options.Polish ? "pl-PL" : "en-US", options.Author);
        if (options.WideSlides) return p.ToBytes();
        var editor = new PresentationEditor(PresentationReader.Read(p), p);
        editor.SetSlideSize(9144000, 6858000, SizeScaling.EnsureFit);
        return PresentationWriter.Save(editor.Presentation, p);
    }

    public IOfficeSession Open(OfficeSource source, CancellationToken cancel)
    {
        var package = OfficePackages.Open(source);
        try
        {
            var presentation = PresentationReader.Read(package);
            // the slide that shows first is read here, off the UI thread; the others follow in the background
            if (presentation.Slides is [var first, ..])
            {
                _ = first.Shapes;
                _ = presentation.LayoutOf(first)?.Shapes;
                _ = presentation.MasterOf(first)?.Shapes;
            }
            cancel.ThrowIfCancellationRequested();
            return new SlidesSession(new PresentationEditor(presentation, package) { Names = Names() });
        }
        catch
        {
            package.Dispose();
            throw;
        }
    }

    /// <summary>Names of new shapes in the selection pane, in the language of the program as in PowerPoint.</summary>
    private static SlideNames Names() => !Loc.I.IsPolish ? new SlideNames() : new SlideNames
    {
        Shape = "Kształt", TextBox = "Pole tekstowe", Line = "Łącznik", Picture = "Obraz", Media = "Multimedia", Table = "Tabela", Chart = "Wykres", Group = "Grupa", Title = "Tytuł",
        Content = "Symbol zastępczy zawartości", Notes = "Symbol zastępczy notatek", SlideImage = "Symbol zastępczy obrazu slajdu", Date = "Symbol zastępczy daty", Footer = "Symbol zastępczy stopki",
        Header = "Symbol zastępczy nagłówka", Number = "Symbol zastępczy numeru slajdu", DefaultSection = "Sekcja domyślna",
    };

    public IOfficeContent CreateContent(IOfficeSession session, OfficeViewOptions options, IOfficeHost host) => new SlidesContent((SlidesSession)session, options, host);

    public void ReleaseShared()
    {
        MathFactory.Trim();
        SlidesView.ReleaseShared();
        BetterNotepad.Slides.Timing.EffectGallery.Release();
    }

    public void Quit() => SlideShows.Quit();
}

/// <summary>
/// An open presentation. Its content never changes in place, so a snapshot is a reference to the version of that moment. Slides that
/// have not been looked at yet are read in the background.
/// </summary>
internal sealed class SlidesSession : IOfficeSession
{
    private readonly CancellationTokenSource _reading = new();
    private PresentationEditor? _editor;
    private ISlideRenderer? _renderer;
    private TextLayouter? _layouter;
    private Task? _all;
    private Task _kept = Task.CompletedTask;

    public SlidesSession(PresentationEditor editor)
    {
        _editor = editor;
        editor.Changed += OnChanged;
    }

    public PresentationEditor Editor => _editor ?? throw new ObjectDisposedException(nameof(SlidesSession));

    /// <summary>Draws the slides for every view of this presentation, for the show, for paper and pictures. First asked for on the UI thread.</summary>
    public ISlideRenderer Renderer => _renderer ??= new SlideRenderer(Editor.Package, Layouter, SlidesServices.SceneLabels());

    public ITextLayouter Layouter => _layouter ??= new TextLayouter();

    /// <summary>The presentation is being closed.</summary>
    public CancellationToken Closing => _reading.Token;

    /// <summary>Work that reads the file: it is not closed before this is done.</summary>
    public void Keep(Task work) => _kept = Task.WhenAll(_kept, work);

    public Task FullyLoaded => _all ??= _editor is { } e ? Task.Run(() => PresentationReader.ReadAll(e.Presentation, _reading.Token), _reading.Token) : Task.CompletedTask;

    public bool IsModified => _editor is { IsModified: true };

    public bool HasHistory => _editor is { } e && (e.CanUndo || e.CanRedo);

    public event Action? Changed;

    private void OnChanged(PresentationChange change) => Changed?.Invoke();

    /// <summary>What was set in the print view last, while the presentation is open; null = what its file says.</summary>
    public SlidesPrintOptions? PrintOptions { get; set; }

    public IOfficeSnapshot Capture() => new Snapshot(Editor.Presentation, Editor.Package, Layouter);

    public void MarkSaved(IOfficeSnapshot snapshot)
    {
        _editor?.MarkSaved(((Snapshot)snapshot).Presentation);
        Changed?.Invoke();
    }

    public void ReleaseCaches()
    {
        _renderer?.Release();
        if (_all is null or { IsCompleted: true }) _editor?.Presentation.Release();
    }

    public void Dispose()
    {
        if (_editor is not { } e) return;
        _editor = null;
        e.Changed -= OnChanged;
        _reading.Cancel();
        _renderer?.Release();
        _renderer = null;
        _layouter = null;
        // the reader may be in the middle of a slide, pictures of slides on their way to the disk
        var busy = Task.WhenAll(_all ?? Task.CompletedTask, _kept);
        if (!busy.IsCompleted) busy.ContinueWith(_ => e.Package.Dispose(), TaskScheduler.Default);
        else e.Package.Dispose();
    }

    private sealed class Snapshot(Presentation presentation, OfficePackage package, ITextLayouter layouter) : IOfficeSnapshot
    {
        private readonly Lazy<SlideExport> _export = new(() => new SlideExport(presentation, package, layouter, SlidesServices.SceneLabels()));

        public Presentation Presentation { get; } = presentation;

        public int Pages => Presentation.Slides.Length;

        public void Write(Stream to) => PresentationWriter.SaveTo(to, Presentation, package);

        public void Export(OfficeExport what, Stream to)
        {
            if (what.Type == OfficeFileType.Pdf) _export.Value.WritePdf(to);
            else _export.Value.WritePicture(what.Page, what.PixelWidth, to);
        }
    }
}
