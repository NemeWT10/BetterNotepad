using System.IO;
using BetterNotepad.Core.Localization;
using BetterNotepad.Modules.Office;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf;
using BetterNotepad.Slides.Wpf.Printing;
using BetterNotepad.Slides.Wpf.Rendering;

namespace BetterNotepad.Modules.Slides;

/// <summary>
/// One version of a presentation on its way out of the program: every slide as a page of a PDF, one as a PNG. Called on a background thread;
/// drawing gets a thread and a renderer of its own, so the user goes on working.
/// </summary>
internal sealed class SlideExport(Presentation presentation, OfficePackage package, ITextLayouter layouter, SceneLabels labels)
{
    private SlideRenderer? _renderer;

    /// <summary>Texts of the print view and of handouts in the interface language.</summary>
    public static PrintLabels PrintLabels()
    {
        LibraryTexts.Add(PrintTexts.All);
        LibraryTexts.Add(SlidesPrintTexts.All);
        return new PrintLabels { Text = LibraryTexts.Of, Culture = Loc.I.Culture };
    }

    private SlideRenderer Renderer => _renderer ??= new SlideRenderer(package, layouter, labels);

    /// <summary>The slides of the show, hidden ones only when there are no others.</summary>
    public void WritePdf(Stream to)
    {
        if (presentation.Slides.IsEmpty) throw new InvalidOperationException("The presentation has no slides.");
        var options = new SlidesPrintOptions { Hidden = presentation.Slides.All(static s => s.Hidden) };
        var texts = PrintLabels();
        Run(() => PdfWriter.Write(SlidesPrinting.Pages(presentation, package, Renderer, layouter, options, texts, forPdf: true), to, SlidesPrinting.Information(presentation, package)));
    }

    public void WritePicture(int index, int width, Stream to)
    {
        if (index < 0 || index >= presentation.Slides.Length) throw new InvalidOperationException("The presentation has no such slide.");
        Run(() => to.Write(SlidePictures.Pack(SlidePictures.Draw(presentation, presentation.Slides[index], Renderer, width), jpeg: false)));
    }

    private static void Run(Action work) => StaTask.Run("Slides export", work, CancellationToken.None).GetAwaiter().GetResult();
}
