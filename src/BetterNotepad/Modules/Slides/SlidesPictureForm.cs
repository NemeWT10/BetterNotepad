using System.Windows;
using BetterNotepad.Core;
using BetterNotepad.Core.Localization;
using BetterNotepad.Core.Settings;
using BetterNotepad.Modules.Office;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Wpf.Printing;
using BetterNotepad.Slides.Wpf.View;

namespace BetterNotepad.Modules.Slides;

/// <summary>"Save slides as pictures…": which slides, PNG or JPEG, how wide, into a folder or onto the clipboard.</summary>
internal static class SlidesPictureForm
{
    /// <summary>The form opened last (tests fill it in).</summary>
    internal static FormSpec? Last { get; private set; }

    public static void Open(SlidesView view, SlidesSession session, IOfficeHost host, string name)
    {
        var editor = session.Editor;
        var presentation = editor.Presentation;
        if (presentation.Slides.IsEmpty) return;
        var labels = SlideExport.PrintLabels();
        var selected = editor.Selection.Slides.Select(presentation.IndexOf).Where(static i => i >= 0).Order().ToList();
        // the version of this moment is what is saved, whatever is typed meanwhile
        var form = SlidePictures.Form(labels, presentation.Slides.Length, Math.Max(0, view.Status.Slide - 1), selected, r => _ = RunAsync(session, host, editor, presentation, r, name));
        var usual = SettingsService.I.Get<SlidesSettings>().PictureWidth;
        Last = form = form with { Fields = [.. form.Fields.Select(f => f is FormNumber { Key: "width" } n ? n with { Value = usual } : f)] };
        view.Menu.OpenForm(form, view.Surface, new Rect(view.Surface.ActualWidth / 2 - 150, view.Surface.ActualHeight * 0.15, 0, 0));
    }

    private static async Task RunAsync(SlidesSession session, IOfficeHost host, PresentationEditor editor, BetterNotepad.Slides.Model.Presentation presentation, SlidePictureRequest request, string name)
    {
        try
        {
            if (request.ToClipboard && request.Slides.Count == 1)
            {
                host.SetClipboard(SlidePictures.ForClipboard(SlidePictures.Draw(presentation, presentation.Slides[request.Slides[0]], session.Renderer, request.Width)));
                host.Notify(Loc.Plural("office.pictures.copied", 1));
                return;
            }
            string? folder;
            if (request.ToClipboard)
            {
                OfficeBackup.ClearClipboardFiles();
                folder = OfficeBackup.ClipboardDir;
            }
            else folder = host.PickFolder();
            if (folder is null) return;
            if (request.Slides.Count > 20) host.Notify(Loc.Plural("office.pictures.writing", request.Slides.Count));
            var writing = SlidePictures.SaveAsync(presentation, editor.Package, session.Layouter, request, folder, name, SlideExport.PrintLabels(), ct: session.Closing);
            session.Keep(writing);
            var files = await writing;
            if (request.ToClipboard)
            {
                host.SetClipboard(SlidePictures.ForClipboard(files));
                host.Notify(Loc.Plural("office.pictures.copied", files.Count));
            }
            else host.Offer(Loc.Plural("office.pictures.done", files.Count), Loc.T("office.pictures.show"), () => host.Reveal(files[0]));
        }
        catch (OperationCanceledException)
        {
            // the tab was closed
        }
        catch (Exception ex)
        {
            Log.Warn($"slides: pictures: {ex.Message}");
            host.Notify(Loc.T("save.failed", name, ex.Message), warning: true);
        }
    }
}
