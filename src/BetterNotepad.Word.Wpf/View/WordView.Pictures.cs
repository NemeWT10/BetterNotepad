using BetterNotepad.Office.Drawing;
using System.Windows;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.View.Clipboard;
using BetterNotepad.Word.Wpf.View.Objects;

namespace BetterNotepad.Word.Wpf.View;

// What the buttons of a selected picture do: crop, caption, replace, edit, reset, alternative text.
public sealed partial class WordView
{
    // ───────────── crop ─────────────

    public void StartCrop()
    {
        if (!Writable() || LocateObject() is not { Object: DrawingObject d } o || ObjectKinds.Of(d) != ObjectKind.Picture || LayoutOf(o.At) is not { } layout) return;
        if (PictureOf(o.At, d, 1600) is not { } picture)
        {
            _services.Notify(Labels["picture.noCrop"], true);
            return;
        }
        _crop = new CropSession(this, o, layout, picture);
        UpdateObjectParts();
        _surface.RedrawTop();
    }

    private void EndCrop(bool apply)
    {
        if (_crop is not { } c) return;
        _crop = null;
        if (apply && c.Result() is { } layout && SelectedObject is { } o && o.At == c.At) ChangeObject(layout);
        UpdateObjectParts();
        _surface.RedrawTop();
    }

    // ───────────── caption, texts ─────────────

    /// <summary>"Rysunek 1" / "Figure 1" under the selected picture (or "Table 1" over a table), numbered by itself.</summary>
    public void AddCaption(string text = "")
    {
        if (!Writable()) return;
        var o = SelectedObject;
        var table = o is null && Editor.Caret.Path.InTable;
        var label = Labels[table ? "caption.table" : "caption.figure"];
        Edit(() => Editor.Group(EditKind.Caption, () =>
        {
            if (o is { Object: DrawingObject } x && LayoutOf(x.At) is { } was && was.Wrap != WrapKind.Inline && LocateObject() is { } place)
                // a caption stands under a picture in the text: one beside it gets a line of its own first
                Put(Editor, x.At, was, ObjectSpot.Center, place);
            Editor.InsertCaption(label, text, above: table);
        }));
    }

    private void OpenAltText()
    {
        if (SelectedObject is not { } o || LayoutOf(o.At) is not { } l) return;
        OpenForm(new FormSpec(Labels["alt.title"], [new FormText("text", Labels["alt.text"], l.Description), new FormNote(Labels["alt.note"])], Labels["ok"], v => ChangeObject(l with { Description = ((string)v["text"]).Trim() })));
    }

    // ───────────── replace, edit, reset ─────────────

    private void PickReplacement()
    {
        if (!Writable() || SelectedObject is not { Object: DrawingObject } o) return;
        var files = _services.PickPictures();
        if (files.Count == 0) return;
        if (Files(new DataObject(DataFormats.FileDrop, new[] { files[0] })) is [var f]) ReplacePicture(o.At, f.Bytes);
        FocusDocument();
    }

    private bool _editingPicture;

    /// <summary>Opens the picture in the app's picture editor; what comes back takes its place in the same size.</summary>
    private async void EditPicture()
    {
        if (!Writable() || _editingPicture || _services.EditPicture is not { } edit || SelectedObject is not { Object: DrawingObject d } o || PictureBytes(o.At, d) is not { } bytes) return;
        _editingPicture = true;
        try
        {
            // formats the picture editor does not read come as PNG
            if (PictureFile.Decode(bytes) is { } image && ImageInfo.Read(bytes) is { Extension: not (".png" or ".jpg") }) bytes = PictureFile.Png(image);
            if (await edit(bytes) is not { } changed || _disposed) return;
            // the document may have been edited meanwhile: the picture is found again by itself
            foreach (var story in Document.AllStories())
                foreach (var (path, p) in Document.Paragraphs(story.Id))
                    foreach (var x in p.Objects)
                        if (ReferenceEquals(x.Object, d))
                        {
                            var at = new DocPosition(story.Id, path, x.Offset);
                            Commit(EditKind.Image, e =>
                            {
                                var was = e.GetDrawing(at);
                                e.ReplaceImage(at, (PictureFile.Prepare(changed) ?? throw new NotSupportedException()).ToImage());
                                // a picture cropped in the editor has other proportions: the width stays
                                if (was is not null && ImageInfo.Read(changed) is { } now && ImageInfo.Read(bytes) is { } old && Math.Abs(now.Width / now.Height - old.Width / old.Height) > 0.01 && e.GetDrawing(at) is { } l)
                                    e.SetDrawing(at, l with { Height = l.Width * now.Height / now.Width });
                                e.Select(new DocRange(at, at.At(at.Offset + 1)));
                            });
                            return;
                        }
        }
        catch (Exception ex) when (ex is NotSupportedException or System.IO.IOException)
        {
            _services.Notify(Labels["picture.bad"], true);
        }
        finally
        {
            _editingPicture = false;
        }
    }

    /// <summary>The size of the file itself, uncropped, not turned; at most as wide as the text.</summary>
    private void ResetPicture()
    {
        if (LocateObject() is not { Object: DrawingObject d } o || LayoutOf(o.At) is not { } l || PictureBytes(o.At, d) is not { } bytes || ImageInfo.Read(bytes)?.Points is not { Width: > 0, Height: > 0 } p) return;
        var by = Math.Min(1, ColumnAt(o).Width / p.Width);
        ChangeObject(l with { Width = p.Width * by, Height = p.Height * by, Crop = default, Rotation = 0 });
    }

    // ───────────── menus of the bar ─────────────

    private void OpenSizeMenu(FrameworkElement anchor) => OpenPopup(new RibbonPopup(
        new EntriesPart([.. new[] { 0.25, 0.5, 0.75, 1.0 }.Select(static p => new RibbonEntry("size." + (p * 100).ToString("0", System.Globalization.CultureInfo.InvariantCulture)) { Command = "word.object.size", Value = p, Icon = "width" })]) { Heading = "size.heading" },
        new EntriesPart(RibbonEntry.Line, new RibbonEntry("size.own") { Command = "word.object.size.dialog", Icon = "scale" }, new RibbonEntry("word.picture.reset") { Icon = "picture.reset" })), anchor);

    private void OpenObjectMenu(FrameworkElement anchor) => OpenPopup(ObjectMenu(), anchor);

    private void OpenObjectSize()
    {
        if (ActiveObject is not { } o || LayoutOf(o.At) is not { } l) return;
        var ratio = l.Width / Math.Max(0.1, l.Height);
        OpenForm(new FormSpec(Labels["size.title"],
            [new FormNumber("w", Labels["size.width"], l.Width, RibbonUnit.Centimeters, 0.1, 55), new FormNumber("h", Labels["size.height"], l.Height, RibbonUnit.Centimeters, 0.1, 55), new FormCheck("keep", Labels["size.keep"], true)], Labels["ok"], v =>
            {
                double w = (double)v["w"], h = (double)v["h"];
                // the number that was changed decides
                if ((bool)v["keep"]) (w, h) = Math.Abs(w - l.Width) > 0.05 || Math.Abs(h - l.Height) <= 0.05 ? (w, w / ratio) : (h * ratio, h);
                ChangeObject(l with { Width = w, Height = h });
            }));
    }
}
