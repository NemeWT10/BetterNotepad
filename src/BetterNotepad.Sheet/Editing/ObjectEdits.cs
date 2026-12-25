using BetterNotepad.Office.Drawing;
using BetterNotepad.Sheet.Editing;

namespace BetterNotepad.Sheet;

/// <summary>Changing pictures, shapes and groups on a sheet: their looks, turning, cropping, another picture file, their order.</summary>
public sealed partial class WorkbookEditor
{
    /// <summary>
    /// Changes the XML of an object, and its place with it when <paramref name="anchor"/> is given; gives the object as it is now (the
    /// same one when nothing changed).
    /// </summary>
    public SheetDrawing ChangeObject(Worksheet s, SheetDrawing drawing, Func<ObjectEditor, ObjectEditor> change, DrawingAnchor? anchor = null, string action = "Edit.Object")
    {
        var next = drawing;
        Edit(action, s, () =>
        {
            next = _book.ChangedObject(drawing, anchor ?? drawing.Anchor, (_, xml) => change(xml));
            if (!ReferenceEquals(next, drawing)) ReplaceDrawing(s, drawing, next);
        });
        return next;
    }

    private (UndoStep Step, SheetDrawing Drawing)? _growing;

    /// <summary>
    /// Another text in an object, letter by letter while it is typed. <paramref name="continues"/>: undo takes it back together with the
    /// change before, when that was one of the same text and nothing else happened since.
    /// </summary>
    public SheetDrawing ChangeText(Worksheet s, SheetDrawing drawing, Func<ObjectEditor, ObjectEditor> change, DrawingAnchor? anchor, bool continues)
    {
        const string action = "Edit.ShapeText";
        var step = _done.Count > 0 ? _done[^1] : null;
        // a state that is in the file stays one that undo can stop at
        if (!continues || _open is not null || step is null || _undone.Count > 0 || _growing is not { } g || g.Step != step || !ReferenceEquals(g.Drawing, drawing) || step.State == _saved)
        {
            var made = ChangeObject(s, drawing, change, anchor, action);
            _growing = ReferenceEquals(made, drawing) ? null : (_done[^1], made);
            return made;
        }
        _book.HoldStill();
        var i = s.Drawings.IndexOf(d => ReferenceEquals(d, drawing));
        if (i < 0) return drawing;
        var next = _book.ChangedObject(drawing, anchor ?? drawing.Anchor, (_, xml) => change(xml));
        if (ReferenceEquals(next, drawing)) return drawing;
        s.Drawings = s.Drawings.SetAt(i, next); // the step keeps what was there before it began
        if (drawing.Part is { } between) _book.DropLoose(between);
        step.Grow();
        _growing = (step, next);
        Announce(step, false);
        return next;
    }

    /// <summary>Another picture in the frame of an old one: place, size, outline and description stay. Its crop goes, it was meant for the old picture.</summary>
    public SheetDrawing ReplacePicture(Worksheet s, SheetDrawing picture, byte[] data, string extension, DrawingAnchor? anchor = null)
    {
        var next = picture;
        var (ending, type) = PictureType(extension);
        Edit("Edit.ReplacePicture", s, () =>
        {
            next = _book.ChangedObject(picture, anchor ?? picture.Anchor, (owner, xml) =>
                xml.SetCrop(0, 0, 0, 0).SetPicture(_book.LoosePart(owner, "image", "xl/media/image", "." + ending, data, type)));
            ReplaceDrawing(s, picture, next);
        });
        return next;
    }

    /// <summary>One step to the front or back, past the next drawing that lies over or under this one.</summary>
    /// <param name="overlaps">Whether two drawings cover each other; the others are of no interest for the order that is seen.</param>
    public void StepDrawing(Worksheet s, SheetDrawing drawing, bool front, Func<SheetDrawing, SheetDrawing, bool> overlaps) => Edit("Edit.OrderDrawing", s, () =>
    {
        var i = s.Drawings.IndexOf(d => d.Id == drawing.Id);
        if (i < 0) return;
        var step = front ? 1 : -1;
        var to = i + step;
        while (to >= 0 && to < s.Drawings.Count && !overlaps(s.Drawings[i], s.Drawings[to])) to += step;
        if (to < 0 || to >= s.Drawings.Count) return; // nothing is in front of it (or behind it) any more
        SetDrawings(s, s.Drawings.RemoveAt(i).Insert(to, s.Drawings[i]));
    });

    private static (string Extension, string Type) PictureType(string extension)
    {
        extension = extension.TrimStart('.').ToLowerInvariant() is var x && x == "jpg" ? "jpeg" : x;
        return (extension, "image/" + (extension switch { "svg" => "svg+xml", "tif" => "tiff", "emf" => "x-emf", "wmf" => "x-wmf", _ => extension }));
    }
}
