using BetterNotepad.Office.Drawing;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

// Pictures and other drawings: inserting, placing, replacing.
public sealed partial class DocumentEditor
{
    /// <summary>The part holding these bytes; the same picture is stored once.</summary>
    internal string MediaPart(byte[] bytes, string extension, string contentType, string? like = null)
    {
        foreach (var part in Package.PartNames)
            if (Package.SizeOf(part) == bytes.Length && part.EndsWith(extension, StringComparison.OrdinalIgnoreCase) && Package.ReadBytes(part).AsSpan().SequenceEqual(bytes)) return part;
        var folder = like is null || like.Contains("/media/", StringComparison.Ordinal) ? Folder + "media/image" : Folder + "embeddings/object";
        var name = Package.FreePartName(folder, extension);
        Package.SetPart(name, bytes, contentType);
        return name;
    }

    private (string RelId, string? SvgRelId, ImageInfo Info) AddImage(StoryId story, ImageData image)
    {
        var info = ImageInfo.Read(image.Bytes) ?? throw new NotSupportedException("Word documents cannot hold this kind of picture: convert it to PNG first.");
        var part = Document.Get(story)!.Part;
        var svg = image.SvgBytes is null ? null : Package.AddRel(part, "image", MediaPart(image.SvgBytes, ".svg", "image/svg+xml"));
        return (Package.AddRel(part, "image", MediaPart(image.Bytes, info.Extension, info.ContentType)), svg, info);
    }

    /// <summary>
    /// Puts a picture in place of the selection, in the line or as <paramref name="layout"/> says (its size counts when it is not 0).
    /// Without a size it gets its own, at most the width of the text. Returns its place; the caret stands behind it.
    /// </summary>
    public DocPosition InsertImage(ImageData image, DrawingLayout? layout = null)
    {
        var place = Selection.Start;
        // in a text box pictures stand in the line, as in Word
        if (place.Story.Kind == StoryKind.TextBox && layout is { Wrap: not WrapKind.Inline }) layout = layout with { Wrap = WrapKind.Inline };
        Group(EditKind.Image, () =>
        {
            if (!Selection.IsEmpty) DeleteSelection();
            var at = place = Caret;
            var (rel, svg, info) = AddImage(at.Story, image);
            var (w, h) = layout is { Width: > 0, Height: > 0 } ? (layout.Width, layout.Height) : image.Size ?? info.Points;
            if (layout is not { Width: > 0 } && image.Size is null)
            {
                var section = SectionAt(at);
                double room = RoomAt(at) / 20.0 - (at.Story.Kind == StoryKind.TextBox ? 0.1 : 0), tall = Math.Max(100, (section.PageHeight - Math.Abs(section.MarginTop) - Math.Abs(section.MarginBottom)) / 20.0 - 20), by = Math.Min(1,
                    Math.Min(room / w, tall / h));
                (w, h) = (w * by, h * by);
            }
            var id = NewDrawingId();
            var raw = DrawingFrame.Picture(id, image.Name.Length > 0 ? image.Name : "Picture " + id.ToString(System.Globalization.CultureInfo.InvariantCulture), image.Description, rel, svg, w, h);
            if (layout is not null) raw = DrawingFrame.Write(raw, layout with { Width = w, Height = h, Description = layout.Description.Length > 0 ? layout.Description : image.Description });
            PutDrawing(raw, EditKind.Image);
        });
        return place;
    }

    /// <summary>
    /// Puts a ready drawing (a w:drawing element: a shape, a chart) in place of the selection. Link ids in it belong to the part of the
    /// caret's story already; it gets a number of its own. Returns its place; the caret stands behind it.
    /// </summary>
    public DocPosition InsertDrawing(string raw, DrawingLayout? layout = null, EditKind kind = EditKind.Insert)
    {
        raw = WithNewDrawingIds(Drawing(raw));
        var place = Selection.Start;
        // text boxes, and what is placed freely, cannot stand in a text box: it goes beside it
        if (Document.HostOf(place.Story) is not null && (layout is { Wrap: not WrapKind.Inline } || raw.Contains("txbxContent", StringComparison.Ordinal))) Select(Document.Outside(place));
        if (layout is not null) raw = DrawingFrame.Write(raw, layout);
        Group(kind, () =>
        {
            if (!Selection.IsEmpty) DeleteSelection();
            place = Caret;
            PutDrawing(raw, kind);
        });
        return place;
    }

    /// <summary>Another element for the drawing at a place (other fill, outline, text, chart), used exactly as given.</summary>
    public void ReplaceDrawing(DocPosition at, string raw, EditKind kind = EditKind.Image)
    {
        if (DrawingAt(at) is { } o) SetObject(at, o.Rewritten(Drawing(raw)), kind);
    }

    /// <summary>The element of a drawing, checked: broken XML must not get into the document.</summary>
    private static string Drawing(string raw)
    {
        raw = raw.Trim();
        if (Office.Xml.XmlParser.Parse(Fragment.Wrap(raw)).Children is not [{ Name: "w:drawing" or "w:pict" or "w:object" or "mc:AlternateContent" }]) throw new ArgumentException("Not a drawing (w:drawing).");
        return raw;
    }

    private void PutDrawing(string raw, EditKind kind)
    {
        var at = Caret;
        var p = Document.ParagraphAt(at);
        var with = ParaEdit.InsertObject(p, at.Offset, new DrawingObject { Raw = raw }, TypingFormat(Document, p, at.Offset) with { NoProof = true, Style = null });
        // in lines of a fixed height only a strip of the picture would show
        if (DrawingFrame.Read(raw) is null or { Wrap: WrapKind.Inline } && Document.Styles.Resolve(p.Props).LineRule == LineRule.Exact) with = with.With(props: with.Props with { Line = 240,
            LineRule = LineRule.Auto });
        Apply(kind, Document.WithBlock(at.Story, at.Path, with), at.At(at.Offset + 1));
    }

    private DrawingObject? DrawingAt(DocPosition at) => Document.IsValid(at) ? Document.ParagraphAt(at).ObjectAtOffset(at.Offset) as DrawingObject : null;

    /// <summary>Size, place and wrapping of the drawing at a place; null when there is none or it is of the old kind (VML).</summary>
    public DrawingLayout? GetDrawing(DocPosition at) => DrawingAt(at) is { } o ? DrawingFrame.Read(o.Raw) : null;

    /// <summary>
    /// Resizes, crops, turns, wraps or moves (by its offsets) the drawing at a place. A box that follows the size of its text stops doing
    /// so when it is given another one in that direction: it would go back at once.
    /// </summary>
    public void SetDrawing(DocPosition at, DrawingLayout layout)
    {
        if (DrawingAt(at) is not { } o || DrawingFrame.Read(o.Raw) is not { } was) return;
        if (o.Boxes.Length == 1 && DrawingBody.Read(o, 0) is { Fits: true } text && Math.Abs(text.Vertical ? layout.Width - was.Width : layout.Height - was.Height) > 0.3) o = o.Rewritten(DrawingBody.Write(o, 0, text with { Fits = false }));
        SetObject(at, o.Rewritten(DrawingFrame.Write(o.Raw, layout)), EditKind.Image);
    }

    private void SetObject(DocPosition at, InlineObject with, EditKind kind)
    {
        var p = Document.ParagraphAt(at);
        Apply(kind, Document.WithBlock(at.Story, at.Path, p.With(objects: [.. p.Objects.Select(o => o.Offset == at.Offset ? new ObjectAt(o.Offset, with) : o)])), Selection);
    }

    /// <summary>
    /// Moves a drawing to another place in the text (its anchor, or itself when it stands in the line), with another frame if given.
    /// Returns where it is now. The caret goes behind it; <paramref name="keepSelection"/>: the selection stays at the text it is at.
    /// </summary>
    public DocPosition MoveDrawing(DocPosition from, DocPosition to, DrawingLayout? layout = null, bool keepSelection = false)
    {
        if (DrawingAt(from) is not { } o) return from;
        to = Document.Nearest(to);
        // a box cannot go into itself, nor into another one
        if (to.Story.Kind == StoryKind.TextBox && from.Story != to.Story) return from;
        if (from == to || (from.Path == to.Path && from.Story == to.Story && to.Offset == from.Offset + 1))
        {
            if (layout is not null) SetDrawing(from, layout);
            return from;
        }
        var place = to;
        Group(EditKind.Image, () =>
        {
            var p = Document.ParagraphAt(from);
            var props = p.PropsAt(from.Offset);
            var moving = o;
            var d = Document;
            if (from.Story != to.Story)
            {
                // links lead from the part the drawing stands in
                moving = o.Rewritten(new Import(this, d, d, Package, true).Links(o.Raw, d.Get(from.Story)!.Part, d.Get(to.Story)!.Part));
            }
            if (layout is not null) moving = moving.Rewritten(DrawingFrame.Write(moving.Raw, layout));
            d = d.WithBlock(from.Story, from.Path, ParaEdit.Remove(p, from.Offset, from.Offset + 1));
            if (from.Story == to.Story && from.Path == to.Path && to.Offset > from.Offset) place = to.At(to.Offset - 1);
            d = d.WithBlock(place.Story, place.Path, ParaEdit.InsertObject(d.ParagraphAt(place), place.Offset, moving, props));
            Apply(EditKind.Image, d, keepSelection ? new DocRange(Moved(Selection.Anchor), Moved(Selection.Focus)) : new DocRange(place.At(place.Offset + 1)));
        });
        return place;

        DocPosition Moved(DocPosition p)
        {
            if (p.Story == from.Story && p.Path == from.Path && p.Offset > from.Offset) p = p.At(p.Offset - 1);
            return p.Story == place.Story && p.Path == place.Path && p.Offset >= place.Offset ? p.At(p.Offset + 1) : p;
        }
    }

    /// <summary>
    /// Another picture in the same frame. <paramref name="keepSize"/>: exactly as large as before; else as wide, with its own
    /// proportions. Crop and rotation belong to the old picture and go when its size does.
    /// </summary>
    public void ReplaceImage(DocPosition at, ImageData image, bool keepSize = true)
    {
        if (DrawingAt(at) is not { } o || DrawingFrame.Read(o.Raw) is not { } layout) return;
        var (rel, svg, info) = AddImage(at.Story, image);
        if (DrawingFrame.WithPicture(o.Raw, rel, svg) is not { } raw) return;
        layout = layout with { Crop = default, Description = image.Description.Length > 0 ? image.Description : layout.Description };
        if (!keepSize) layout = layout with { Height = layout.Width * info.Points.Height / info.Points.Width, Rotation = 0 };
        SetObject(at, o.Rewritten(DrawingFrame.Write(raw, layout)), EditKind.Image);
    }

    // ───────────── equations ─────────────

    /// <summary>
    /// Puts an equation in place of the selection. <paramref name="omml"/>: an m:oMath element (prefix "m", declarations not needed);
    /// <paramref name="display"/>: on a line of its own.
    /// </summary>
    public DocPosition InsertEquation(string omml, bool display = false)
    {
        var place = Selection.Start;
        var math = Equation(omml, display);
        Group(EditKind.Equation, () =>
        {
            if (!Selection.IsEmpty) DeleteSelection();
            if (display && Document.ParagraphAt(Caret).Text.Length > 0)
            {
                if (Caret.Offset > 0) InsertParagraph();
                if (Document.ParagraphAt(Caret) is { Text.Length: > 0 })
                {
                    var at = Caret;
                    InsertParagraph();
                    Select(at);
                }
            }
            place = Caret;
            var p = Document.ParagraphAt(place);
            Apply(EditKind.Equation, Document.WithBlock(place.Story, place.Path, ParaEdit.InsertObject(p, place.Offset, math, TypingFormat(Document, p, place.Offset))), place.At(place.Offset + 1));
        });
        return place;
    }

    public void ReplaceEquation(DocPosition at, string omml)
    {
        if (Document.IsValid(at) && Document.ParagraphAt(at).ObjectAtOffset(at.Offset) is MathObject old) SetObject(at, Equation(omml, old.Display), EditKind.Equation);
    }

    private static MathObject Equation(string omml, bool display)
    {
        var e = Office.Xml.XmlParser.Parse(Fragment.Wrap(omml.Trim()));
        if (e.Children is not [{ Name: "m:oMath" or "m:oMathPara" } root]) throw new ArgumentException("Not an equation (m:oMath).");
        var raw = omml.Trim();
        if (root.Name == "m:oMath" && display) raw = "<m:oMathPara>" + raw + "</m:oMathPara>";
        return new MathObject { Raw = raw, Display = display || root.Name == "m:oMathPara" };
    }
}
