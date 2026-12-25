using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View.Objects;

namespace BetterNotepad.Slides.Wpf.View;

// Pictures, films and sounds: from files, the clipboard or dropped where the marker shows; cropping, replacing, making the file smaller.
public sealed partial class SlidesView
{
    private CropFrame? _crop;
    private Rect? _dropMark;

    // ───────────── putting in ─────────────

    /// <summary>A prepared picture as the editor takes it: a format PowerPoint knows, whole and in proportion.</summary>
    private ImageData? Prepare(byte[] bytes, string name)
    {
        // an SVG stays sharp; older programs show the PNG the app draws of it
        if (IsSvg(bytes)) return _drawings.TryGetValue(bytes, out var made) && made.Value is { } drawn ? new ImageData(drawn.Png, ".png") { Svg = bytes, Size = (drawn.Width, drawn.Height), Name = System.IO.Path.GetFileNameWithoutExtension(name) } : null;
        return PictureFile.Prepare(bytes) is { } p ? new ImageData(p.Bytes, p.Extension) { Size = (p.Width, p.Height), Name = System.IO.Path.GetFileNameWithoutExtension(name) } : null;
    }

    /// <summary>What was drawn of SVG files, for as long as somebody holds their bytes.</summary>
    private readonly System.Runtime.CompilerServices.ConditionalWeakTable<byte[], System.Runtime.CompilerServices.StrongBox<(byte[] Png, double Width, double Height)?>> _drawings = [];

    /// <summary>
    /// Goes on when the SVG files among some pictures are drawn, which takes a moment; without any at once. Meanwhile the user may go on working:
    /// what comes then belongs to the slide it was meant for.
    /// </summary>
    private async void WhenDrawn(IReadOnlyList<PickedFile> files, Action then)
    {
        if (_services.DrawSvg is { } draw && files.Where(static f => IsSvg(f.Bytes)).ToList() is { Count: > 0 } drawings)
        {
            var page = Front?.Part;
            var shapes = Editor.Selection.Shapes;
            foreach (var f in drawings)
            {
                (byte[], double, double)? drawn = null;
                try
                {
                    drawn = await draw(f.Bytes);
                }
                catch (Exception ex)
                {
                    OperationFailed?.Invoke(ex); // the same as a file that is no drawing
                }
                if (_disposed || page is null || Document.Page(page) is not { } there) return;
                _drawings.AddOrUpdate(f.Bytes, new(drawn));
                if (ReferenceEquals(f, drawings[^1]) && (Front?.Part != page || !Editor.Selection.Shapes.SequenceEqual(shapes)))
                {
                    Editor.SelectPage(page);
                    if (shapes.All(id => there.Find(id) is not null)) Editor.SelectShapes([.. shapes]);
                }
            }
        }
        then();
    }

    private static bool IsSvg(byte[] b) => System.Text.Encoding.UTF8.GetString(b, 0, Math.Min(b.Length, 600)).Contains("<svg", StringComparison.OrdinalIgnoreCase);

    /// <summary>Puts pictures on the slide: into an empty placeholder when one is selected or free, else where they were dropped or in the middle.</summary>
    /// <param name="at">The middle of the first one, points of the slide.</param>
    internal void InsertPictures(IReadOnlyList<PickedFile> files, Point? at = null)
    {
        if (files.Count == 0 || !Writable()) return;
        WhenDrawn(files, () => PutPictures(files, at));
    }

    private void PutPictures(IReadOnlyList<PickedFile> files, Point? at)
    {
        var bad = 0;
        Edit(() => Editor.Group(SlideEditKind.Picture, () =>
        {
            var size = _surface.Geometry.Page;
            var placed = 0;
            foreach (var f in files)
            {
                if (Prepare(f.Bytes, f.Name) is not { } image)
                {
                    bad++;
                    continue;
                }
                var (w, h) = InSlide(image.Size, at is null ? size : new Size(size.Width * 0.6, size.Height * 0.6));
                if (_options.ShrinkPictures) image = Smaller(image, w);
                // without a place the editor decides: an empty placeholder, or the middle; more than one lie a little apart
                ShapeBox? box = at is { } p ? BoxOf(new Rect(p.X - w / 2 + placed * 12, p.Y - h / 2 + placed * 12, w, h)) : placed > 0 ? BoxOf(new Rect((size.Width - w) / 2 + placed * 12, (size.Height - h) / 2 + placed * 12, w, h)) : null;
                if (box is null && OnlyShape is not { Placeholder: not null } && FreePlaceholder("pic") is { } free) SelectShapes([free]);
                Editor.AddPicture(image, box);
                placed++;
            }
        }));
        if (bad > 0) _services.Notify(Labels["picture.bad"], true);
    }

    /// <summary>In its own size, at most as large as there is room, in proportion.</summary>
    private static (double Width, double Height) InSlide((double Width, double Height) own, Size room)
    {
        var k = Math.Min(1, Math.Min(room.Width / Math.Max(1, own.Width), room.Height / Math.Max(1, own.Height)));
        return (own.Width * k, own.Height * k);
    }

    private static ImageData Smaller(ImageData image, double shownWidth) =>
        PictureFile.Prepare(image.Bytes)?.Shrunk(shownWidth) is { } s && s.Bytes.Length < image.Bytes.Length ? image with { Bytes = s.Bytes, Extension = s.Extension } : image;

    /// <summary>An empty placeholder of the slide something of this kind can go into.</summary>
    private int? FreePlaceholder(string kind) => Front is Slide page
        ? page.Shapes.OfType<AutoShape>().FirstOrDefault(s => s is { Placeholder: { IsFooter: false, IsTitle: false } p, Text: null or { IsEmpty: true } } && (p.Type == kind || p.Type is "obj" && kind != "body"))?.Id : null;

    private void InsertMedia(bool video)
    {
        if (!Writable() || _services.PickMedia(video) is not { } f) return;
        var extension = System.IO.Path.GetExtension(f.Name).ToLowerInvariant();
        var poster = MediaPoster.Make(video);
        Edit(() => Editor.AddMedia(new MediaData(f.Bytes, extension, video, poster) { Length = MediaLength.Of(f.Bytes, extension), Name = System.IO.Path.GetFileNameWithoutExtension(f.Name) }));
        // what cannot be played elsewhere is said now, not in front of the audience
        if (extension is not (".mp4" or ".m4v" or ".mp3" or ".m4a" or ".wav")) _services.Notify(Labels.Format("media.unusual", extension.TrimStart('.').ToUpperInvariant()), true);
    }

    // ───────────── dropping ─────────────

    private void OnDragAbove(DragEventArgs e)
    {
        e.Handled = true;
        e.Effects = CanEdit && CanDrop(e.Data) ? DragDropEffects.Copy : DragDropEffects.None;
        if (e.Effects == DragDropEffects.None)
        {
            EndDropMark();
            return;
        }
        MarkDrop(ToPage(e.GetPosition(_surface)));
    }

    private static bool CanDrop(IDataObject d) => d.GetDataPresent(DataFormats.FileDrop) || d.GetDataPresent(DataFormats.Bitmap) || d.GetDataPresent(DataFormats.UnicodeText) || d.GetDataPresent(DataFormats.Html);

    /// <summary>The marker: where the middle of what is dropped will be.</summary>
    internal void MarkDrop(Point page)
    {
        var snap = GuidesWithout([]).Point(page, 8 / _surface.Geometry.Scale);
        page += snap.By;
        Snapped = snap;
        _dropMark = new Rect(page.X, page.Y, 0, 0);
        _surface.RedrawTop();
    }

    private void EndDropMark()
    {
        if (_dropMark is null) return;
        _dropMark = null;
        Snapped = Snap.None;
        _surface.RedrawTop();
    }

    private void PaintDropMark(DrawingContext dc, Office.Wpf.Controls.Skin skin)
    {
        if (_dropMark is not { } m) return;
        var p = _surface.Geometry.ToView(m.TopLeft);
        foreach (var pen in new[] { Handles.Edge(skin, Brushes.White, 2), skin.Pen(skin.Accent, 2) })
        {
            dc.DrawEllipse(skin.AccentSoft, pen, p, 15, 15);
            dc.DrawLine(pen, p - new Vector(6, 0), p + new Vector(6, 0));
            dc.DrawLine(pen, p - new Vector(0, 6), p + new Vector(0, 6));
        }
    }

    private void OnDropped(DragEventArgs e)
    {
        e.Handled = true;
        var at = _dropMark is { } m ? m.TopLeft : ToPage(e.GetPosition(_surface));
        EndDropMark();
        if (CanEdit) DropAt(e.Data, at);
        _surface.Focus();
    }

    /// <summary>Puts dropped things where the marker was.</summary>
    internal void DropAt(IDataObject data, Point at)
    {
        if (data.GetData(DataFormats.FileDrop) is string[] files)
        {
            var pictures = new List<PickedFile>();
            foreach (var f in files.Where(System.IO.File.Exists).Take(50))
                if (PictureNames.Contains(System.IO.Path.GetExtension(f).ToLowerInvariant())) pictures.Add(new PickedFile(f, System.IO.File.ReadAllBytes(f)));
            if (pictures.Count == 0) _services.Notify(Labels["picture.bad"], true);
            else InsertPictures(pictures, at);
            return;
        }
        PasteFrom(data, SlidePaste.Usual, at);
    }

    private static readonly HashSet<string> PictureNames = [".png", ".jpg", ".jpeg", ".jfif", ".gif", ".bmp", ".tif", ".tiff", ".webp", ".heic", ".ico", ".svg", ".emf", ".wmf"];

    // ───────────── cropping ─────────────

    private PictureShape? PictureHere => OnlyShape as PictureShape;

    /// <summary>The stored bytes of a picture.</summary>
    private byte[]? BytesOf(PictureShape s) => Front is { } page && s.ImageRelId is { } id && Editor.Package.RelById(page.Part, id) is { External: false } rel && Editor.Package.Exists(rel.Target) ? Editor.Package.ReadBytes(rel.Target) : null;

    private void StartCrop()
    {
        if (_crop is not null)
        {
            FinishCrop(true);
            return;
        }
        if (PictureHere is not { } s || FrameOf(s.Id) is not { } f || !Writable()) return;
        if (BytesOf(s) is not { } bytes || PictureFile.Decode(bytes, 1600) is not { } picture)
        {
            _services.Notify(Labels["picture.noCrop"], false);
            return;
        }
        _crop = new CropFrame(this, s.Id, f, s.Crop, picture);
        _surface.RedrawTop();
        RaiseState();
    }

    internal bool IsCropping => _crop is not null;

    private void FinishCrop(bool keep)
    {
        if (_crop is not { } c) return;
        _crop = null;
        if (keep && c.HasChanged && c.Result is var r) Edit(() => Editor.CropPicture(c.Shape, r.Left, r.Top, r.Right, r.Bottom, r.Frame.ToBox()));
        _surface.RedrawTop();
        RaiseState();
    }

    /// <summary>The largest part with these proportions, from the middle of what is seen now.</summary>
    private void CropToRatio(double ratio)
    {
        if (PictureHere is not { } s || FrameOf(s.Id) is not { } f || ratio <= 0 || !Writable()) return;
        double w = Math.Min(f.Width, f.Height * ratio), h = w / ratio;
        CropTo(s, f, (f.Width - w) / 2, (f.Height - h) / 2, w, h);
    }

    /// <summary>Cuts to a part of what is seen: measures of the frame.</summary>
    private void CropTo(PictureShape s, ShapeFrame f, double x, double y, double w, double h)
    {
        var c = s.Crop;
        double allW = f.Width / Math.Max(0.01, 1 - c.Left - c.Right), allH = f.Height / Math.Max(0.01, 1 - c.Top - c.Bottom);
        var m = f.ToPage.Transform(new Point(x + w / 2, y + h / 2));
        var now = f with { X = m.X - w / 2, Y = m.Y - h / 2, Width = w, Height = h };
        Edit(() => Editor.CropPicture(s.Id, c.Left + x / allW, c.Top + y / allH, c.Right + (f.Width - x - w) / allW, c.Bottom + (f.Height - y - h) / allH, now.ToBox()));
    }

    /// <summary>The picture fills its frame (cut off where it has other proportions), or lies whole inside it.</summary>
    private void CropToFrame(bool fill)
    {
        if (PictureHere is not { } s || FrameOf(s.Id) is not { Width: > 0, Height: > 0 } f || BytesOf(s) is not { } bytes || PictureFile.Prepare(bytes) is not { Width: > 0, Height: > 0 } p || !Writable()) return;
        double own = p.Width / p.Height, frame = f.Width / f.Height;
        // the share of the picture that is seen in each direction; more than 1 = empty space beside it
        double w = own > frame == fill ? frame / own : 1, h = own > frame == fill ? 1 : own / frame;
        Edit(() => Editor.CropPicture(s.Id, (1 - w) / 2, (1 - h) / 2, (1 - w) / 2, (1 - h) / 2, f.ToBox()));
    }

    // ───────────── replacing, editing ─────────────

    private void ReplacePicture(PickedFile? file)
    {
        if (file is null || PictureHere is null || !Writable()) return;
        WhenDrawn([file], () =>
        {
            if (Prepare(file.Bytes, file.Name) is not { } image) _services.Notify(Labels["picture.bad"], true);
            else if (PictureHere is { } s) Edit(() => Editor.ReplacePicture(s.Id, image));
        });
    }

    private async void EditPicture()
    {
        if (PictureHere is not { } s || _services.EditPicture is not { } edit || BytesOf(s) is not { } bytes || !Writable()) return;
        var part = Front?.Part;
        if (await edit(bytes) is not { } done || _disposed || Front?.Part != part || Front?.Find(s.Id) is not PictureShape || Prepare(done, s.Name) is not { } image) return;
        Edit(() => Editor.ReplacePicture(s.Id, image));
    }

    /// <summary>The slide or the selected shapes as a PNG file.</summary>
    private void SaveAsPicture(bool selection)
    {
        if (Front is not { } page || _scene is null) return;
        const double k = 2;
        var scene = _services.Renderer.Create(Document, page, new SceneOptions(SceneUse.Print) { PixelsPerPoint = k, DecodeInPlace = true });
        var name = selection && OnlyShape is { } s ? s.Name : Labels.Format("export.name", FrontIndex >= 0 ? Document.NumberOf(FrontIndex) : 1);
        _services.SavePicture(name + ".png", PictureOf(scene, selection ? SelectedIds : null, k));
    }

    /// <summary>Draws a scene, or only some of its shapes, into a PNG.</summary>
    internal static byte[] PictureOf(ISlideScene scene, IReadOnlyList<int>? only, double k)
    {
        var area = only is null ? new Rect(0, 0, scene.Width, scene.Height) : only.Select(scene.Find).OfType<IShapePiece>().Aggregate(Rect.Empty, static (r, p) => Rect.Union(r, p.Bounds));
        if (area.IsEmpty) return [];
        var v = new DrawingVisual();
        using (var dc = v.RenderOpen())
        {
            dc.PushTransform(new ScaleTransform(k, k));
            dc.PushTransform(new TranslateTransform(-area.X, -area.Y));
            if (only is null)
            {
                dc.DrawRectangle(Brushes.White, null, area);
                scene.Draw(dc);
            }
            else
                foreach (var p in only.Select(scene.Find).OfType<IShapePiece>())
                {
                    dc.PushTransform(new MatrixTransform(p.ToPage));
                    p.Draw(dc);
                    dc.Pop();
                }
        }
        var b = new RenderTargetBitmap(Math.Clamp((int)Math.Ceiling(area.Width * k), 1, 8000), Math.Clamp((int)Math.Ceiling(area.Height * k), 1, 8000), 96, 96, PixelFormats.Pbgra32);
        b.Render(v);
        return PictureFile.Png(b);
    }
}
