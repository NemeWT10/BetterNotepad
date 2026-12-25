using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.View.Input;
using BetterNotepad.Word.Wpf.View.Objects;
using BetterNotepad.Word.Wpf.View.Pages;

namespace BetterNotepad.Word.Wpf.View;

// Pictures, shapes, charts: selecting, moving, sizing, placing. While something is dragged the pages show a version of the document
// that exists only for the eye; letting go makes the one real change, so every action is one undo step.
public sealed partial class WordView
{
    private const double Reach = 7;

    /// <summary>The version shown while dragging, and where the dragged object is in it.</summary>
    private (WordDocument Document, DocPosition At)? _preview;
    private CropSession? _crop;

    /// <summary>The picture, shape, chart or equation that is selected (as the one selected character).</summary>
    internal (DocPosition At, InlineObject Object)? SelectedObject => CaretWalk.ObjectIn(Document, Editor.Selection);

    internal double SurfaceHeight => _surface.ActualHeight;
    internal PageSurface Surface => _surface;
    internal DocumentLayout? Shown => Layout;

    internal bool ScrollBy(double by)
    {
        var y = _surface.OffsetY;
        _surface.MoveTo(_surface.OffsetX, y + by);
        return y != _surface.OffsetY;
    }

    internal void SelectFromMouse(DocRange range, bool lineEnd) => Select(range, lineEnd);

    internal void SelectionDone()
    {
        if (_painter is not null) PaintFormat();
        RaiseState();
    }

    /// <summary>What text is at a place of the surface, staying in one text (body, header, note).</summary>
    internal HitResult? HitText(Point at, StoryId story)
    {
        if (Layout is not { } l) return null;
        var headers = Document.Outside(story).Kind is StoryKind.Header or StoryKind.Footer;
        var (page, p) = _surface.ToPage(at, headers ? _page : -1);
        if (page < 0 || page >= l.Pages.Count) return null;
        // a selection stays in the text it began in
        var hit = story.Kind != StoryKind.TextBox ? l.HitTest(page, p, ScopeOf(story), new BoxHits(0, Ignored: true)) : l.HitBox(page, p, story) ?? new HitResult { Kind = HitKind.None };
        if (hit.Kind == HitKind.None || hit.Position.Story != story) return null;
        _page = page;
        // the far half of an object counts as behind it
        if (hit is { Kind: HitKind.Object, Object: { } o, Line: { } line } && line.Paragraph.FromPage(p).X > o.Bounds.X + o.Bounds.Width / 2) return hit with { Position = hit.Position.At(o.Offset + 1) };
        return hit;
    }

    internal ObjectPlace? PlaceOf(DocPosition at) => Layout is { } l ? ObjectPlace.Find(l, at, _page) : null;

    private ObjectPlace? SelectedPlace
    {
        get
        {
            if (Layout is not { } l) return null;
            if (_preview is { } v && l.Document == v.Document) return ObjectPlace.Find(l, v.At, _page);
            return l.Document == Document && SelectedObject is { } o ? ObjectPlace.Find(l, o.At, _page) : null;
        }
    }

    /// <summary>The same for a command: one that comes right after an edit waits for the pages of that edit.</summary>
    private ObjectPlace? LocateObject()
    {
        _host.WaitForPages();
        return SelectedPlace ?? (Layout is { } l && l.Document == Document && ActiveObject is { } o ? ObjectPlace.Find(l, o.At, _page) : null);
    }

    internal double AngleOf(ObjectPlace o) => o.Turn + (o.Object is DrawingObject && LayoutOf(o.At) is { } d ? d.Rotation : 0);

    private (InlineObject Object, DrawingLayout? Layout) _known;

    /// <summary>Place and size of a drawing as in the file (kept per object: this is asked on every mouse move).</summary>
    internal DrawingLayout? LayoutOf(DocPosition at)
    {
        var d = _preview is { } v && v.At == at ? v.Document : Document;
        if (!d.IsValid(at) || d.ParagraphAt(at).ObjectAtOffset(at.Offset) is not DrawingObject o) return null;
        if (ReferenceEquals(_known.Object, o)) return _known.Layout;
        var layout = d == Document ? Editor.GetDrawing(at) : new DocumentEditor(d, Editor.Package).GetDrawing(at);
        _known = (o, layout);
        return layout;
    }

    // ───────────── preview ─────────────

    /// <summary>
    /// Shows the document as it would be after an operation. The operation runs on a throw-away editor; null = it is not possible.
    /// </summary>
    internal void Preview(Func<DocumentEditor, DocPosition?> change)
    {
        var scratch = new DocumentEditor(Document, Editor.Package);
        if (change(scratch) is not { } at) return;
        _preview = (scratch.Document, at);
        ShowDocument(scratch.Document);
    }

    internal bool IsPreviewing => _preview is not null;

    internal WordDocument? PreviewDocument => _preview?.Document;

    /// <summary>Back to the real document. <paramref name="show"/> = false when a real change follows at once.</summary>
    internal void EndPreview(bool show = true)
    {
        if (_preview is null) return;
        _preview = null;
        if (show) ShowDocument(Document);
    }

    // ───────────── drawing ─────────────

    internal List<Guide> Guides { get; } = [];
    /// <summary>The label next to a drag: text and the place it is centered on.</summary>
    internal (string Text, Point At)? Tip { get; set; }

    /// <summary>The page <see cref="Guides"/> belong to.</summary>
    internal int GuidePage { get; set; }

    private void PaintTop(DrawingContext dc)
    {
        var skin = PageSkin;
        var scale = TextScale.Of(this);
        PaintTableParts(dc, skin);
        if (_crop is { } crop)
        {
            crop.Paint(dc, skin);
            return;
        }
        if (Guides.Count > 0 && GuidePage < _surface.Stack.Count) Snapper.Draw(dc, Guides, p => _surface.ToSurface(GuidePage, p), skin);
        PaintBoxFrame(dc, skin);
        if (SelectedPlace is { } o && o.Page < _surface.Stack.Count)
        {
            var frame = _surface.ToSurface(o.Page, o.Bounds);
            var drawing = o.Object is DrawingObject;
            var turn = _turning ?? AngleOf(o);
            Handles.Draw(dc, frame, turn, drawing && CanEdit, drawing && CanEdit && CanRotate(o.Object), skin, _surface.Paper.IsDark ? skin.Surface : Brushes.White);
        }
        if (Tip is { } tip) Handles.DrawTip(dc, tip.Text, tip.At, _surface.RenderSize, skin, scale);
    }

    private static bool CanRotate(InlineObject o) => ObjectKinds.Of(o) is ObjectKind.Picture or ObjectKind.Shape;

    private double? _turning;

    internal void Turning(double? angle)
    {
        _turning = angle;
        _surface.RedrawTop();
    }

    /// <summary>"8.2 × 5.1 cm"</summary>
    internal string SizeText(double width, double height) => string.Format(Labels.Culture, "{0:0.0#} × {1:0.0#} cm", width / 72 * 2.54, height / 72 * 2.54);

    // ───────────── mouse ─────────────

    private Cursor? HoverObject(Point at)
    {
        if (_crop is { } crop) return crop.CursorAt(at);
        if (!CanEdit || SelectedPlace is not { Object: DrawingObject } o || o.Page >= _surface.Stack.Count) return null;
        var angle = AngleOf(o);
        var h = Handles.At(at, _surface.ToSurface(o.Page, o.Bounds), angle, CanRotate(o.Object));
        return h == Handle.None ? null : Handles.CursorOf(h, angle);
    }

    private bool PressObject(Point at, int clicks)
    {
        if (_crop is { } crop)
        {
            if (crop.Press(at) is { } cropping)
            {
                Begin(cropping);
                return true;
            }
            EndCrop(true);
            return true;
        }
        if (!CanEdit || SelectedPlace is not { Object: DrawingObject d } o || o.Page >= _surface.Stack.Count) return false;
        var h = Handles.At(at, _surface.ToSurface(o.Page, o.Bounds), AngleOf(o), CanRotate(d));
        if (h == Handle.None || LayoutOf(o.At) is not { } layout) return false;
        Begin(h == Handle.Rotate ? new TurnDrag(this, at, o, layout) : new SizeDrag(this, at, o, layout, h));
        return true;
    }

    private void PressDrawing(HitResult hit, int page, Point p, Point at, int clicks, ModifierKeys mods)
    {
        var position = hit.Object is { } o ? hit.Position.At(o.Offset) : hit.Position;
        var what = hit.Object?.Object ?? hit.Float?.Object;
        if (what is null) return;
        // an equation is written in where it stands, like text
        if (what is MathObject && CanEdit && clicks == 1 && mods == ModifierKeys.None && hit.Object is { } math)
        {
            _page = page;
            EditEquation(position, new Point(p.X - math.Bounds.X, p.Y - math.Bounds.Y));
            return;
        }
        if (clicks == 2)
        {
            if (what is MathObject) EditEquation(position);
            else if (ObjectKinds.Of(what) == ObjectKind.Picture) RunCommand("word.picture.edit");
            else if (ObjectKinds.Of(what) == ObjectKind.Chart) RunCommand("word.chart.data");
            else EditTextBox(position, at);
            return;
        }
        _page = page;
        Select(new DocRange(position, position.At(position.Offset + 1)));
        if (!CanEdit || what is not DrawingObject || LayoutOf(position) is not { } layout || PlaceOf(position) is not { } place) return;
        Begin(new MoveDrag(this, at, place, layout));
    }

    private bool _reanchoring;

    /// <summary>
    /// A freely placed picture keeps its place on its page. It hangs on a paragraph there; when typing pushed that paragraph to another
    /// page, the picture gets a new one on the page it was on.
    /// </summary>
    private void KeepFreeDrawings(DocumentLayout before, DocumentLayout after)
    {
        if (_reanchoring || !CanEdit || !after.Complete || after.Document != Document) return;
        List<(DocPosition At, int Page)>? lost = null;
        for (var i = 0; i < before.Pages.Count; i++)
            foreach (var f in before.Pages[i].Floats)
            {
                if (f.Anchor.Story.Kind != StoryKind.Body || LayoutKnown(f.Object) is not { YFrom: "page" }) continue;
                for (var k = 0; k < after.Pages.Count; k++)
                    foreach (var g in after.Pages[k].Floats)
                        if (ReferenceEquals(g.Object, f.Object) && k != i && i < after.Pages.Count) (lost ??= []).Add((g.Anchor, i));
            }
        if (lost is null) return;
        _reanchoring = true;
        try
        {
            // from the end, so earlier positions stay valid
            foreach (var (at, page) in lost.OrderByDescending(x => x.At))
                if (AnchorOn(after.Pages[page]) is { } to && to.Path != at.Path && Editor.GetDrawing(at) is { } layout) Editor.Amend(() => Editor.MoveDrawing(at, to, layout, keepSelection: true));
        }
        finally
        {
            _reanchoring = false;
        }

        DrawingLayout? LayoutKnown(DrawingObject d) => Freely.TryGetValue(d, out var known) ? known.Value : (Freely.GetValue(d, x => new(Read(x)))).Value;

        static DrawingLayout? Read(DrawingObject d) => d.Raw.Contains("relativeFrom=\"page\"", StringComparison.Ordinal) ? new DrawingLayout { Wrap = WrapKind.InFront, Width = 0, Height = 0, YFrom = "page" } : null;
    }

    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<DrawingObject, System.Runtime.CompilerServices.StrongBox<DrawingLayout?>> Freely = [];

    /// <summary>
    /// The paragraph a free picture of this page hangs on: the first one that begins here. Text added above pushes it down the page
    /// for as long as possible before it leaves.
    /// </summary>
    internal static DocPosition? AnchorOn(PageLayout page)
    {
        foreach (var p in page.Paragraphs)
            if (p is { HasStart: true, Repeated: false, Cell: null } && p.Story.Kind == StoryKind.Body) return p.At(0);
        return null;
    }

    // ───────────── a picture with its line ─────────────

    /// <summary>How many paragraphs a picture on a line of its own consists of: itself and its caption; 0 = it stands among other text.</summary>
    internal int BlockOf(DocPosition at)
    {
        if (Document.ParagraphAt(at).Text.AsSpan().Trim().Length != 1) return 0;
        var blocks = Document.Container(at.Story, at.Path.Container);
        return at.Path.Last + 1 < blocks.Count && blocks[at.Path.Last + 1] is Paragraph next && IsCaption(next) ? 2 : 1;
    }

    private bool IsCaption(Paragraph p) => p.Marks.Any(static m => m.Mark.FieldType == "SEQ") || Document.Styles.Get(p.Props.Style)?.Name.Equals("caption", StringComparison.OrdinalIgnoreCase) == true;

    /// <summary>The gap behind a paragraph: the start of the next one, or its end when none follows. A picture and its caption are not parted.</summary>
    internal DocPosition Behind(WordDocument d, DocPosition at)
    {
        var blocks = d.Container(at.Story, at.Path.Container);
        for (var i = at.Path.Last + 1; i < blocks.Count; i++)
        {
            if (blocks[i] is Table) break;
            if (blocks[i] is Paragraph p && !(IsCaption(p) && i == at.Path.Last + 1)) return new DocPosition(at.Story, at.Path.WithLast(i), 0);
        }
        return at.At(d.ParagraphAt(at).Text.Length);
    }

    /// <summary>Moves whole paragraphs (a picture and its caption) into a gap; gives the new place of the picture.</summary>
    internal DocPosition MoveBlock(DocumentEditor e, DocPosition from, int count, DocPosition to)
    {
        var start = from.At(0);
        var after = start with { Path = from.Path.WithLast(from.Path.Last + count) };
        // behind the last paragraph there is no gap yet
        if (to.Offset > 0 || !e.Document.IsValid(after))
        {
            var end = to.Offset > 0 ? to : e.Document.LastIn(from.Story, from.Path.Container);
            e.Select(end);
            e.InsertParagraph();
            e.FormatParagraphs(static _ => ParaProps.Empty);
            if (to.Offset > 0) to = to with { Path = to.Path.WithLast(to.Path.Last + 1), Offset = 0 };
        }
        e.Move(new DocRange(start, after), to);
        var now = e.Selection.Start;
        return now.At(from.Offset);
    }

    // ───────────── places in the text ─────────────

    /// <summary>Which of the bar's buttons describes the object now.</summary>
    internal ObjectSpot SpotOf(DocPosition at)
    {
        if (LayoutOf(at) is not { } l) return ObjectSpot.Other;
        switch (l.Wrap)
        {
            case WrapKind.Inline:
                var p = Document.ParagraphAt(at);
                return p.Text.AsSpan().Trim().Length == 1 && Document.Styles.Resolve(p.Props).Props.Align == ParaAlign.Center ? ObjectSpot.Center : ObjectSpot.Inline;
            case WrapKind.InFront: return ObjectSpot.Free;
            case WrapKind.Behind: return ObjectSpot.Behind;
            case WrapKind.Square or WrapKind.Tight or WrapKind.Through:
                if (l.XAlign == "left") return ObjectSpot.Left;
                if (l.XAlign == "right") return ObjectSpot.Right;
                // files of others say it with a distance: where it stands counts
                if (l.XAlign is not null || PlaceOf(at) is not { } o) return ObjectSpot.Other;
                var column = ColumnAt(o);
                return Math.Abs(o.Bounds.Left - column.Left) < 3 ? ObjectSpot.Left : Math.Abs(o.Bounds.Right - column.Right) < 3 ? ObjectSpot.Right : ObjectSpot.Other;
            default: return ObjectSpot.Other;
        }
    }

    /// <summary>Puts the selected object into one of the simple places.</summary>
    public void PlaceObject(ObjectSpot spot)
    {
        if (!Writable() || ActiveObject is not { Object: DrawingObject } o || LayoutOf(o.At) is not { } was || LocateObject() is not { } place) return;
        var inside = SelectedObject is null;
        Edit(() => Editor.Group(EditKind.Image, () =>
        {
            if (inside) Staying(() => Put(Editor, o.At, was, spot, place));
            else Put(Editor, o.At, was, spot, place);
        }));
    }

    /// <summary>The operations behind <see cref="PlaceObject"/>; gives the new place of the object.</summary>
    private DocPosition Put(DocumentEditor e, DocPosition at, DrawingLayout was, ObjectSpot spot, ObjectPlace place)
    {
        const double side = 9;
        switch (spot)
        {
            case ObjectSpot.Inline:
                // from a line of its own: the line loses its centering, nothing else moves
                if (was.Wrap == WrapKind.Inline)
                {
                    e.Select(at);
                    e.SetAlign(ParaAlign.Left);
                }
                else e.SetDrawing(at, new DrawingLayout { Wrap = WrapKind.Inline, Width = was.Width, Height = was.Height, Rotation = was.Rotation, Crop = was.Crop, Description = was.Description });
                break;
            case ObjectSpot.Center:
                at = OwnLine(e, at);
                e.SetDrawing(at, new DrawingLayout { Wrap = WrapKind.Inline, Width = was.Width, Height = was.Height, Rotation = was.Rotation, Crop = was.Crop, Description = was.Description });
                e.Select(at);
                e.SetAlign(ParaAlign.Center);
                break;
            case ObjectSpot.Left or ObjectSpot.Right:
                at = IntoText(e, at);
                e.SetDrawing(at, was with
                {
                    Wrap = WrapKind.Square, WrapSide = "bothSides", XFrom = "column", XAlign = spot == ObjectSpot.Left ? "left" : "right", X = 0, YFrom = "paragraph", YAlign = null, Y = 0,
                    DistanceLeft = side, DistanceRight = side, DistanceTop = 0, DistanceBottom = 0, AnchorLocked = false,
                });
                break;
            case ObjectSpot.Free or ObjectSpot.Behind:
                at = IntoText(e, at);
                e.SetDrawing(at, was with
                {
                    Wrap = spot == ObjectSpot.Free ? WrapKind.InFront : WrapKind.Behind, XFrom = "page", XAlign = null, X = place.Bounds.X, YFrom = "page", YAlign = null, Y = place.Bounds.Y, AnchorLocked = false,
                });
                if (Layout is { } l && place.Page < l.Pages.Count && AnchorOn(l.Pages[place.Page]) is { } to && to.Path != at.Path && at.Story.Kind == StoryKind.Body) at = e.MoveDrawing(at, to, e.GetDrawing(at));
                break;
        }
        e.Select(new DocRange(at, at.At(at.Offset + 1)));
        return at;
    }

    /// <summary>Gives an object that stands in or beside text a line of its own in front of that text; the text itself stays whole.</summary>
    private static DocPosition OwnLine(DocumentEditor e, DocPosition at)
    {
        if (e.Document.ParagraphAt(at).Text.AsSpan().Trim().Length == 1) return at;
        var place = new PictureSpot(at.At(0), true).Open(e);
        return e.MoveDrawing(at with { Path = at.Path.WithLast(at.Path.Last + 1) }, place);
    }

    /// <summary>
    /// A picture leaving the line of its own hangs on the text behind it (or in front), and the empty line goes: nothing is left where it
    /// was. With a caption below, the line stays.
    /// </summary>
    private DocPosition IntoText(DocumentEditor e, DocPosition at)
    {
        var d = e.Document;
        var own = d.ParagraphAt(at);
        if (own.Text.AsSpan().Trim().Length != 1 || own.Section is not null) return at;
        var blocks = d.Container(at.Story, at.Path.Container);
        var i = at.Path.Last;
        if (i + 1 < blocks.Count && blocks[i + 1] is Paragraph { Text.Length: > 0 } next && !IsCaption(next))
        {
            e.MoveDrawing(at, new DocPosition(at.Story, at.Path.WithLast(i + 1), 0));
            e.Delete(new DocRange(at.At(0), new DocPosition(at.Story, at.Path.WithLast(i + 1), 0)), EditKind.Image);
            return at.At(0);
        }
        if (i > 0 && i == blocks.Count - 1 && blocks[i - 1] is Paragraph { Text.Length: > 0 } last)
        {
            var end = new DocPosition(at.Story, at.Path.WithLast(i - 1), last.Text.Length);
            at = e.MoveDrawing(at, end.At(0));
            e.Delete(new DocRange(end.At(end.Offset + 1), new DocPosition(at.Story, at.Path.WithLast(i), e.Document.ParagraphAt(new DocPosition(at.Story, at.Path.WithLast(i), 0)).Text.Length)), EditKind.Image);
        }
        return at;
    }

    /// <summary>Makes the selected object as wide as a part of the text column (0.5 = half), keeping its proportions.</summary>
    public void SizeObject(double part)
    {
        if (LocateObject() is not { } o || LayoutOf(o.At) is not { Width: > 0 } l) return;
        var width = ColumnAt(o).Width * part;
        ChangeObject(l with { Width = width, Height = l.Height * width / l.Width });
    }

    /// <summary>Changes the selected object in one step.</summary>
    internal void ChangeObject(DrawingLayout layout)
    {
        if (!Writable() || ActiveObject is not { } o) return;
        Edit(() => Editor.SetDrawing(o.At, layout));
    }

    /// <summary>The column (or cell) an object stands in, in points of its page.</summary>
    internal Rect ColumnAt(ObjectPlace o)
    {
        if (Layout is not { } l || o.Page >= l.Pages.Count) return new Rect(0, 0, 450, 700);
        var page = l.Pages[o.Page];
        if (l.Find(o.At, false, o.Page) is { } line && line.Page == o.Page) return new Rect(line.Line.Paragraph.ColumnLeft, page.Body.Top, line.Line.Paragraph.ColumnWidth, page.Body.Height);
        return page.Columns.Count > 0 ? page.Columns[0] : page.Body;
    }
}
