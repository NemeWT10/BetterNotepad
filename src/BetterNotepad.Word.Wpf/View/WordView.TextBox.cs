using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.View.Objects;

namespace BetterNotepad.Word.Wpf.View;

// Text boxes and shapes with text. Their text is a text of the document like a header or a note: the caret stands in it, and every
// command, undo step and search works there as anywhere else. Here is only what belongs to the box around the text.
public sealed partial class WordView
{
    /// <summary>The caret is in the text of a box.</summary>
    internal bool InBox => Editor.Caret.Story.Kind == StoryKind.TextBox;

    /// <summary>The box the caret is in: the drawing it belongs to, and which of the drawing's boxes it is.</summary>
    private (DocPosition At, DrawingObject Drawing, int Box)? BoxHere => InBox ? Document.BoxOf(Editor.Caret.Story) : null;

    /// <summary>What the commands for objects work on: the selected object, or the box that is being written in.</summary>
    private (DocPosition At, InlineObject Object)? ActiveObject => SelectedObject ?? (BoxHere is { } b ? (b.At, b.Drawing) : null);

    /// <summary>What a click on a box means: its edge is the box, its inside the text.</summary>
    private BoxHits Boxes => new(5 / Math.Max(0.1, _surface.Scale), InBox ? Editor.Caret.Story : null);

    /// <summary>The body, header or note the caret is in, also when it stands in a box there.</summary>
    private StoryKind Around => Document.Outside(Editor.Caret.Story).Kind;

    private bool InHeader => Around is StoryKind.Header or StoryKind.Footer;

    /// <summary>
    /// Puts the caret into the text of a box or shape: where the click was, else behind the text. False when there is no place for text
    /// (lines, pictures, charts).
    /// </summary>
    internal bool EditTextBox(DocPosition at, Point? click = null)
    {
        if (!Document.IsValid(at) || Document.ParagraphAt(at).ObjectAtOffset(at.Offset) is not DrawingObject { Boxes.Length: > 0 } d) return false;
        if (click is { } point && Layout is { } l && l.Document == Document)
        {
            var (page, p) = _surface.ToPage(point);
            if (page >= 0 && page < l.Pages.Count)
                // in a group the shape under the pointer is meant
                foreach (var b in l.Pages[page].Boxes.Reverse())
                    if (b.Host == at && b.Takes(p, 0, active: true) && l.HitBox(page, p, b.Story) is { } hit)
                    {
                        _page = page;
                        Select(new DocRange(hit.Position), hit.LineEnd);
                        return true;
                    }
        }
        if (d.Boxes.Length > 1 && click is not null) return false; // beside the shapes of a group
        var first = Math.Max(0, Enumerable.Range(0, d.Boxes.Length).FirstOrDefault(d.HasText, 0));
        Select(new DocRange(Document.End(StoryId.TextBox(d.Id, first))));
        FollowCaret();
        return true;
    }

    /// <summary>From the text of a box to the box itself.</summary>
    private bool LeaveBox()
    {
        if (BoxHere is not { } b) return false;
        Select(new DocRange(b.At, b.At.At(b.At.Offset + 1)));
        return true;
    }

    /// <summary>The caret goes out of the box to its place in the text: for what cannot stand in a box.</summary>
    private void OutOfBox()
    {
        if (InBox) Editor.Select(Document.Outside(Editor.Caret));
    }

    /// <summary>Tab with a selected object: to the next one that lies beside the text, or the next shape.</summary>
    private bool NextObject(bool back)
    {
        if (SelectedObject is not { Object: DrawingObject } now) return false;
        var story = now.At.Story;
        var all = Document.Paragraphs(story).SelectMany(static x => x.Paragraph.Objects.Select(o => (x.Path, o.Offset, o.Object))).Where(static x => x.Object is DrawingObject g && (DrawingPlace.Of(g) is { Inline: false } || ObjectKinds.Of(g) == ObjectKind.Shape))
            .Select(x => new DocPosition(story, x.Path, x.Offset)).ToList();
        var i = all.IndexOf(now.At);
        // a picture in the line of the text is a letter: Tab goes behind it
        if (i < 0) return false;
        if (all.Count > 1) GoTo(new DocRange(all[(i + (back ? -1 : 1) + all.Count) % all.Count], all[(i + (back ? -1 : 1) + all.Count) % all.Count].At(all[(i + (back ? -1 : 1) + all.Count) % all.Count].Offset + 1)));
        return true;
    }

    // ───────────── drawing ─────────────

    /// <summary>
    /// A dashed frame around the box that is written in: the solid one with handles means that the box itself is selected.
    /// </summary>
    private void PaintBoxFrame(DrawingContext dc, Skin skin)
    {
        if (!InBox || Layout is not { } l || l.Document != Document) return;
        var pen = new Pen(skin.Accent, 1.25) { DashStyle = new DashStyle([4, 3], 0), DashCap = PenLineCap.Flat };
        pen.Freeze();
        var story = Editor.Caret.Story;
        var (first, last) = _surface.Visible;
        for (var i = Math.Max(0, first); i <= last && i < l.Pages.Count && i < _surface.Stack.Count; i++)
        {
            // a header shows on every page, but is written in on one
            if (InHeader && i != _page) continue;
            foreach (var b in l.Pages[i].Boxes)
            {
                if (b.Story != story) continue;
                // a little outside, so that it does not melt into the outline of the box
                var room = b.Room;
                room.Inflate(3 / _surface.Scale, 3 / _surface.Scale);
                Point[] corners = [.. new[] { room.TopLeft, room.TopRight, room.BottomRight, room.BottomLeft }.Select(p => _surface.ToSurface(i, b.Shape.Transform(p)))];
                foreach (var p in new[] { Handles.Edge(skin, _surface.Paper.Paper, 1.25), pen })
                    for (var k = 0; k < 4; k++) dc.DrawLine(p, corners[k], corners[(k + 1) % 4]);
            }
        }
    }

    /// <summary>Draws in the measures of a paragraph: turned text in its own direction, text of a box only where it can be seen.</summary>
    private static void In(DrawingContext dc, ParagraphBox box, Action draw)
    {
        if (box.Map is { } m) dc.PushTransform(new MatrixTransform(m));
        if (box.Cut is { } cut) dc.PushClip(new RectangleGeometry(cut));
        draw();
        if (box.Cut is not null) dc.Pop();
        if (box.Map is not null) dc.Pop();
    }

    // ───────────── size ─────────────

    private bool _fitting;

    /// <summary>
    /// A box that grows with its text is drawn in the right size at once; here the file learns of it. It belongs to the step that
    /// changed the text, and boxes nobody touched stay as they are.
    /// </summary>
    private void KeepBoxSizes(DocumentLayout l)
    {
        // a document that was just saved stays saved: the next step takes care of it, and Word looks for itself
        if (_fitting || !CanEdit || !Editor.CanUndo || !Editor.IsModified || !l.Complete || l.Document != Document || _preview is not null) return;
        List<(DocPosition At, Size Size)>? changed = null;
        foreach (var page in l.Pages)
        {
            foreach (var f in page.Floats) Look(f.Anchor, f.Object, f.Piece);
            foreach (var p in page.Paragraphs)
                if (!p.Repeated && !p.Paragraph.Source.Exists && Array.Exists(p.Paragraph.Objects, static o => o.Object is DrawingObject))
                    foreach (var line in p.Lines)
                        foreach (var o in line.Objects())
                            if (o.Object is DrawingObject g) Look(p.At(o.Offset), g, o.Piece);
        }
        if (changed is null) return;
        _fitting = true;
        try
        {
            Editor.Amend(() =>
            {
                foreach (var (at, size) in changed) Editor.FitDrawing(at, size.Width, size.Height);
            });
        }
        finally
        {
            _fitting = false;
        }

        void Look(DocPosition at, DrawingObject g, IPiece piece)
        {
            if (piece is not IGrowingPiece { FitHeight: not null } and not IGrowingPiece { FitWidth: not null } || DrawingPlace.Of(g) is not { } place || Document.ParagraphAt(at).Source.Exists) return;
            // measures of other programs may be a hair different: only what was written changes them
            var least = g.IsTextChanged ? 0.05 : 1.5;
            if (Math.Abs(piece.Width - place.Width) < least && Math.Abs(piece.Height - place.Height) < least) return;
            if (changed is null || !changed.Exists(c => c.At == at)) (changed ??= []).Add((at, new Size(piece.Width, piece.Height)));
        }
    }

    // ───────────── options ─────────────

    private BoxTextOptions? TextOptionsHere => ActiveObject is { Object: DrawingObject } o ? Editor.GetTextOptions(o.At, BoxHere is { } b && b.At == o.At ? b.Box : 0) : null;

    private void ChangeText(Func<BoxTextOptions, BoxTextOptions> change)
    {
        if (ActiveObject is { Object: DrawingObject } o) Editor.SetTextOptions(o.At, BoxHere is { } b && b.At == o.At ? b.Box : null, change);
    }

    private void ConnectBoxes(RibbonCommands c)
    {
        bool Any() => TextOptionsHere is not null;
        Open("word.object.text", () => { if (SelectedObject is { Object: DrawingObject } o && EditTextBox(o.At)) FocusDocument(); }, () => SelectedObject is { Object: DrawingObject { Boxes.Length: > 0 } });
        Set<string>("word.object.text.direction.set", v => ChangeText(o => o with { Direction = v }), () => TextOptionsHere?.Direction, Any);
        Set<string>("word.object.text.align.set", v => ChangeText(o => o with { Anchor = v }), () => TextOptionsHere?.Anchor, Any);
        Switch("word.object.text.fit", () => ChangeText(o => o with { Fits = !o.Fits }), () => TextOptionsHere?.Fits == true, Any);
        Open("word.object.text.margins", OpenTextMargins, Any);
    }

    private void OpenTextMargins()
    {
        if (TextOptionsHere is not { } o) return;
        FormNumber Cm(string key, double points) => new(key, Labels["textmargins." + key], points, RibbonUnit.Centimeters, 0, 20);
        OpenForm(new FormSpec(Labels["textmargins.title"], [Cm("left", o.Left), Cm("right", o.Right), Cm("top", o.Top), Cm("bottom", o.Bottom)], Labels["ok"],
            v => Edit(() => ChangeText(x => x with { Left = (double)v["left"], Right = (double)v["right"], Top = (double)v["top"], Bottom = (double)v["bottom"] }))));
    }
}
