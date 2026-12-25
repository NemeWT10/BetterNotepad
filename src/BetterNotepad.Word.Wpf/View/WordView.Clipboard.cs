using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;
using Grid = System.Windows.Controls.Grid;
using BetterNotepad.Word.Wpf.View.Clipboard;
using BetterNotepad.Word.Wpf.View.Input;
using BetterNotepad.Word.Wpf.View.Objects;
using BetterNotepad.Word.Wpf.View.Parts;

namespace BetterNotepad.Word.Wpf.View;

/// <summary>How the text just pasted should look.</summary>
public enum PasteLook { Keep, Match, TextOnly }

// Clipboard, drag and drop, putting pictures in.
public sealed partial class WordView
{
    private const string FragmentFormat = "BetterNotepad.Word.Fragment";
    private static readonly string[] PictureTypes = [".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp", ".emf", ".wmf", ".heic", ".ico"];

    private Border? _pasteChip;
    /// <summary>What the last paste gave and where it ended, while its look can still be changed.</summary>
    private (WordDocument After, DocPosition End)? _pasted;
    /// <summary>The place dragged text or files would go to.</summary>
    private (int Page, Rect Bounds, LineBox Line)? _dropCaret;
    private bool _draggingOut;

    // ───────────── copy ─────────────

    public void Copy()
    {
        if (Editor.Selection.IsEmpty) return;
        _services.SetClipboard(MakeData());
    }

    public void Cut()
    {
        if (Editor.Selection.IsEmpty) return;
        _services.SetClipboard(MakeData());
        if (Writable()) Edit(() => Editor.DeleteSelection(EditKind.Cut));
    }

    /// <summary>HTML up to this length is offered as RTF as well: a few milliseconds.</summary>
    private const int MostForRtf = 300_000;

    /// <summary>The selection in every format others understand.</summary>
    private DataObject MakeData()
    {
        var data = new DataObject();
        data.SetData(FragmentFormat, new MemoryStream(Editor.Copy().ToBytes()));
        var html = Editor.ToHtml();
        data.SetData(DataFormats.Html, HtmlFormat(html));
        // WordPad and other old programs know only this one; of a very long text they get the letters
        if (html.Length <= MostForRtf) data.SetData(DataFormats.Rtf, ClipWriter.Rtf(HtmlClip.Read(html)));
        if (SelectedObject is { Object: DrawingObject d } o)
        {
            if (PictureOf(o.At, d) is { } p) data.SetImage(p);
        }
        else if (SelectedObject is { Object: MathObject m }) PutMath(data, m.Raw);
        else data.SetText(PlainSelection());
        return data;
    }

    private string PlainSelection()
    {
        var text = Editor.ToPlainText().Replace("\r\n", "\n", StringComparison.Ordinal).Replace("\n", "\r\n", StringComparison.Ordinal);
        // the end of the last paragraph was not selected: no line end either
        return Editor.Selection.End.Offset > 0 && text.EndsWith("\r\n", StringComparison.Ordinal) ? text[..^2] : text;
    }

    /// <summary>An equation for others: OMML for our own editor, HTML the way Word writes it (its equation in a comment only Word reads), text.</summary>
    internal static void PutMath(DataObject data, string omml)
    {
        var equation = OmmlReader.Read(omml);
        var text = LinearWriter.Write(equation);
        data.SetData(MathEditorBox.ClipboardFormat, OmmlWriter.Write(equation, declareNamespaces: true));
        data.SetText(text);
        data.SetData(DataFormats.Html, HtmlFormat("<!--[if gte msEquation 12]>" + OmmlWriter.Write(equation) + "<![endif]--><![if !msEquation]><i>" + System.Net.WebUtility.HtmlEncode(text) + "</i><![endif]>",
            "<html xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:w=\"urn:schemas-microsoft-com:office:word\" xmlns:m=\"http://schemas.microsoft.com/office/2004/12/omml\" xmlns=\"http://www.w3.org/TR/REC-html40\"><head><meta charset=\"utf-8\"><meta name=\"ProgId\" content=\"Word.Document\"><meta name=\"Generator\" content=\"Microsoft Word 15\"></head><body>"));
    }

    /// <summary>The clipboard of the equation editor: through the app like everything else, with the formats Word takes.</summary>
    private sealed class MathClipboard(WordView view) : IMathClipboard
    {
        public (string? Omml, string? Text) Read() => view._services.GetClipboard() is { } d ? (d.GetData(MathEditorBox.ClipboardFormat) as string, d.GetData(DataFormats.UnicodeText) as string) : (null, null);

        public void Write(string omml, string text)
        {
            var data = new DataObject();
            PutMath(data, omml);
            view._services.SetClipboard(data);
        }
    }

    /// <summary>HTML with the header the clipboard format wants: places counted in bytes.</summary>
    internal static string HtmlFormat(string fragment, string page = "<html><head><meta charset=\"utf-8\"></head><body>")
    {
        const string head = "Version:0.9\r\nStartHTML:{0:D10}\r\nEndHTML:{1:D10}\r\nStartFragment:{2:D10}\r\nEndFragment:{3:D10}\r\n", after = "<!--EndFragment-->\r\n</body></html>";
        var before = page + "\r\n<!--StartFragment-->";
        int start = string.Format(System.Globalization.CultureInfo.InvariantCulture, head, 0, 0, 0, 0).Length, from = start + before.Length, to = from + Encoding.UTF8.GetByteCount(fragment);
        return string.Format(System.Globalization.CultureInfo.InvariantCulture, head, start, to + after.Length, from, to) + before + fragment + after;
    }

    /// <summary>The picture of a drawing, decoded; null for shapes and formats Windows does not know.</summary>
    internal BitmapSource? PictureOf(DocPosition at, DrawingObject d, int width = 0) => PictureBytes(at, d) is { } b ? PictureFile.Decode(b, width) : null;

    private byte[]? PictureBytes(DocPosition at, DrawingObject d)
    {
        if (ObjectKinds.PictureId(d) is not { } id || Document.Get(at.Story) is not { } story || Editor.Package.RelById(story.Part, id) is not { External: false } rel || !Editor.Package.Exists(rel.Target)) return null;
        return Editor.Package.ReadBytes(rel.Target);
    }

    // ───────────── paste ─────────────

    /// <summary>Pasted text takes the look of the document (bold, links, lists and tables stay); a small button beside it offers the other ways.</summary>
    public void Paste(PasteLook look = PasteLook.Match)
    {
        if (!Writable() || _services.GetClipboard() is not { } data) return;
        if (SelectedObject is { Object: DrawingObject } o && !HasText(data) && FirstPicture(data) is { } picture)
        {
            // a picture pasted onto a selected one takes its place
            ReplacePicture(o.At, picture);
            return;
        }
        Insert(data, look, offer: true);
    }

    private static bool HasText(IDataObject d) => d.GetDataPresent(DataFormats.UnicodeText) || d.GetDataPresent(FragmentFormat);

    /// <summary>Puts data at the caret: our own text, HTML, RTF, pictures, files, plain text — the richest that is there.</summary>
    private bool Insert(IDataObject data, PasteLook look, bool offer)
    {
        ForgetPaste();
        _follow = true;
        var rich = false;
        try
        {
            if (look == PasteLook.TextOnly) return PlainText(data);
            if (Bytes(data, FragmentFormat) is { } own)
            {
                // null: a piece of this very document keeps its look, anything else takes the look of the place
                Editor.Paste(WordFragment.FromBytes(own), look == PasteLook.Match ? null : ModeOf(look));
                return rich = true;
            }
            if (data.GetData(MathEditorBox.ClipboardFormat) is string omml)
            {
                Editor.InsertEquation(omml);
                return true;
            }
            if (Files(data) is { Count: > 0 } files) return InsertPictures(files.Select(static f => (f.Bytes, f.Name)).ToList());
            if (data.GetDataPresent(DataFormats.Html) && data.GetData(DataFormats.Html) is string html)
            {
                var content = HtmlClip.Read(html, out var missing);
                // a picture copied in a browser: the page only names its address, the picture itself lies next to it
                if (content.IsEmpty && FirstPicture(data) is { } lone) return InsertPictures([(lone, "")]);
                if (!content.IsEmpty)
                {
                    Editor.Paste(ClipDocument.ToFragment(content, RoomHere), ModeOf(look));
                    if (missing > 0) _services.Notify(Labels.Count("paste.missing", missing), true);
                    return rich = true;
                }
            }
            if (data.GetDataPresent(DataFormats.Rtf) && Rtf(data) is { } rtf && RtfClip.Read(rtf) is { IsEmpty: false } read)
            {
                Editor.Paste(ClipDocument.ToFragment(read, RoomHere), ModeOf(look));
                return rich = true;
            }
            if (FirstPicture(data) is { } picture) return InsertPictures([(picture, "")]);
            return PlainText(data);
        }
        catch (Exception ex) when (ex is InvalidDataException or IOException or NotSupportedException or System.Runtime.InteropServices.ExternalException)
        {
            _services.Notify(Labels["paste.failed"], true);
            return false;
        }
        finally
        {
            FollowCaret();
            if (rich && offer && Editor.LastPasteMode is not null) ShowPasteChip();
        }
    }

    private static string? Rtf(IDataObject d) => d.GetData(DataFormats.Rtf) switch { string s => s, MemoryStream m => Encoding.Latin1.GetString(m.ToArray()), _ => null };

    private bool PlainText(IDataObject data)
    {
        if (data.GetData(DataFormats.UnicodeText) is not string { Length: > 0 } text) return false;
        if (text.EndsWith("\r\n", StringComparison.Ordinal) && text.IndexOf('\n') == text.Length - 1) text = text[..^2];
        Editor.InsertPlainText(text);
        return true;
    }

    private double RoomHere => CaretPlace is { } c ? c.Line.Paragraph.ColumnWidth : 450;

    private static PasteMode ModeOf(PasteLook look) => look switch { PasteLook.Keep => PasteMode.Keep, PasteLook.TextOnly => PasteMode.TextOnly, _ => PasteMode.Match };

    private static byte[]? Bytes(IDataObject d, string format) => d.GetDataPresent(format) ? d.GetData(format) switch { MemoryStream m => m.ToArray(), byte[] b => b, _ => null } : null;

    /// <summary>Picture files on the clipboard or being dragged.</summary>
    private static List<(byte[] Bytes, string Name)> Files(IDataObject d)
    {
        var list = new List<(byte[], string)>();
        if (d.GetData(DataFormats.FileDrop) is not string[] files) return list;
        foreach (var f in files)
        {
            if (!PictureTypes.Contains(Path.GetExtension(f).ToLowerInvariant())) continue;
            try
            {
                if (new FileInfo(f).Length < 200L << 20) list.Add((File.ReadAllBytes(f), Path.GetFileNameWithoutExtension(f)));
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                // gone or locked: the others still come in
            }
        }
        return list;
    }

    private static byte[]? FirstPicture(IDataObject d)
    {
        if (Bytes(d, "PNG") is { Length: > 0 } png) return png;
        if (d.GetDataPresent(DataFormats.Bitmap) && d.GetData(DataFormats.Bitmap) is BitmapSource b) return PictureFile.Png(b);
        return null;
    }

    // ───────────── the choice after pasting ─────────────

    private void ShowPasteChip()
    {
        _pasted = (Document, Editor.Caret);
        if (_pasteChip is not null)
        {
            PlacePasteChip();
            return;
        }
        var row = new StackPanel { Orientation = Orientation.Horizontal };
        row.Children.Add(Look.Tool("paste.merge", Labels["paste.match"], () => PasteAgain(PasteLook.Match), 30));
        row.Children.Add(Look.Tool("paste.keep", Labels["paste.keep"], () => PasteAgain(PasteLook.Keep), 30));
        row.Children.Add(Look.Tool("paste.text", Labels["paste.text"], () => PasteAgain(PasteLook.TextOnly), 30, "Ctrl+Shift+V"));
        _pasteChip = Look.Panel(row, 3, 10);
        _overlay.Children.Add(_pasteChip);
        PlacePasteChip();
        ViewMotion.Appear(_pasteChip, rise: 5, ms: 180);
    }

    private void PlacePasteChip()
    {
        if (_pasteChip is null || _pasted is not { } p) return;
        if (Layout is not { } l || l.Document != p.After || l.CaretAt(p.End, false, _page) is not { } c || c.Page >= _surface.Stack.Count)
        {
            _pasteChip.Visibility = Visibility.Hidden;
            return;
        }
        _pasteChip.Visibility = Visibility.Visible;
        var r = _surface.ToSurface(c.Page, c.OnPage);
        Canvas.SetLeft(_pasteChip, Math.Round(Math.Clamp(r.X + 8, 4, Math.Max(4, _surface.ActualWidth - 110))));
        Canvas.SetTop(_pasteChip, Math.Round(r.Bottom + 6));
    }

    internal void PasteOther(PasteLook look) => PasteAgain(look);

    private void PasteAgain(PasteLook look)
    {
        if (_pasted is not { } p || Document != p.After) return;
        // the button stays: a look is often tried out
        _follow = true;
        if (Editor.ChangePaste(ModeOf(look))) ShowPasteChip();
        FollowCaret();
        FocusDocument();
    }

    private void ForgetPaste()
    {
        _pasted = null;
        if (_pasteChip is null) return;
        _overlay.Children.Remove(_pasteChip);
        _pasteChip = null;
    }

    // ───────────── pictures ─────────────

    /// <summary>Asks for files and puts them at the caret.</summary>
    public void PickPicture()
    {
        if (!Writable()) return;
        var files = _services.PickPictures();
        if (files.Count == 0) return;
        InsertPictures(Files(new DataObject(DataFormats.FileDrop, files.ToArray())));
        FocusDocument();
    }

    /// <summary>
    /// Puts pictures in as one step, without disturbing the text (<see cref="PictureSpot"/>). One picture is selected afterwards, so its
    /// bar is there right away; several stand next to each other, sized to fit in one row.
    /// </summary>
    public bool InsertPictures(IReadOnlyList<(byte[] Bytes, string Name)> pictures, DocPosition? at = null) => InsertPictures(pictures, at, null);

    private bool InsertPictures(IReadOnlyList<(byte[] Bytes, string Name)> pictures, DocPosition? at, bool? before)
    {
        if (!Writable()) return false;
        var ready = pictures.Select(static p => (File: PictureFile.Prepare(p.Bytes), p.Name)).Where(static p => p.File is not null).Select(static p => (File: p.File!, p.Name)).ToList();
        if (ready.Count == 0)
        {
            if (pictures.Count > 0) _services.Notify(Labels["picture.bad"], true);
            return false;
        }
        var room = RoomHere;
        Commit(EditKind.Image, e =>
        {
            if (at is { } to) e.Select(to);
            var place = PutPictures(e, ready, room, before);
            if (ready.Count == 1) e.Select(new DocRange(place, place.At(place.Offset + 1)));
        });
        return true;
    }

    /// <summary>The operations behind <see cref="InsertPictures(IReadOnlyList{ValueTuple{byte[], string}}, DocPosition?)"/>, also for showing it before; gives the place of the first picture.</summary>
    private DocPosition PutPictures(DocumentEditor e, List<(PictureFile File, string Name)> pictures, double room, bool? before)
    {
        if (!e.Selection.IsEmpty) e.DeleteSelection();
        var height = pictures.Max(static p => p.File.Height);
        var first = PictureSpot.For(e.Document, e.Caret, height, before).Open(e);
        e.Select(first);
        foreach (var (file, name) in pictures)
        {
            var size = RowSize(pictures.ConvertAll(static r => r.File), file, room);
            var f = _options.ShrinkPictures ? file.Shrunk(size?.Width ?? Math.Min(room, file.Width)) : file;
            e.InsertImage(f.ToImage(name) with { Size = size });
        }
        return first;
    }

    /// <summary>Two or three pictures share a row with equal heights; one alone gets its own size, more keep a third of the width.</summary>
    private static (double Width, double Height)? RowSize(List<PictureFile> all, PictureFile one, double room)
    {
        if (all.Count == 1) return null;
        const double gap = 6;
        if (all.Count > 3) return (room / 3 - gap, (room / 3 - gap) * one.Height / one.Width);
        var height = (room - gap * all.Count) / all.Sum(static p => p.Width / p.Height);
        height = Math.Min(height, all.Min(static p => p.Height));
        return (height * one.Width / one.Height, height);
    }

    private void ReplacePicture(DocPosition at, byte[] bytes)
    {
        if (!Writable()) return;
        if (PictureFile.Prepare(bytes) is not { } file)
        {
            _services.Notify(Labels["picture.bad"], true);
            return;
        }
        Edit(() => Editor.ReplaceImage(at, file.ToImage()));
    }

    // ───────────── drag and drop ─────────────

    /// <summary>The selected text goes on a drag and drop operation; this window takes part in it like any other.</summary>
    internal void DragSelectionOut()
    {
        var range = Editor.Selection;
        var before = Document;
        _drag = null;
        _draggingOut = true;
        try
        {
            var done = DragDrop.DoDragDrop(_surface, MakeData(), CanEdit ? DragDropEffects.Copy | DragDropEffects.Move : DragDropEffects.Copy);
            // moved to another program: it has a copy, this one goes
            if (done == DragDropEffects.Move && Document == before && CanEdit && !_droppedHere)
            {
                Editor.Select(range);
                Edit(() => Editor.DeleteSelection(EditKind.Move));
            }
        }
        finally
        {
            _draggingOut = _droppedHere = false;
            EndDropPreview();
        }
    }

    /// <summary>One step of dragging the selection inside of this view: over a place, dropped on it, or given up.</summary>
    internal void DragSelectionTo(Point? at, bool copy, bool drop)
    {
        _draggingOut = true;
        try
        {
            if (at is not { } p) EndDropPreview();
            else if (drop) DropAt(MakeData(), p, copy);
            else DragOverAt(MakeData(), p, copy);
        }
        finally
        {
            _draggingOut = _droppedHere = false;
        }
    }

    private bool _droppedHere;
    private (List<(PictureFile File, string Name)> Pictures, WordDocument Base, double Room)? _dropping;
    private DocPosition? _dropAt;
    private bool _dropBefore;
    private DocumentLayout? _dropBase;

    private void OnDragAbove(DragEventArgs e)
    {
        e.Handled = true;
        e.Effects = DragOverAt(e.Data, e.GetPosition(_surface), e.KeyStates.HasFlag(DragDropKeyStates.ControlKey));
        var y = e.GetPosition(_surface).Y;
        if (y < 24) ScrollBy(-14);
        else if (y > _surface.ActualHeight - 24) ScrollBy(14);
    }

    /// <summary>Shows where the data would go; a picture already lies there and the text has made room.</summary>
    internal DragDropEffects DragOverAt(IDataObject data, Point at, bool copy)
    {
        if (!CanEdit) return DragDropEffects.None;
        // measured on the pages as they were before the picture was shown in them
        var l = _dropBase ?? Layout;
        if (l is null) return DragDropEffects.None;
        var (page, p) = _surface.ToPage(at);
        if (page < 0 || page >= l.Pages.Count) return DragDropEffects.None;
        var hit = l.HitTest(page, p, ScopeOf(Editor.Caret.Story), Boxes);
        if (hit.Kind == HitKind.None) return DragDropEffects.None;
        var to = hit.Position;
        if (hit is { Kind: HitKind.Object, Object: { } o } && p.X > o.Bounds.X + o.Bounds.Width / 2) to = to.At(o.Offset + 1);
        var isPicture = !HasText(data) && (data.GetDataPresent(DataFormats.FileDrop) || data.GetDataPresent(DataFormats.Bitmap) || data.GetDataPresent("PNG"));
        if (isPicture)
        {
            if (!PreparePictureDrop(data)) return DragDropEffects.None;
            var before = IsUpperHalf(l, page, to, p);
            if (_dropAt != to || _dropBefore != before)
            {
                (_dropAt, _dropBefore) = (to, before);
                ShowPictureDrop(to, before);
            }
            return DragDropEffects.Copy;
        }
        if (!HasText(data) && !data.GetDataPresent(DataFormats.Html) && !data.GetDataPresent(DataFormats.Rtf)) return DragDropEffects.None;
        _dropAt = to;
        ShowDropMark(l.CaretAt(to, hit.LineEnd, page) is { } c ? (c.Page, c.Bounds, c.Line) : null);
        return copy || !_draggingOut ? DragDropEffects.Copy : DragDropEffects.Move;
    }

    /// <summary>Is the pointer over the upper half of the paragraph (on this page)?</summary>
    internal static bool IsUpperHalf(DocumentLayout l, int page, DocPosition at, Point p)
    {
        double top = double.MaxValue, bottom = double.MinValue;
        foreach (var box in l.Pages[page].AllParagraphs)
        {
            if (box.Story != at.Story || box.Path != at.Path || box.Lines.Count == 0) continue;
            top = Math.Min(top, box.Lines[0].Top);
            bottom = Math.Max(bottom, box.Lines[^1].Bottom);
        }
        return p.Y < (top + bottom) / 2;
    }

    private bool PreparePictureDrop(IDataObject data)
    {
        if (_dropping is { } d && ReferenceEquals(d.Base, Document)) return true;
        var pictures = Files(data);
        if (pictures.Count == 0 && FirstPicture(data) is { } one) pictures.Add((one, ""));
        // read once: while dragging the same files are only shown at other places
        var ready = pictures.Select(static p => (File: PictureFile.Prepare(p.Bytes), p.Name)).Where(static p => p.File is not null).Select(static p => (File: p.File!, p.Name)).ToList();
        if (ready.Count == 0) return false;
        _dropping = (ready, Document, RoomHere);
        _dropBase = Layout;
        return true;
    }

    private void ShowPictureDrop(DocPosition to, bool before)
    {
        if (_dropping is not { } d) return;
        var e = new DocumentEditor(Document, Editor.Package);
        e.Select(to);
        var at = PutPictures(e, d.Pictures, d.Room, before);
        _preview = (e.Document, at);
        ShowDocument(e.Document);
    }

    internal void ShowDropMark((int Page, Rect Bounds, LineBox Line)? at)
    {
        if (_dropCaret == at) return;
        _dropCaret = at;
        PlaceCaret();
    }

    private void EndDropPreview()
    {
        _dropping = null;
        _dropAt = null;
        _dropBase = null;
        ShowDropMark(null);
        EndPreview();
    }

    private void OnDropped(DragEventArgs e)
    {
        e.Handled = true;
        e.Effects = DropAt(e.Data, e.GetPosition(_surface), e.KeyStates.HasFlag(DragDropKeyStates.ControlKey));
        FocusDocument();
    }

    internal DragDropEffects DropAt(IDataObject data, Point at, bool copy)
    {
        var effect = DragOverAt(data, at, copy);
        var to = _dropAt;
        var (picture, before) = (_dropping is not null, _dropBefore);
        _dropping = null;
        _dropAt = null;
        _dropBase = null;
        ShowDropMark(null);
        _preview = null;
        if (effect == DragDropEffects.None || to is not { } place)
        {
            ShowDocument(Document);
            return DragDropEffects.None;
        }
        if (picture)
        {
            var files = Files(data);
            if (files.Count == 0 && FirstPicture(data) is { } one) files.Add((one, ""));
            InsertPictures(files, place, before);
            return effect;
        }
        if (_draggingOut)
        {
            _droppedHere = true;
            Edit(() => Editor.Move(Editor.Selection, place, copy));
            return effect;
        }
        Editor.Select(place);
        var from = place;
        Insert(data, PasteLook.Match, offer: true);
        if (Editor.Caret.Story == from.Story && Editor.Caret.Path == from.Path && Editor.Caret.Offset > from.Offset) Select(new DocRange(from, Editor.Caret));
        return effect;
    }

    internal void Commit(EditKind kind, Action<DocumentEditor> change)
    {
        if (Writable()) Edit(() => Editor.Group(kind, () => change(Editor)));
    }

    internal ObjectPlace? PreviewPlace => IsPreviewing ? SelectedPlace : null;
}
