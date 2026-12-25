using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View.Objects;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Wpf.View.Clipboard;

namespace BetterNotepad.Slides.Wpf.View;

/// <summary>How something is pasted.</summary>
public enum SlidePaste
{
    /// <summary>Slides keep their look, text takes that of its surroundings: what one mostly wants.</summary>
    Usual,
    Theme, Source, Picture, Text,
}

// Copying and pasting: inside the program everything stays what it is; other programs get HTML, a picture and plain text, and from them
// come text, tables, pictures and slides.
public sealed partial class SlidesView
{
    /// <summary>Tells a fragment of this program apart; what it stands for is held by the view it was copied in.</summary>
    private const string OwnFormat = "BetterNotepad.Slides";

    private static readonly Dictionary<string, WeakReference<SlideFragment>> Copied = new(StringComparer.Ordinal);

    /// <summary>What was copied here last: as long as this presentation is open it can be pasted anywhere in the program.</summary>
    private SlideFragment? _copied;

    private Border? _pasteChip;
    private (IDataObject Data, SlidePaste How, Point? At, Presentation After)? _pasted;

    /// <summary>Forgets fragments whose presentation is closed (all views of them are gone).</summary>
    public static void ReleaseShared()
    {
        foreach (var gone in Copied.Where(static c => !c.Value.TryGetTarget(out _)).Select(static c => c.Key).ToList()) Copied.Remove(gone);
    }

    private void ConnectClipboard(Office.Wpf.Ribbon.RibbonCommands c)
    {
        c.Add("slides.copy", () => CopyOut(false), () => CanCopy);
        Open("slides.cut", () => CopyOut(true), () => CanCopy);
        Open("slides.paste", () => Paste(SlidePaste.Usual));
        Open("slides.paste.theme", () => Paste(SlidePaste.Theme));
        Open("slides.paste.keep", () => Paste(SlidePaste.Source));
        Open("slides.paste.picture", () => Paste(SlidePaste.Picture));
        Open("slides.paste.text", () => Paste(SlidePaste.Text));
        Open("slides.picture.paste", () =>
        {
            if (_services.GetClipboard() is { } d && PictureIn(d) is { } p) InsertPictures([p]);
            else _services.Notify(Labels["picture.none"], false);
        });
    }

    private bool CanCopy => Editor.Selection.Text is { } t ? !t.IsEmpty : Editor.Selection.Cells is not null || HasShapes || SlidesHaveFocus && FrontSlide is not null;

    // ───────────── out ─────────────

    private void CopyOut(bool cut)
    {
        if (!CanCopy) return;
        // without the focus on the slide the slides themselves are meant
        if (SlidesHaveFocus && (HasShapes || Editor.Selection.Text is not null)) Editor.Select(Editor.Selection with { Page = FrontSlide!.Part, Shapes = [], Text = null, Cells = null });
        if (!SlidesHaveFocus && Editor.Selection is { Text: null, Cells: null } && !HasShapes) return;
        // what others see is made from the presentation as it still is
        var data = new DataObject();
        AddForOthers(data);
        SlideFragment? f = null;
        if (!Do(() => f = cut ? Editor.Cut() : Editor.Copy()) || f is null) return;
        ReleaseShared();
        _copied = f;
        var key = Guid.NewGuid().ToString("N");
        Copied[key] = new WeakReference<SlideFragment>(f);
        data.SetData(OwnFormat, key);
        if (f.PlainText.Length > 0) data.SetText(f.PlainText.Replace("\n", "\r\n", StringComparison.Ordinal), TextDataFormat.UnicodeText);
        _services.SetClipboard(data);
        if (cut) UpdateCaret();
    }

    private void AddForOthers(DataObject data)
    {
        if (Front is not { } page) return;
        var sb = new StringBuilder();
        var look = Editor.Resolver(page);
        if (Editor.Selection.Text is { } t && Editor.TextOf(t.Text) is { } body) SlideHtml.Write(sb, ParagraphEdit.Slice(body, t.Start, t.End), Editor.StylesOf(t.Text));
        else if (OnlyShape is TableShape { Table: var table }) SlideHtml.Write(sb, table, look.LookOf(table));
        else if (HasShapes && SelectedShapes.All(static s => s is AutoShape { IsTextBox: true, Text: not null }))
            foreach (var s in SelectedShapes.OfType<AutoShape>()) SlideHtml.Write(sb, s.Text!.Paragraphs, look.StylesOf(s));
        if (sb.Length > 0) data.SetData(DataFormats.Html, new MemoryStream(SlideHtml.ForClipboard(sb.ToString())));
        if (Editor.Selection.Text is not null || _scene is not { } scene) return;
        // shapes and slides as a picture
        var png = PictureOf(HasShapes ? scene : _services.Renderer.Create(Document, page, new SceneOptions(SceneUse.Print) { PixelsPerPoint = 2, DecodeInPlace = true }), HasShapes ? SelectedIds : null, 2);
        if (png.Length == 0) return;
        data.SetData("PNG", new MemoryStream(png));
        if (PictureFile.Decode(png) is { } bitmap) data.SetImage(bitmap);
    }

    // ───────────── in ─────────────

    private void Paste(SlidePaste how)
    {
        if (_services.GetClipboard() is { } data) PasteFrom(data, how, null);
    }

    /// <summary>Pastes what a data object holds.</summary>
    /// <param name="at">The middle of it, points of the slide; null = where the program finds best.</param>
    internal void PasteFrom(IDataObject data, SlidePaste how, Point? at)
    {
        if (!Writable()) return;
        ForgetPaste();
        var before = Document;
        try
        {
            if (!Insert(data, how, at)) _services.Notify(Labels["paste.nothing"], false);
        }
        catch (Exception ex) when (ex is System.Runtime.InteropServices.COMException or IOException or InvalidDataException or FormatException or ArgumentException)
        {
            _services.Notify(Labels["paste.failed"], true);
        }
        if (ReferenceEquals(before, Document)) return;
        _pasted = (data, how, at, Document);
        ShowPasteChip();
        FollowCaret();
    }

    private bool Insert(IDataObject data, SlidePaste how, Point? at)
    {
        (_pastedSlides, _pastedChart) = (false, false);
        if (how == SlidePaste.Picture)
        {
            if (PictureIn(data) is not { } p) return false;
            InsertPictures([p], at);
            return true;
        }
        if (how != SlidePaste.Text)
        {
            if (PresentationEditor.Has(nameof(Editor.Paste)) && FragmentIn(data, out var from) is { } own && PasteFragment(own, how, at, quiet: from != Source.Here))
            {
                (_pastedSlides, _pastedChart) = (!own.Slides.IsEmpty, from == Source.Office && own.HasCharts);
                return true;
            }
            // a chart that is not understood: its picture, also when there is text beside it
            if (BytesIn(data, OfficeFormat) is { Length: > 4 } drawn && SlideFragment.IsChartOfOffice(drawn) && PictureIn(data) is { } shown)
            {
                InsertPictures([shown], at);
                return true;
            }
            if (data.GetData(DataFormats.FileDrop) is string[] files && files.Any(f => PictureNames.Contains(Path.GetExtension(f).ToLowerInvariant())))
            {
                InsertPictures([.. files.Where(f => File.Exists(f) && PictureNames.Contains(Path.GetExtension(f).ToLowerInvariant())).Take(50).Select(static f => new PickedFile(f, File.ReadAllBytes(f)))], at);
                return true;
            }
            if (ContentIn(data) is { IsEmpty: false } content && PasteContent(content, how, at)) return true;
            if (!data.GetDataPresent(DataFormats.UnicodeText) && PictureIn(data) is { } picture)
            {
                InsertPictures([picture], at);
                return true;
            }
        }
        if (data.GetData(DataFormats.UnicodeText) is not string text || text.Length == 0) return false;
        PasteText(text, how != SlidePaste.Text, at);
        return true;
    }

    /// <summary>Slides keep their look by themselves (one of the comforts), shapes and text take that of the presentation.</summary>
    /// <param name="quiet">It comes from another program: when it does not work, nothing is said, for there are other forms of it on the clipboard.</param>
    /// <returns>False = nothing was pasted.</returns>
    private bool PasteFragment(SlideFragment f, SlidePaste how, Point? at, bool quiet)
    {
        var look = how == SlidePaste.Source || how == SlidePaste.Usual && !f.Slides.IsEmpty ? PasteLook.Source : PasteLook.Target;
        var before = Document;
        if (!quiet)
        {
            Do(Put);
            return true;
        }
        try
        {
            Put();
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            Editor.GoBackTo(before);
            OperationFailed?.Invoke(ex);
        }
        return !ReferenceEquals(before, Document);

        // text without a caret gets a box of its own
        void Put() => Editor.Group(SlideEditKind.Paste, () =>
        {
            if (f.IsText && Editor.Selection.Text is null && OnlyShape is not AutoShape) AddBox(at);
            Editor.Paste(f, new PasteOptions { Look = look, Language = Editor.Language, At = at is { } p ? CornerFor(f, p) : null });
        });
    }

    /// <summary>Where the upper left corner comes so that the middle of all is at the place.</summary>
    private static (long X, long Y) CornerFor(SlideFragment f, Point middle)
    {
        var all = f.Shapes.Select(static s => s.OwnBox).OfType<ShapeBox>().Aggregate(Rect.Empty, static (r, b) => Rect.Union(r, new Rect(b.X, b.Y, Math.Max(0, b.Width), Math.Max(0, b.Height))));
        return (Objects.ShapeFrame.Emu(middle.X) - (all.IsEmpty ? 0 : (long)(all.Width / 2)), Objects.ShapeFrame.Emu(middle.Y) - (all.IsEmpty ? 0 : (long)(all.Height / 2)));
    }

    private void AddBox(Point? at)
    {
        var size = _surface.Geometry.Page;
        double w = size.Width * 0.5, x = at is { } p ? p.X - w / 2 : (size.Width - w) / 2, y = at?.Y ?? size.Height * 0.3;
        Editor.AddTextBox(BoxOf(new Rect(Math.Clamp(x, 0, size.Width - w), Math.Clamp(y, 0, size.Height * 0.9), w, 0)));
    }

    /// <summary>Drawings and charts as Excel and Word copy them.</summary>
    private const string OfficeFormat = "Art::GVML ClipFormat";

    /// <summary>Where a fragment comes from. Excel and Word: a chart brings only the numbers it shows.</summary>
    private enum Source { Here, PowerPoint, Office }

    private static SlideFragment? FragmentIn(IDataObject data, out Source from)
    {
        from = Source.Here;
        if (data.GetData(OwnFormat) is string key && Copied.TryGetValue(key, out var weak) && weak.TryGetTarget(out var own)) return own;
        // PowerPoint puts whole small presentations on the clipboard
        from = Source.PowerPoint;
        foreach (var (format, slides) in new[] { ("PowerPoint 14.0 Slides Package", true), ("PowerPoint 12.0 Internal Slides", true), ("PowerPoint 12.0 Internal Shapes", false) })
            if (data.GetDataPresent(format) && BytesIn(data, format) is { Length: > 4 } bytes && bytes[0] == 'P' && bytes[1] == 'K' && FragmentOf(bytes, slides) is { } f) return f;
        // beside text or cells only a chart is worth more than those
        if (!data.GetDataPresent(OfficeFormat) || BytesIn(data, OfficeFormat) is not { Length: > 4 } drawn || SlideFragment.FromOffice(drawn) is not { } d) return null;
        if (!d.HasCharts && (data.GetDataPresent(DataFormats.Html) || data.GetDataPresent(DataFormats.UnicodeText))) return null;
        from = Source.Office;
        return d;
    }

    private static SlideFragment? FragmentOf(byte[] bytes, bool slides)
    {
        try
        {
            var package = OfficePackage.Open(bytes);
            var e = new PresentationEditor(PresentationReader.Read(package), package);
            if (e.Presentation.Slides.IsEmpty) return null;
            if (slides) e.SelectSlides([.. e.Presentation.Slides.Select(static s => s.Part)]);
            else e.SelectShapes([.. e.Presentation.Slides[0].Shapes.Select(static s => s.Id)]);
            return e.Copy();
        }
        catch (Exception)
        {
            // another form of the same name: the other formats are there too
            return null;
        }
    }

    /// <summary>Null also when the other program offers a format and then does not give it: there are others.</summary>
    private static byte[]? BytesIn(IDataObject data, string format)
    {
        try
        {
            return data.GetData(format) switch { byte[] b => b, MemoryStream s => s.ToArray(), Stream s => ReadAll(s), _ => null };
        }
        catch (Exception ex) when (ex is System.Runtime.InteropServices.ExternalException or IOException or InvalidOperationException or NotSupportedException or UnauthorizedAccessException or OutOfMemoryException)
        {
            return null;
        }
    }

    private static byte[] ReadAll(Stream s)
    {
        using var m = new MemoryStream();
        s.CopyTo(m);
        return m.ToArray();
    }

    private static PickedFile? PictureIn(IDataObject data)
    {
        foreach (var format in new[] { "PNG", "image/png", "JFIF", "image/jpeg", "GIF", "image/svg+xml" })
            if (data.GetDataPresent(format) && BytesIn(data, format) is { Length: > 8 } bytes && (format.Contains("svg", StringComparison.Ordinal) || PictureFile.Decode(bytes) is not null)) return new PickedFile(format.Contains("svg", StringComparison.Ordinal) ? "picture.svg" : "picture.png", bytes);
        return data.GetDataPresent(DataFormats.Bitmap) && data.GetData(DataFormats.Bitmap) is BitmapSource b ? new PickedFile("picture.png", PictureFile.Png(b)) : null;
    }

    private static ClipContent? ContentIn(IDataObject data)
    {
        if (data.GetDataPresent(DataFormats.Html) && (data.GetData(DataFormats.Html) is string s ? s : BytesIn(data, DataFormats.Html) is { } b ? Encoding.UTF8.GetString(b) : null) is { Length: > 0 } html) return HtmlClip.Read(html);
        return data.GetDataPresent(DataFormats.Rtf) && data.GetData(DataFormats.Rtf) is string rtf && rtf.Length > 0 ? RtfClip.Read(rtf) : null;
    }

    private bool PasteContent(ClipContent content, SlidePaste how, Point? at)
    {
        if (ClipSlides.OnlyTable(content) is { } table) return PasteTable(ClipSlides.TableOf(table), at);
        // pictures inside of the text come behind it, as objects of their own
        var pictures = content.Blocks.OfType<ClipParagraph>().SelectMany(static p => p.Runs).Select(static r => r.Picture).OfType<ClipPicture>().ToList();
        var (paragraphs, links) = ClipSlides.TextOf(content, how == SlidePaste.Source);
        if (paragraphs.All(static p => p.Text.Trim().Length == 0))
        {
            if (pictures.Count == 0) return false;
            InsertPictures([.. pictures.Select(static p => new PickedFile("picture.png", p.Bytes))], at);
            return true;
        }
        if (!PresentationEditor.Has(nameof(Editor.Paste))) return false; // as plain text
        var (box, added) = (0, new List<int>());
        Do(() => Editor.Group(SlideEditKind.Paste, () =>
        {
            var isNew = Editor.Selection.Text is null && OnlyShape is not AutoShape;
            if (isNew) AddBox(at);
            var start = Editor.Selection.Text?.Start;
            Editor.Paste(new SlideFragment { Source = Document, Package = Editor.Package, Page = Editor.Selection.Page, Paragraphs = paragraphs, PlainText = string.Join('\n', paragraphs.Select(static p => p.Text)) }, new PasteOptions { Language = Editor.Language });
            if (links.Count > 0 && PresentationEditor.Has(nameof(Editor.SetLink)) && start is { } begin && Editor.Selection.Caret is { } end) AddLinks(links, begin, end);
            if (pictures.Count == 0) return;
            // in the same step: "another way to paste" and Undo take all of it back
            if (isNew && SelectedIds.Count == 1) box = SelectedIds[0];
            var before = Front!.Shapes.Select(static s => s.Id).ToHashSet();
            InsertPictures([.. pictures.Select(static p => new PickedFile("picture.png", p.Bytes))]);
            added.AddRange(Front!.Shapes.Where(s => !before.Contains(s.Id) && s is PictureShape { Placeholder: null }).Select(static s => s.Id));
        }));
        // only now the box is as high as its text
        if (box != 0 && added.Count > 0) Do(() => Editor.Amend(() => PlaceUnder(box, added)));
        return true;
    }

    /// <summary>Text and the pictures it came with, one under the other in the middle of the slide; the pictures as small as they have to be.</summary>
    private void PlaceUnder(int text, IReadOnlyList<int> pictures)
    {
        const double gap = 12;
        var page = _surface.Geometry.Page;
        var t = Rect(Editor.BoxOnPage(text));
        var all = pictures.Select(p => Rect(Editor.BoxOnPage(p))).ToList();
        var room = page.Height - 2 * gap - t.Height - gap;
        // a text that fills the slide: they stay where they are
        if (all.Count == 0 || room < 60) return;
        var height = Math.Min(room, all.Max(static r => r.Height));
        var wide = all.Sum(r => r.Width * height / r.Height) + (all.Count - 1) * gap;
        if (wide > page.Width - 2 * gap) (height, wide) = (height * (page.Width - 2 * gap) / wide, page.Width - 2 * gap);
        var top = Math.Max(gap, Math.Min(t.Y, page.Height - gap - height - gap - t.Height));
        var boxes = new Dictionary<int, ShapeBox> { [text] = Editor.BoxOnPage(text) with { Y = ShapeFrame.Emu(top) } };
        var x = Math.Clamp(t.X + t.Width / 2 - wide / 2, gap, Math.Max(gap, page.Width - gap - wide));
        for (var i = 0; i < all.Count; i++)
        {
            var w = all[i].Width * height / all[i].Height;
            boxes[pictures[i]] = Editor.BoxOnPage(pictures[i]) with { X = ShapeFrame.Emu(x), Y = ShapeFrame.Emu(top + t.Height + gap), Width = ShapeFrame.Emu(w), Height = ShapeFrame.Emu(height) };
            x += w + gap;
        }
        Editor.SetBoxes(boxes, SlideEditKind.Paste);

        static Rect Rect(ShapeBox b) => new(b.X / 12700.0, b.Y / 12700.0, b.Width / 12700.0, b.Height / 12700.0);
    }

    private void AddLinks(List<ClipLink> links, TextPosition start, TextPosition end)
    {
        foreach (var l in links)
        {
            // the first paragraph went into the one at the caret
            var shift = l.Paragraph == 0 ? start.Offset : 0;
            var p = start with { Paragraph = start.Paragraph + l.Paragraph };
            Editor.Select(new TextRange(p.At(shift + l.From), p.At(shift + l.To)));
            Editor.SetLink(new LinkSpec { Address = l.Address });
        }
        Editor.Select(end);
    }

    /// <summary>With the caret in a table its cells are filled from there; otherwise a new table as wide as the text of the slide.</summary>
    private bool PasteTable(TableData data, Point? at)
    {
        if (at is null && TableHere is { } here && (Editor.Selection.Cells is not null || Editor.Selection.Text is { Text.InCell: true }))
        {
            Do(() => Editor.Group(SlideEditKind.Paste, () => FillCells(here.Shape, here.Cells, data)));
            return true;
        }
        return Do(() =>
        {
            var id = Editor.AddTable(data);
            if (at is { } p && FrameOf(id) is { } f) Editor.SetBoxes(new Dictionary<int, ShapeBox> { [id] = (f with { X = p.X - f.Width / 2, Y = p.Y - f.Height / 2 }).ToBox() }, SlideEditKind.Paste);
        });
    }

    private void FillCells(TableShape shape, CellRange from, TableData data)
    {
        var page = Editor.Selection.Page;
        for (var r = 0; r < data.Rows.Count && from.FirstRow + r < shape.Table.Rows.Length; r++)
            for (var c = 0; c < data.Rows[r].Count && from.FirstColumn + c < shape.Table.Columns.Length; c++)
            {
                if (data.Rows[r][c] is not { } cell || shape.Table[from.FirstRow + r, from.FirstColumn + c].IsCovered) continue;
                var text = new TextRef(page, shape.Id, from.FirstRow + r, from.FirstColumn + c);
                if (Editor.TextOf(text) is not { } body) continue;
                Editor.Select(new TextRange(Input.TextWalk.Start(text), Input.TextWalk.End(body, text)));
                if (cell.Text.Length > 0) Editor.InsertPlainText(cell.Text);
                else Editor.DeleteSelection(SlideEditKind.Paste);
            }
    }

    /// <param name="smart">Lines with tabs become a table when there is no caret.</param>
    private void PasteText(string text, bool smart, Point? at)
    {
        if (smart && (Editor.Selection.Text is null || Editor.Selection.Text is { Text.InCell: true }) && ClipSlides.TableOf(text) is { } table && PasteTable(table, at)) return;
        Do(() => Editor.Group(SlideEditKind.Paste, () =>
        {
            if (Editor.Selection.Text is null && OnlyShape is not AutoShape) AddBox(at);
            Editor.InsertPlainText(text);
        }));
    }

    // ───────────── the button after pasting ─────────────

    /// <summary>A small button at what was pasted: another way to paste it, one click each. It goes with the next edit.</summary>
    private void ShowPasteChip()
    {
        if (_pasted is not { } p || !IsVisible) return;
        var row = new StackPanel { Orientation = Orientation.Horizontal };
        void Way(SlidePaste how, string icon, string text)
        {
            var b = Look.Tool(icon, Labels[text], () => PasteAgain(how), 28);
            b.IsChecked = p.How == how || p.How == SlidePaste.Usual && how == (_pastedSlides ? SlidePaste.Source : SlidePaste.Theme);
            row.Children.Add(b);
        }
        Way(SlidePaste.Theme, "paste.merge", "paste.theme");
        Way(SlidePaste.Source, "paste.keep", "paste.keep");
        if (PictureIn(p.Data) is not null) Way(SlidePaste.Picture, "picture", "paste.picture");
        if (p.Data.GetDataPresent(DataFormats.UnicodeText)) Way(SlidePaste.Text, "paste.text", "paste.text");
        FrameworkElement all = row;
        if (PasteNote is { } note)
        {
            var words = Look.Text(note, Txt.Small, "Brush.TextDim");
            words.TextWrapping = TextWrapping.Wrap;
            words.MaxWidth = 230;
            words.Margin = new Thickness(6, 3, 6, 5);
            all = new StackPanel { Children = { row, words } };
        }
        _pasteChip = Look.Panel(all, 3, 10);
        _overlay.Children.Add(_pasteChip);
        PlacePasteChip();
        ViewMotion.Appear(_pasteChip, rise: 5, ms: 180);
    }

    private bool _pastedSlides, _pastedChart;

    /// <summary>What has to be known about what was pasted.</summary>
    internal string? PasteNote => _pastedChart ? Labels["paste.chart"] : null;

    private void PasteAgain(SlidePaste how)
    {
        if (_pasted is not { } p || !ReferenceEquals(p.After, Document)) return;
        Editor.Undo();
        PasteFrom(p.Data, how, p.At);
        FocusDocument();
    }

    private void PlacePasteChip()
    {
        if (_pasteChip is null) return;
        var r = _surface.Geometry.ToView(SelectionBounds);
        if (r.IsEmpty) PlaceCard(_pasteChip, 12, 12);
        else PlaceCard(_pasteChip, r.Right + 8, r.Bottom + 8);
    }

    private void ForgetPaste()
    {
        _pasted = null;
        if (_pasteChip is null) return;
        _overlay.Children.Remove(_pasteChip);
        _pasteChip = null;
    }
}
