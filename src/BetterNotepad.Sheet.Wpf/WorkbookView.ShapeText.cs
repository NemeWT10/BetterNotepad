using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>How the text of the selected shape looks, or the part of it that is selected; null = not the same everywhere.</summary>
/// <param name="Underline">"none", "sng", "dbl"…</param>
/// <param name="Align">"l", "ctr", "r", "just".</param>
/// <param name="Anchor">"t", "ctr", "b".</param>
public sealed record ShapeTextState(string? Font, double? Size, bool Bold, bool Italic, string? Underline, bool Strike, Rgba? Color, string? Align, string Anchor);

/// <summary>
/// Writing in text boxes and shapes, in place. The shape is drawn as always, from its XML with what was typed; a moment after every key
/// that XML goes into the workbook. So undo, saving and the working copy never miss more than the last letters, and those are taken over
/// when somebody asks (<see cref="CommitEdit"/>).
/// </summary>
public sealed partial class WorkbookView
{
    /// <summary>The shape somebody writes in.</summary>
    private sealed class TextSession(Worksheet sheet, SheetDrawing item, int[] path, ObjectEditor source, ShapeTextEditor editor)
    {
        public Worksheet Sheet { get; } = sheet;
        /// <summary>As it stands in the workbook.</summary>
        public SheetDrawing Item { get; set; } = item;
        /// <summary>The way to the shape inside a group.</summary>
        public int[] Path { get; } = path;
        public ObjectEditor Source { get; set; } = source;
        public ShapeTextEditor Editor { get; } = editor;
        /// <summary>Something was typed that the workbook does not have yet.</summary>
        public bool Waits { get; set; }
        /// <summary>The text after the last change that was announced.</summary>
        public DrawingText Before { get; set; } = editor.Text;
        /// <summary>The next change is a step of its own for undo.</summary>
        public bool Stops { get; set; } = true;
    }

    private TextSession? _text;
    private DispatcherTimer? _textTimer;
    private bool _takingText, _tellsText;

    /// <summary>The caret is in the text of a shape.</summary>
    public bool IsWriting => _text is not null;

    internal ShapeTextEditor? TextEditor => _text?.Editor;

    /// <summary>New text says which language it is in, as Excel does it: that of the keyboard.</summary>
    private static string TypingLanguage
    {
        get
        {
            var name = InputLanguageManager.Current.CurrentInputLanguage?.Name;
            return string.IsNullOrEmpty(name) ? "en-US" : name;
        }
    }

    // ───────────── begin and end ─────────────

    /// <summary>Ways to the shapes of a drawing that have or can take text.</summary>
    private static int[][] TextPathsOf(SheetDrawing d) => d is { Kind: DrawingKind.Shape or DrawingKind.Group, Element: { } e } ? [.. ObjectEditor.TextPlaces(e)] : [];

    private static bool HoldsText(SheetDrawing d) => TextPathsOf(d).Length > 0;

    private static string LettersOf(XElem? shape) => shape is null || ObjectEditor.TextBodyOf(shape) is not { } b ? "" : string.Concat(b.Descendants().Where(static x => x.Name == "a:t").Select(static x => x.Text));

    /// <summary>F2: the text of the selected shape, else the active cell.</summary>
    public void EditSelected()
    {
        if (_text is not null) return;
        if (_surface.SelectedObject is not { } d) BeginEdit();
        else if (HoldsText(d)) BeginText(d);
    }

    /// <summary>The text of a shape has a lock of its own.</summary>
    private bool LocksText(XElem? shape) => ObjectsAreFixed && shape?.Bool("fLocksText") != false;

    /// <summary>Puts the caret into a shape, at the end of its text or where <paramref name="at"/> says.</summary>
    private bool BeginText(SheetDrawing d, int[]? path = null, Func<IEditableText, TextPlace, TextSpot>? at = null)
    {
        if (_state is not { } s || _book is null) return false;
        if (_readOnly)
        {
            Say("error.readOnly");
            return false;
        }
        var paths = TextPathsOf(d);
        if (paths.Length == 0) return false;
        // of a group: the first shape with something written on it
        path ??= paths.FirstOrDefault(p => LettersOf(ObjectEditor.At(d.Element!, p)).Length > 0) ?? paths[0];
        var shape = ObjectEditor.At(d.Element!, path);
        if (LocksText(shape))
        {
            Say("error.protected");
            return false;
        }
        if (LinkOf(shape) is { } cell)
        {
            Say("error.textLink", cell);
            return false;
        }
        if (_book.ObjectOf(d) is not { } source || ObjectEditor.At(source.Object, path) is not { Local: "sp" } own || LettersOf(own) != LettersOf(shape)) return false;
        if (IsEditing && !CommitEdit()) return false;
        LeaveText();
        if (IsCropping) EndCrop(apply: true);
        StopScrolling();
        CloseHover();
        CloseChip();
        if (!ReferenceEquals(_surface.SelectedObject, d)) SelectObject(d);
        var editor = new ShapeTextEditor(source.TextOf(path, TypingLanguage)) { Layout = () => _surface.WrittenText?.Text as IEditableText };
        _text = new TextSession(s.Content.Sheet, d, path, source, editor);
        ShowText(typed: true);
        if (_surface.WrittenText is not { Text: IEditableText text } place)
        {
            DropText(); // drawn in a way nobody can write in
            return false;
        }
        editor.Changed += OnTextChanged;
        editor.Moved += OnTextMoved;
        var spot = at?.Invoke(text, place) ?? editor.Text.End;
        editor.Select(spot, spot);
        if (!IsKeyboardFocused) Focus();
        return true;
    }

    /// <summary>The cell whose value a shape shows, null = it has a text of its own.</summary>
    private static string? LinkOf(XElem? shape) => shape?["textlink"] is { Length: > 0 } link ? link.TrimStart('=') : null;

    /// <summary>A click on a selected or unselected shape: on its text the caret goes there. A double click finds the text from anywhere in the shape.</summary>
    private bool BeginTextAt(SheetDrawing d, Point p, int clicks)
    {
        if (!HoldsText(d) || clicks < 2 && (_readOnly || !TextUnder(d, p))) return false;
        var found = _surface.TextAt(d, p) ?? (clicks == 2 ? _surface.TextAt(d, p, anywhere: true) : null);
        if (found is not { } hit || PathOf(d, hit) is not { } path) return clicks == 2 && BeginText(d);
        return BeginText(d, path, (text, place) => text.HitTest(_surface.InText(d, _surface.PieceNow(d)!, place, p)));
    }

    /// <summary>A click there would put the caret into a text.</summary>
    private bool TextUnder(SheetDrawing d, Point p)
    {
        if (_readOnly || _surface.TextAt(d, p) is not { } hit) return false;
        if (_text is { } t && t.Item.Id == d.Id && t.Item.Name == d.Name) return true;
        return PathOf(d, hit) is { } path && LinkOf(ObjectEditor.At(d.Element!, path)) is null;
    }

    private static int[]? PathOf(SheetDrawing d, TextPlace hit) =>
        TextPathsOf(d).FirstOrDefault(p => ObjectEditor.At(d.Element!, p) is { } shape && ReferenceEquals(ObjectEditor.TextBodyOf(shape), ((IEditableText)hit.Text).Content));

    /// <summary>Done writing: the shape is selected as a whole again.</summary>
    public void LeaveText()
    {
        if (_text is null) return;
        FlushText();
        DropText();
        SelectionChanged?.Invoke();
    }

    private void DropText()
    {
        if (_text is null) return;
        _textTimer?.Stop();
        _text = null;
        _surface.Written = null;
        ForgetPastedText();
    }

    /// <summary>Another drawing was selected, or the one with the caret has a new version (undo, a fill, another view of the same workbook).</summary>
    private void OnObjectSelected(SheetDrawing? d)
    {
        if (_text is not { } t || _takingText || ReferenceEquals(d, t.Item)) return;
        if (d is null || d.Id != t.Item.Id || d.Name != t.Item.Name || _book?.ObjectOf(d) is not { } source || ObjectEditor.At(source.Object, t.Path) is not { Local: "sp" })
        {
            LeaveText();
            return;
        }
        t.Item = d;
        t.Source = source;
        var text = source.TextOf(t.Path, TypingLanguage);
        if (text.Xml != t.Editor.Text.Xml)
        {
            t.Waits = false;
            t.Editor.Load(text);
            ForgetPastedText();
        }
        t.Stops = true;
        ShowText(typed: true);
        TellText();
    }

    // ───────────── showing and taking over ─────────────

    private void ShowText(bool typed)
    {
        if (_text is not { } t) return;
        var e = t.Editor;
        if (!typed && _surface.Written is { } w) _surface.Written = w with { From = e.From, To = e.To, Caret = e.Caret };
        else if (t.Source.SetText(t.Path, e.Text) is var shown && ObjectEditor.At(shown.Object, t.Path) is { } shape && ObjectEditor.TextBodyOf(shape) is { } body)
            _surface.Written = new WrittenShape(t.Item, shown.Object, body, e.From, e.To, e.Caret);
    }

    private void OnTextMoved()
    {
        ShowText(typed: false);
        _surface.RevealCaret();
        TellText();
    }

    private void OnTextChanged(bool stops)
    {
        if (_text is not { } t || _book is null) return;
        // undo stops here: what was typed before goes into the workbook as it was
        if (stops && t.Waits && !_book.IsWriting) FlushText(t.Before);
        t.Stops |= stops;
        t.Waits = true;
        t.Before = t.Editor.Text;
        ShowText(typed: true);
        if (SizeFor(t) is not null) FlushText();
        else
        {
            if (_textTimer is null)
            {
                _textTimer = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromMilliseconds(250) };
                _textTimer.Tick += (_, _) =>
                {
                    if (_book?.IsWriting != true) FlushText(); // else once more in a moment: typing never waits for the disk
                };
            }
            if (!_textTimer.IsEnabled) _textTimer.Start();
        }
        _surface.RevealCaret();
        ForgetPastedText();
        TellText();
    }

    /// <summary>Takes over what was typed; the caret stays where it is.</summary>
    /// <param name="text">null = as it is now.</param>
    private void FlushText(DrawingText? text = null)
    {
        if (_text is not { Waits: true } t || _takingText || _book is null) return;
        _textTimer?.Stop();
        t.Waits = false;
        _takingText = true;
        try
        {
            var next = text ?? t.Editor.Text;
            var grown = text is null ? SizeFor(t) : null;
            // saving makes new objects of the drawings it writes
            var item = ((IEnumerable<SheetDrawing>)t.Sheet.Drawings).FirstOrDefault(d => ReferenceEquals(d, t.Item)) ?? ((IEnumerable<SheetDrawing>)t.Sheet.Drawings).FirstOrDefault(d => d.Id == t.Item.Id && d.Name == t.Item.Name);
            if (item is null) return; // it is gone
            var made = Editor.ChangeText(t.Sheet, item, e => grown is { } g ? e.SetText(t.Path, next).SetSize(g.Width, g.Height) : e.SetText(t.Path, next), grown?.Anchor, continues: !t.Stops);
            t.Stops = false;
            t.Item = made;
            if (ReferenceEquals(Sheet, t.Sheet)) _surface.SelectedObject = made;
            if (_surface.Written is { } w) _surface.Written = w with { Item = made };
        }
        catch (SheetEditException ex)
        {
            Say("error." + ex.Error);
        }
        finally
        {
            _takingText = false;
        }
    }

    /// <summary>Excel sets its lines about a hundredth farther apart, and leaves out a last line that does not fit to the hair.</summary>
    private double RoomOf(double points) => Math.Ceiling((points * 1.012 + 0.15) * 96 / 72 * _surface.Scale);

    /// <summary>The size of the shape being written in, when it follows its text and that needs another one now. Shapes of a group keep theirs.</summary>
    private (DrawingAnchor Anchor, long Width, long Height)? SizeFor(TextSession t) =>
        ReferenceEquals(Sheet, t.Sheet) && t.Path.Length == 0 && _surface.Written is { } w ? SizeFor(t.Item, w.Body) : null;

    /// <summary>Where a shape that follows its text belongs; null when it does not follow it or fits already.</summary>
    private (DrawingAnchor Anchor, long Width, long Height)? SizeFor(SheetDrawing item, XElem body)
    {
        if (_surface.PieceNow(item) is not IGrowingPiece piece || piece is { FitHeight: null, FitWidth: null }) return null;
        var f = _surface.FrameOf(item);
        double w = piece.FitWidth is { } x ? RoomOf(x) : f.Box.Width, h = piece.FitHeight is { } y ? RoomOf(y) : f.Box.Height, dx = w - f.Box.Width, dy = h - f.Box.Height;
        if (Math.Abs(dx) < 1.5 && Math.Abs(dy) < 1.5) return null;
        // the edge the text leans on stays: which part of what is added goes in front of it, along a line and across the lines
        var settings = body.Child("a:bodyPr");
        var how = (piece as ITextHolder)?.Texts is [{ Text: IEditableText text }, ..] ? text.AlignOf(0) : "l";
        double along = how switch { "ctr" => 0.5, "r" => 1, _ => 0 }, across = settings?["anchor"] switch { "ctr" => 0.5, "b" => 1, _ => 0 };
        var (left, top) = settings?["vert"] switch { "vert" or "eaVert" => (1 - across, along), "vert270" => (across, 1 - along), _ => (along, across) };
        if (Mirrored) left = 1 - left;
        var to = f.With(new Rect(Math.Max(0, f.Box.X - dx * left), Math.Max(0, f.Box.Y - dy * top), w, h));
        long Emu(double px) => (long)Math.Round(px / _surface.Scale * Units.EmuPerPixel);
        return (_surface.AnchorAt(item.Anchor, to.Place), Emu(to.Box.Width), Emu(to.Box.Height));
    }

    /// <summary>After a change from outside: the selected shape takes the size of its text when it follows it.</summary>
    private void FollowText()
    {
        if (_surface.SelectedObject is not { Kind: DrawingKind.Shape } old) return;
        // inside of a step the view was not told yet that there is a new version of it
        if (((IEnumerable<SheetDrawing>)Sheet!.Drawings).FirstOrDefault(x => x.Id == old.Id && x.Name == old.Name) is not { Element: { } e } d || ObjectEditor.TextBodyOf(e) is not { } body || SizeFor(d, body) is not { } size) return;
        Try(() => _surface.SelectedObject = Editor.ChangeObject(Sheet!, d, x => x.SetSize(size.Width, size.Height), size.Anchor), cells: false);
    }

    /// <summary>The ribbon asks again, once for many letters.</summary>
    private void TellText()
    {
        if (_tellsText) return;
        _tellsText = true;
        Dispatcher.BeginInvoke(DispatcherPriority.Background, () =>
        {
            _tellsText = false;
            if (!_disposed && _text is not null) SelectionChanged?.Invoke();
        });
    }

    // ───────────── keyboard ─────────────

    /// <summary>Letters typed while a shape is selected go to the end of its text.</summary>
    private void TypeIntoShape(string letters)
    {
        if (_text is null && (_surface.SelectedObject is not { } d || !HoldsText(d) || !BeginText(d))) return;
        _text!.Editor.Type(letters);
    }

    /// <summary>A key while the caret is in a shape; false when it types something or means nothing here.</summary>
    private bool TextKey(Key key, bool shift, bool ctrl, bool alt)
    {
        var e = _text!.Editor;
        if (ctrl && alt) return false; // Polish letters
        switch (key)
        {
            case Key.Escape: LeaveText(); return true;
            case Key.Enter when !ctrl:
                if (shift || alt) e.NewLine();
                else e.NewParagraph();
                return true;
            case Key.Apps or Key.F10 when key == Key.Apps || shift: OpenMenuByKey(); return true;
        }
        if (alt) return false;
        switch (key)
        {
            case Key.Left: e.Move(ctrl ? CaretMove.WordLeft : CaretMove.Left, shift); return true;
            case Key.Right: e.Move(ctrl ? CaretMove.WordRight : CaretMove.Right, shift); return true;
            case Key.Up: e.Move(ctrl ? CaretMove.ParagraphUp : CaretMove.Up, shift); return true;
            case Key.Down: e.Move(ctrl ? CaretMove.ParagraphDown : CaretMove.Down, shift); return true;
            case Key.Home: e.Move(ctrl ? CaretMove.Start : CaretMove.LineStart, shift); return true;
            case Key.End: e.Move(ctrl ? CaretMove.End : CaretMove.LineEnd, shift); return true;
            case Key.PageUp or Key.PageDown when !ctrl: e.Move(key == Key.PageUp ? CaretMove.Start : CaretMove.End, shift); return true;
            case Key.Tab when !ctrl: e.Type("\t"); return true;
            case Key.Back: e.Delete(back: true, word: ctrl); return true;
            case Key.Delete when shift && !ctrl: CutText(); return true;
            case Key.Delete: e.Delete(back: false, word: ctrl); return true;
            case Key.Insert when ctrl != shift:
                if (ctrl) CopyText();
                else Paste();
                return true;
            case Key.F2: return true;
        }
        if (!ctrl) return false;
        switch (key)
        {
            case Key.A when !shift: e.SelectAll(); return true;
            case Key.C when !shift: CopyText(); return true;
            case Key.X when !shift: CutText(); return true;
            case Key.V: Paste(shift ? PasteKind.Text : PasteKind.All); return true;
            case Key.Z when !shift: Undo(); return true;
            case Key.Y or Key.Z: Redo(); return true;
            case Key.B when !shift: ToggleText("bold"); return true;
            case Key.I when !shift: ToggleText("italic"); return true;
            case Key.U when !shift: ToggleText("underline"); return true;
            case Key.D5 or Key.NumPad5 when !shift: ToggleText("strike"); return true;
            case Key.L when !shift: AlignText("l"); return true;
            case Key.E when !shift: AlignText("ctr"); return true;
            case Key.R when !shift: AlignText("r"); return true;
            case Key.OemPeriod or Key.OemComma when shift: StepTextSize(key == Key.OemPeriod ? 1 : -1); return true;
        }
        return false;
    }

    // ───────────── mouse ─────────────

    /// <summary>A click into the text being written; false when it is somewhere else.</summary>
    /// <param name="clicks">1 = caret, 2 = word, 3 = paragraph; 0 = the right button, which leaves a selection it hits.</param>
    private bool PressInText(Point p, int clicks, bool extend)
    {
        var t = _text!;
        if (_surface.ObjectAt(p) is not (var item, ObjectGrip.Body) || item is null || item.Id != t.Item.Id || item.Name != t.Item.Name || _surface.PieceNow(t.Item) is not { } piece || _surface.WrittenText is not { Text: IEditableText text } place) return false;
        if (_surface.TextAt(t.Item, p, anywhere: clicks >= 2) is not { } hit || !ReferenceEquals(hit.Text, text)) return false;
        var at = text.HitTest(_surface.InText(t.Item, piece, place, p));
        var e = t.Editor;
        if (!IsKeyboardFocused) Focus();
        switch (clicks)
        {
            case 0 when e.HasSelection && at >= e.From && at <= e.To: break;
            case 2:
                var (from, to) = e.WordAt(at);
                e.Select(from, to);
                break;
            case > 2: e.Select(at with { Offset = 0 }, at with { Offset = e.Text.Paragraphs[at.Paragraph].Text.Length, AtLineEnd = false }); break;
            default: e.Select(extend ? e.Anchor : at, at); break;
        }
        return true;
    }

    private void SelectTextTo(Point p)
    {
        if (_text is not { } t || _surface.PieceNow(t.Item) is not { } piece || _surface.WrittenText is not { Text: IEditableText text } place) return;
        t.Editor.Select(t.Editor.Anchor, text.HitTest(_surface.InText(t.Item, piece, place, p)));
    }

    // ───────────── clipboard and menu ─────────────

    /// <summary>Text of a shape: which workbook it is from, as DrawingML, and the same without the theme for others.</summary>
    private const string OwnText = "BetterNotepad.ShapeText";

    /// <summary>How text goes into a shape.</summary>
    internal enum TextPaste
    {
        /// <summary>Text of a shape as it is, text from elsewhere as <see cref="Match"/>.</summary>
        Usual,
        /// <summary>Font and size of the place; bold, italic, colors that mean something and lists stay.</summary>
        Match,
        Keep, Plain,
    }

    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<Workbook, string> BookMarks = [];

    private static string MarkOf(Workbook book) => BookMarks.GetValue(book, static _ => Guid.NewGuid().ToString("N"));

    private bool CopyText()
    {
        if (_text is not { Editor: { HasSelection: true } e } || _book is null) return false;
        var data = new DataObject();
        var plain = e.Text.Plain(e.From, e.To);
        data.SetData(DataFormats.UnicodeText, plain);
        data.SetData(DataFormats.Text, plain);
        data.SetData(OwnText, string.Join('\0', MarkOf(_book), DrawingText.WritePiece(e.Text.Piece(e.From, e.To)), DrawingText.WritePiece(e.Text.Piece(e.From, e.To, _book.Theme))));
        if (_surface.WrittenText?.Text is IEditableText layout)
        {
            var content = ClipShapeText.Of(e.Text, layout, e.From, e.To);
            data.SetData(DataFormats.Html, ClipWriter.ForClipboard(ClipWriter.Html(content)));
            data.SetData(DataFormats.Rtf, ClipWriter.Rtf(content));
        }
        try
        {
            _options.SetClipboard(data);
            return true;
        }
        catch (System.Runtime.InteropServices.ExternalException)
        {
            return false; // another program holds the clipboard
        }
    }

    private void CutText()
    {
        if (CopyText()) _text!.Editor.Delete(back: false, word: false);
    }

    /// <summary>Puts text of the clipboard at the caret; false when there is none: a picture goes onto the sheet.</summary>
    private bool PasteText(TextPaste how = TextPaste.Usual)
    {
        if (Clipboarded() is not { } d || PieceIn(d, how) is not { } piece)
        {
            if (!CanPaste) return true;
            LeaveText();
            return false;
        }
        var e = _text!.Editor;
        var (from, to) = (e.From, e.To);
        if (piece.Count == 0) return true;
        e.Insert(piece);
        if (how == TextPaste.Plain && _pastedText is null || !HasLooks(d)) return true;
        _pastedText = (d, how, from, to, e.Text);
        ShowPasteChoice();
        return true;
    }

    private static bool HasLooks(IDataObject d) => d.GetDataPresent(OwnText) || !d.GetDataPresent(OwnFormat) && (d.GetDataPresent(DataFormats.Html) || d.GetDataPresent(DataFormats.Rtf));

    /// <summary>What a data object holds as a piece for the text being written; null = no text.</summary>
    private IReadOnlyList<ShapeTextParagraph>? PieceIn(IDataObject d, TextPaste how)
    {
        var e = _text!.Editor;
        var look = e.NextLook ?? e.Text.LookAt(e.From);
        if (how is TextPaste.Usual or TextPaste.Keep && d.GetData(OwnText) is string own && own.Split('\0') is [var book, var same, var other]
            && DrawingText.ReadPiece(book == MarkOf(_book!) ? same : other) is { } piece) return piece;
        if (how != TextPaste.Plain && HasLooks(d))
        {
            var content = d.GetData(DataFormats.Html) is string { Length: > 0 } html ? HtmlClip.Read(html) : d.GetData(DataFormats.Rtf) is string { Length: > 0 } rtf ? RtfClip.Read(rtf) : null;
            if (content is { IsEmpty: false } && ClipShapeText.PieceOf(content, e.Text, look, how == TextPaste.Keep) is var made && made.Any(static p => p.Text.Length > 0)) return made;
        }
        if (d.GetData(DataFormats.UnicodeText) is not string { Length: > 0 } plain) return null;
        // cells and lines of other programs end with an empty line
        if (d.GetDataPresent(OwnFormat)) plain = plain.TrimEnd('\r', '\n');
        var lines = plain.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n').Split('\n');
        return [.. lines.Select(l => new ShapeTextParagraph("", l.Length == 0 ? [] : [new ShapeTextPart(ShapeTextPartKind.Run, new string([.. l.Where(static c => c >= ' ' || c == '\t')]), look)], ""))];
    }

    // ───────────── the choice after pasting ─────────────

    private (IDataObject Data, TextPaste How, TextSpot From, TextSpot To, DrawingText After)? _pastedText;
    private Border? _pasteChoice;

    /// <summary>The ways offered beside pasted text, for tests.</summary>
    internal bool OffersTextPaste => _pasteChoice is not null;

    /// <summary>A small button beside what was pasted: the other ways to paste it, one click each. It goes with the next letter.</summary>
    private void ShowPasteChoice()
    {
        RemovePasteChoice();
        var now = _pastedText!.Value.How;
        if (now == TextPaste.Usual) now = _pastedText.Value.Data.GetDataPresent(OwnText) ? TextPaste.Keep : TextPaste.Match;
        var row = new StackPanel { Orientation = Orientation.Horizontal };
        void Way(TextPaste how, string icon, string text, string? keys = null)
        {
            var b = Office.Wpf.Viewing.Look.Tool(icon, _l[text], () => PasteTextAgain(how), 28, keys);
            b.IsChecked = now == how;
            row.Children.Add(b);
        }
        Way(TextPaste.Match, "paste.merge", "text.paste.match");
        Way(TextPaste.Keep, "paste.keep", "text.paste.keep");
        Way(TextPaste.Plain, "paste.text", "paste.text", Keys("pasteText", "Ctrl+Shift+V"));
        _pasteChoice = Office.Wpf.Viewing.Look.Panel(row, 3, 10);
        _overlay.Children.Add(_pasteChoice);
        _surface.UpdateLayout();
        PlacePasteChoice();
        ViewMotion.Appear(_pasteChoice, rise: 5, ms: 180);
    }

    private void PlacePasteChoice()
    {
        if (_pasteChoice is null || _surface.CaretRect is not { } r) return;
        _pasteChoice.Visibility = r.Bottom > 0 && r.Y < _surface.ActualHeight && r.Right > 0 && r.X < _surface.ActualWidth ? Visibility.Visible : Visibility.Hidden;
        Canvas.SetLeft(_pasteChoice, Math.Round(Math.Clamp(r.X + 8, 4, Math.Max(4, _surface.ActualWidth - 110))));
        Canvas.SetTop(_pasteChoice, Math.Round(Math.Clamp(r.Bottom + 8, 4, Math.Max(4, _surface.ActualHeight - 50))));
    }

    /// <summary>The same once more in another way: takes the place of what was pasted.</summary>
    internal void PasteTextAgain(TextPaste how)
    {
        if (_pastedText is not { } p || _text is not { } t || !ReferenceEquals(p.After, t.Editor.Text)) return;
        Undo();
        if (!ReferenceEquals(_text, t)) return;
        t.Editor.Select(p.From, p.To);
        if (PieceIn(p.Data, how) is not { } piece) return;
        t.Editor.Insert(piece);
        _pastedText = p with { How = how, After = t.Editor.Text };
        ShowPasteChoice();
        Focus();
    }

    private void ForgetPastedText()
    {
        if (_pastedText is { } p && ReferenceEquals(p.After, _text?.Editor.Text)) return;
        _pastedText = null;
        RemovePasteChoice();
    }

    private void RemovePasteChoice()
    {
        if (_pasteChoice is null) return;
        _overlay.Children.Remove(_pasteChoice);
        _pasteChoice = null;
    }

    internal List<object> TextMenu()
    {
        var e = _text!.Editor;
        List<object> m =
        [
            Item("cut", Cut, Keys("cut", "Ctrl+X"), e.HasSelection), Item("copy", Copy, Keys("copy", "Ctrl+C"), e.HasSelection), Item("paste", () => Paste(), Keys("paste", "Ctrl+V"), CanPaste),
            Item("paste.text", () => Paste(PasteKind.Text), Keys("pasteText", "Ctrl+Shift+V"), CanPaste),
            new Separator(), Item("text.selectAll", e.SelectAll, "Ctrl+A"),
        ];
        var fits = Item("object.fit", ToggleTextFit, null, FitsText is not null);
        fits.IsChecked = FitsText == true;
        m.Add(fits);
        return m;
    }

    /// <summary>Selects the whole text a shape has while somebody writes in it, else the cells around the active one.</summary>
    public void SelectEverything()
    {
        if (_text is { } t) t.Editor.SelectAll();
        else Selection?.SelectRegionOrAll();
    }

    // ───────────── looks ─────────────

    /// <summary>The selected drawing has text that can be formatted.</summary>
    public bool CanFormatText => !_readOnly && Overlay is null && _surface.SelectedObject is { } d && HoldsText(d);

    private (object? Element, TextSpot From, TextSpot To, string? Next, ShapeTextState? State) _textState;

    /// <summary>The look of the text in the selected shape, or of the part that is selected in it; null without such a shape.</summary>
    public ShapeTextState? TextState
    {
        get
        {
            if (_surface.SelectedObject is not { } d || !HoldsText(d)) return null;
            var e = _text?.Editor;
            var key = (Element: (object?)(_text is null ? d.Element : _surface.Written?.Element), From: e?.From ?? default, To: e?.To ?? default, Next: e?.NextLook);
            if (ReferenceEquals(_textState.Element, key.Element) && (_textState.From, _textState.To, _textState.Next) == (key.From, key.To, key.Next)) return _textState.State;
            _textState = (key.Element, key.From, key.To, key.Next, StateOfText(d, e));
            return _textState.State;
        }
    }

    private ShapeTextState StateOfText(SheetDrawing d, ShapeTextEditor? e)
    {
        List<LetterLook> looks = [];
        List<string> aligns = [];
        var anchor = "t";
        if (e is not null && _surface.WrittenText is { Text: IEditableText now })
        {
            looks.AddRange(e.NextLetters() is { } next ? [next] : now.LooksOf(e.From, e.To).Select(static x => x.Look));
            for (var i = e.From.Paragraph; i <= e.To.Paragraph; i++) aligns.Add(now.AlignOf(i));
            anchor = now.Content.Child("a:bodyPr")?["anchor"] ?? "t";
        }
        else if (_surface.PieceNow(d) is ITextHolder h)
            foreach (var text in h.Texts.Select(static t => t.Text).OfType<IEditableText>())
            {
                var end = text.Content.ChildrenNamed("a:p").Count() - 1;
                looks.AddRange(text.LooksOf(default, new TextSpot(Math.Max(0, end), int.MaxValue)).Select(static x => x.Look));
                for (var i = 0; i <= end; i++) aligns.Add(text.AlignOf(i));
                anchor = text.Content.Child("a:bodyPr")?["anchor"] ?? "t";
            }
        if (looks.Count == 0) return new ShapeTextState(null, null, false, false, "none", false, null, null, anchor);
        var first = looks[0];
        return new ShapeTextState(looks.All(l => l.Font == first.Font) ? first.Font : null, looks.All(l => l.Size.Equals(first.Size)) ? first.Size : null, looks.All(static l => l.Bold), looks.All(static l => l.Italic),
            looks.All(l => l.Underline == first.Underline) ? first.Underline : null, looks.All(static l => l.Strike), looks.All(l => l.Color == first.Color) ? first.Color : null,
            aligns.Count > 0 && aligns.All(a => a == aligns[0]) ? aligns[0] : null, anchor);
    }

    /// <summary>Changes the look of the selected letters, of what is typed next, or of all text in the selected shape.</summary>
    public void FormatText(Func<LetterLook, LetterChange> change)
    {
        if (_text is { } t) t.Editor.Format(change);
        else ChangeTexts((text, layout) =>
        {
            if (layout is null) return text.Format(default, text.End, change(new LetterLook("", 11, false, false, "none", false, Rgba.Black)));
            foreach (var (from, to, look) in layout.LooksOf(default, text.End)) text = text.Format(from, to, change(look));
            return text;
        });
    }

    /// <summary>"l", "ctr", "r", "just" for the paragraphs of the selection or the whole shape.</summary>
    public void AlignText(string how)
    {
        if (_text is { } t) t.Editor.Align(how);
        else ChangeTexts((text, _) => text.Align(0, text.Paragraphs.Count - 1, how));
    }

    /// <summary>The text at the top ("t"), in the middle ("ctr") or at the bottom ("b") of the shape.</summary>
    public void AnchorText(string how)
    {
        if (_surface.SelectedObject is not { } d) return;
        var paths = _text is { } t ? [t.Path] : TextPathsOf(d);
        Change(e => paths.Aggregate(e, (x, p) => x.SetTextAnchor(p, how)));
    }

    /// <summary>"bold", "italic", "underline", "strike": off when all letters have it already.</summary>
    public void ToggleText(string what)
    {
        if (TextState is not { } s) return;
        FormatText(what switch
        {
            "bold" => _ => new LetterChange { Bold = !s.Bold }, "italic" => _ => new LetterChange { Italic = !s.Italic },
            "strike" => _ => new LetterChange { Strike = !s.Strike }, _ => _ => new LetterChange { Underline = s.Underline is null or "none" ? "sng" : "none" },
        });
    }

    public void StepTextSize(int by) => FormatText(l => new LetterChange { Size = SheetCommands.NextSize(l.Size, by) });

    private void ChangeTexts(Func<DrawingText, IEditableText?, DrawingText> change)
    {
        if (_surface.SelectedObject is not { } d) return;
        if (TextPathsOf(d).Any(p => LocksText(ObjectEditor.At(d.Element!, p))))
        {
            Say("error.protected");
            return;
        }
        var texts = (_surface.PieceNow(d) as ITextHolder)?.Texts ?? [];
        var language = TypingLanguage;
        using var _ = Editor.Group("Edit.Object");
        var done = Change(e =>
        {
            foreach (var path in TextPathsOf(d))
            {
                var body = ObjectEditor.At(d.Element!, path) is { } shape ? ObjectEditor.TextBodyOf(shape) : null;
                var layout = texts.Select(static t => t.Text).OfType<IEditableText>().FirstOrDefault(x => ReferenceEquals(x.Content, body));
                e = e.SetText(path, change(e.TextOf(path, language), layout));
            }
            return e;
        });
        if (done) FollowText();
    }

    /// <summary>The selected shape follows the size of its text; null when that is no question (a group, no text).</summary>
    public bool? FitsText => _surface.SelectedObject is { Kind: DrawingKind.Shape, Element: { } e } && ObjectEditor.TextBodyOf(e)?.Child("a:bodyPr") is { } b ? b.Child("a:spAutoFit") is not null : null;

    public void ToggleTextFit()
    {
        if (FitsText is not { } on || _surface.SelectedObject is null) return;
        using var _ = Editor.Group("Edit.Object");
        if (Change(e => e.SetAutoFit([], !on)) && !on) FollowText();
    }
}
