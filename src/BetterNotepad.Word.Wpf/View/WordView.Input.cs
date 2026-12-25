using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.View.Input;
using BetterNotepad.Word.Wpf.View.Objects;

namespace BetterNotepad.Word.Wpf.View;

// Keyboard and mouse: what a key or click means; the work is done by the editor, the drags and the commands.
public sealed partial class WordView
{
    private InputWindow _input = null!;
    private Drag? _drag;
    private DateTime _pressed;

    private void ConnectInput()
    {
        _input = new InputWindow(_surface);
        InputMethod.SetIsInputMethodEnabled(_surface, true);
        _surface.AllowDrop = true;
        _surface.TextInput += (_, e) => OnText(e);
        _surface.KeyDown += (_, e) => OnKey(e);
        _surface.KeyUp += (_, e) =>
        {
            if (e.Key is Key.LeftCtrl or Key.RightCtrl) UpdateCursor(Mouse.GetPosition(_surface));
        };
        _surface.MouseLeftButtonDown += (_, e) => OnPress(e);
        _surface.MouseMove += (_, e) => OnPointer(e);
        _surface.MouseLeftButtonUp += (_, e) => OnRelease(e);
        _surface.MouseLeave += (_, _) =>
        {
            if (_drag is null) ForgetHover();
        };
        _surface.LostMouseCapture += (_, _) =>
        {
            if (_drag is { IsEnding: false }) CancelDrag();
        };
        _surface.MouseRightButtonUp += (_, e) => OnContext(e);
        _surface.GotKeyboardFocus += (_, _) =>
        {
            _input.Focused();
            UpdateCaret();
            _surface.RedrawOver();
        };
        _surface.LostKeyboardFocus += (_, _) =>
        {
            _input.Unfocused();
            Editor.Seal();
            UpdateCaret();
            _surface.RedrawOver();
        };
        // from parts over the page (an equation, the find bar) Esc leads back to it
        _overlay.KeyDown += (_, e) =>
        {
            if (e.Key == Key.Escape && CloseTopPart()) e.Handled = true;
        };
        PreviewMouseWheel += (_, e) => OnWheel(e);
        _surface.DragEnter += (_, e) => OnDragAbove(e);
        _surface.DragOver += (_, e) => OnDragAbove(e);
        _surface.DragLeave += (_, _) => EndDropPreview();
        _surface.Drop += (_, e) => OnDropped(e);
    }

    /// <summary>Puts the keyboard into the document.</summary>
    public void FocusDocument() => _surface.Focus();

    private void PlaceInputWindow()
    {
        if (_surface.IsKeyboardFocused && CaretPlace is { } c && c.Page < _surface.Stack.Count) _input.Place(_surface.ToSurface(c.Page, c.OnPage));
    }

    private void OnWheel(MouseWheelEventArgs e)
    {
        // lists, cards and dialogs over the pages scroll themselves
        if (e.OriginalSource is DependencyObject d && !ReferenceEquals(d, _surface) && ScrollsItself(d)) return;
        e.Handled = true;
        var mods = Keyboard.Modifiers;
        if (mods.HasFlag(ModifierKeys.Control)) SetZoom(_surface.Zoom * Math.Pow(1.1, e.Delta / 120.0), WordZoomMode.Free, e.GetPosition(_surface));
        else if (mods.HasFlag(ModifierKeys.Shift)) _surface.MoveTo(_surface.OffsetX - e.Delta, _surface.OffsetY);
        else Wheel(e.Delta);
    }

    // ───────────── typing ─────────────

    private void OnText(TextCompositionEventArgs e)
    {
        if (e.Text.Length == 0 || e.Text[0] < ' ' || e.Text[0] == '\u007F') return;
        e.Handled = true;
        Type(e.Text);
    }

    /// <summary>Text from the keyboard, with the smart replacements that are switched on.</summary>
    public void Type(string text)
    {
        if (!Writable()) return;
        ForgetPaste();
        // typing with a shape selected writes into it; next to a selected picture it must not throw the picture away
        if (SelectedObject is { } o && !EditTextBox(o.At)) Select(new DocRange(o.At.At(o.At.Offset + 1)));
        _follow = true;
        TypeSmart(text);
    }

    /// <summary>False (with a hint) when the document is locked.</summary>
    private bool Writable()
    {
        if (CanEdit) return true;
        _services.Notify(Labels["readonly"], false);
        return false;
    }

    private void OnKey(KeyEventArgs e)
    {
        var key = e.Key == Key.System ? e.SystemKey : e.Key == Key.ImeProcessed ? Key.None : e.Key;
        if (HandleKey(key, Keyboard.Modifiers)) e.Handled = true;
        else if (key is Key.LeftCtrl or Key.RightCtrl) UpdateCursor(Mouse.GetPosition(_surface));
    }

    /// <summary>Runs what a key means here; false = not ours. Tests call it without a keyboard.</summary>
    internal bool HandleKey(Key key, ModifierKeys mods)
    {
        bool ctrl = mods.HasFlag(ModifierKeys.Control), shift = mods.HasFlag(ModifierKeys.Shift), alt = mods.HasFlag(ModifierKeys.Alt);
        // AltGr is Ctrl+Alt: letters such as ą and ł come as text
        if (ctrl && alt || key == Key.None) return false;
        if (key == Key.Escape && Escape()) return true;
        if (_drag is not null) return false;
        if (!alt && Navigate(key, ctrl, shift)) return true;
        if (_services.AppKey?.Invoke(key, mods) == true) return false;
        if (Shortcuts.TryGetValue((key, mods), out var command))
        {
            RunCommand(command.Id, command.Value);
            return true;
        }
        switch (key)
        {
            case Key.Back when !alt:
                if (Writable()) Edit(() => Editor.Backspace(ctrl));
                return true;
            case Key.Delete when !alt && !(shift && !ctrl):
                if (Writable()) Edit(() => Editor.DeleteForward(ctrl));
                return true;
            case Key.Enter when !ctrl && !alt:
                if (!Writable()) return true;
                if (SelectedObject is { Object: MathObject } m)
                {
                    EditEquation(m.At);
                    return true;
                }
                if (!shift && SelectedObject is { } shape && EditTextBox(shape.At)) return true;
                Edit(shift ? Editor.InsertLineBreak : EnterParagraph);
                return true;
            case Key.F2 when mods == ModifierKeys.None && SelectedObject is { } chosen:
                if (chosen.Object is not MathObject) EditTextBox(chosen.At);
                else if (Writable()) EditEquation(chosen.At);
                return true;
            case Key.Tab when !ctrl && !alt:
                TabKey(shift);
                return true;
            case Key.Apps or Key.F10 when key == Key.Apps || shift:
                OpenContextAtCaret();
                return true;
        }
        return false;
    }

    /// <summary>An editing step from the keyboard: the caret stays in sight.</summary>
    private void Edit(Action step)
    {
        ForgetPaste();
        _follow = true;
        step();
        FollowCaret();
    }

    private void TabKey(bool back)
    {
        if (NextObject(back)) return;
        if (!CanEdit)
        {
            if (!Editor.Caret.Path.InTable) return;
        }
        if (Editor.Caret.Path.InTable && Document.CellsOf(Editor.Selection) is null && SelectedObject is null)
        {
            // from cell to cell; behind the last one a new row begins
            if (CanEdit) Edit(() => Editor.NextCell(back));
            return;
        }
        var p = Document.ParagraphAt(Editor.Caret);
        var list = Document.Styles.Resolve(p.Props).NumId > 0;
        if (list && Editor.Caret.Offset == 0 || Editor.Selection.Start.Path != Editor.Selection.End.Path)
        {
            if (list) Edit(() => Editor.ChangeListLevel(back ? -1 : 1));
            else Edit(() => Editor.ChangeIndent(!back));
            return;
        }
        if (!back) Type("\t");
    }

    private bool Navigate(Key key, bool ctrl, bool shift)
    {
        var d = Document;
        var s = Editor.Selection;
        var c = Editor.Caret;
        switch (key)
        {
            case Key.Left:
                // without Shift a selection only collapses
                MoveCaret(!shift && !s.IsEmpty && !ctrl ? s.Start : ctrl ? CaretWalk.WordLeft(d, c) : CaretWalk.Left(d, c), shift);
                return true;
            case Key.Right:
                MoveCaret(!shift && !s.IsEmpty && !ctrl ? s.End : ctrl ? CaretWalk.WordRight(d, c) : CaretWalk.Right(d, c), shift);
                return true;
            case Key.Up when ctrl: MoveCaret(CaretWalk.ParagraphUp(d, c), shift); return true;
            case Key.Down when ctrl: MoveCaret(CaretWalk.ParagraphDown(d, c), shift); return true;
            case Key.Up or Key.Down: MoveUpDown(key == Key.Down, shift); return true;
            case Key.PageUp or Key.PageDown when !ctrl: MoveByPage(key == Key.PageDown, shift); return true;
            case Key.PageUp or Key.PageDown: PageJump(key == Key.PageDown); return true;
            case Key.Home when ctrl: MoveCaret(d.Start(c.Story), shift); return true;
            case Key.End when ctrl: MoveCaret(d.End(c.Story), shift); return true;
            case Key.Home or Key.End:
                if (Layout?.LineEdge(c, key == Key.End, _lineEnd, _page) is { } m) MoveCaret(m.Position, shift, m.LineEnd, m.Page);
                return true;
        }
        return false;
    }

    /// <summary>Ctrl+Page Up / Down: the top of the page before or after.</summary>
    private void PageJump(bool down)
    {
        var page = Math.Clamp(CurrentPage + (down ? 1 : -1), 0, _host.Pages.Count - 1);
        if (Layout is not { } l || page < 0) return;
        ScrollToPage(page);
        var hit = l.HitTest(page, l.Pages.Count > page ? l.Pages[page].Body.TopLeft : default);
        if (hit.Kind != HitKind.None) Select(new DocRange(hit.Position));
    }

    /// <summary>Esc ends one thing at a time: a drag, an open panel, the picture selection, writing in a box (the box is selected then), header editing.</summary>
    private bool Escape()
    {
        if (_drag is not null)
        {
            CancelDrag();
            return true;
        }
        if (CloseTopPart()) return true;
        if (_painter is not null)
        {
            StopPainter();
            return true;
        }
        if (SelectedObject is { } o)
        {
            Select(new DocRange(o.At));
            return true;
        }
        if (LeaveBox()) return true;
        if (Editor.Caret.Story.Kind is StoryKind.Header or StoryKind.Footer)
        {
            LeaveHeader();
            return true;
        }
        if (Editor.Caret.Story.Kind is StoryKind.Footnote or StoryKind.Endnote)
        {
            JumpNote();
            return true;
        }
        return false;
    }

    // ───────────── mouse ─────────────

    private void OnPress(MouseButtonEventArgs e)
    {
        e.Handled = true;
        _surface.Focus();
        _pressed = DateTime.UtcNow;
        Press(e.GetPosition(_surface), e.ClickCount, Keyboard.Modifiers);
        if (_drag is not null && !_surface.CaptureMouse()) CancelDrag();
    }

    /// <summary>The left button goes down at a place of the surface.</summary>
    internal void Press(Point at, int clicks, ModifierKeys mods)
    {
        StopGlide();
        CancelDrag();
        // what is clicked on has to be what is there now
        _host.WaitForPages();
        CloseFloating();
        ForgetPaste();
        CloseMath(true);
        if (Layout is not { } l) return;
        if (PressObject(at, clicks) || PressTable(at, clicks)) return;
        var (page, p) = _surface.ToPage(at);
        if (page < 0 || page >= l.Pages.Count) return;
        var scope = ScopeOf(Editor.Caret.Story);
        var hit = l.HitTest(page, p, scope, Boxes);

        // a double click into the margin opens the header or footer; one into the text closes it
        if (clicks == 2 && scope == HitScope.Body && (hit.InHeaderArea || hit.InFooterArea) && hit.Kind != HitKind.Float && hit.Position.Story.Kind != StoryKind.TextBox)
        {
            OpenHeader(page, hit.InFooterArea);
            return;
        }
        // a box of a header may lie in the middle of the page
        if (scope == HitScope.HeaderFooter && !hit.InHeaderArea && !hit.InFooterArea && hit.Kind != HitKind.Float && hit.Position.Story.Kind != StoryKind.TextBox)
        {
            if (clicks < 2) return;
            LeaveHeader(l.HitTest(page, p) is { Kind: HitKind.Text } body ? body.Position : null);
            return;
        }
        if (clicks == 1 && mods == ModifierKeys.None && scope == HitScope.Body && PressNumber(page, p)) return;
        // a selected picture behind the text is dragged by any place of it; a mere click still goes to the text on top
        if (clicks == 1 && mods == ModifierKeys.None && CanEdit && hit.Kind == HitKind.Text && SelectedPlace is { Float.BehindText: true } behind && behind.Page == page && behind.Bounds.Contains(p) && LayoutOf(behind.At) is { } layout)
        {
            Begin(new MoveDrag(this, at, behind, layout) { Clicked = () => Select(new DocRange(hit.Position), hit.LineEnd) });
            return;
        }
        if (hit.Kind == HitKind.None) return;
        _page = page;
        if (hit is { Kind: HitKind.Object, Object.Object: DrawingObject or MathObject } or { Kind: HitKind.Float })
        {
            PressDrawing(hit, page, p, at, clicks, mods);
            return;
        }
        if (clicks == 1 && mods.HasFlag(ModifierKeys.Control) && FollowLink(hit)) return;
        if (clicks == 2 && hit.Object?.Object is NoteReference or NoteNumber)
        {
            JumpNote(hit);
            return;
        }
        if (clicks == 1 && _painter is null && CanEdit && !mods.HasFlag(ModifierKeys.Shift) && IsInSelection(hit, page, p))
        {
            Begin(new MoveTextDrag(this, at, hit));
            return;
        }
        var unit = hit.LeftOfText ? clicks switch { 1 => SelectionUnit.Line, 2 => SelectionUnit.Paragraph, _ => SelectionUnit.All } : (clicks % 4) switch { 2 => SelectionUnit.Word, 3 => SelectionUnit.Paragraph, _ => SelectionUnit.Character };
        if (unit == SelectionUnit.Character && mods.HasFlag(ModifierKeys.Control)) unit = SelectionUnit.Sentence;
        if (unit == SelectionUnit.All)
        {
            SelectAll();
            return;
        }
        Begin(new SelectDrag(this, at, hit, unit, mods.HasFlag(ModifierKeys.Shift)));
    }

    private bool IsInSelection(HitResult hit, int page, Point p)
    {
        var s = Editor.Selection;
        if (s.IsEmpty || hit.Position.Story != s.Story || Layout is not { } l) return false;
        if (Document.CellsOf(s) is { } cells) return CellsOn(l.Pages[page], s.Story, cells.Table, cells.Cells).Any(c => c.Bounds.Contains(ParagraphBox.Back(c.Table.Map, p)));
        return hit.Position >= s.Start && hit.Position <= s.End && l.Cover(s.Start, s.End, page, page).Any(r => r.Bounds.Contains(r.Line.Paragraph.FromPage(p)));
    }

    private void OnPointer(MouseEventArgs e)
    {
        var at = e.GetPosition(_surface);
        if (_drag is null)
        {
            UpdateCursor(at);
            return;
        }
        if (e.LeftButton != MouseButtonState.Pressed)
        {
            CancelDrag();
            return;
        }
        Pointer(at, Keyboard.Modifiers);
    }

    /// <summary>The pointer moves with the button down.</summary>
    internal void Pointer(Point at, ModifierKeys mods) => _drag?.Update(at, mods);

    private void OnRelease(MouseButtonEventArgs e)
    {
        e.Handled = true;
        Release(e.GetPosition(_surface));
        if (_surface.IsMouseCaptured) _surface.ReleaseMouseCapture();
        UpdateCursor(e.GetPosition(_surface));
    }

    internal void Release(Point at)
    {
        if (_drag is not { } d) return;
        d.IsEnding = true;
        d.Finish(at);
        _drag = null;
        d.StopScrolling();
        _surface.RedrawTop();
        UpdateObjectParts();
    }

    private void Begin(Drag drag)
    {
        _drag = drag;
        drag.Start();
    }

    private void CancelDrag()
    {
        if (_drag is not { } d) return;
        _drag = null;
        d.IsEnding = true;
        d.StopScrolling();
        d.Cancel();
        if (_surface.IsMouseCaptured) _surface.ReleaseMouseCapture();
        _surface.RedrawTop();
        UpdateObjectParts();
    }

    /// <summary>The pointer moves without a button.</summary>
    internal void Hover(Point at) => UpdateCursor(at);

    private void UpdateCursor(Point at)
    {
        if (Layout is not { } l || !new Rect(_surface.RenderSize).Contains(at))
        {
            ForgetHover();
            return;
        }
        if (HoverObject(at) is { } c || HoverTable(at) is { } t && (c = t) is not null)
        {
            _surface.Cursor = c;
            HideLinkCard();
            return;
        }
        var (page, p) = _surface.ToPage(at);
        if (page < 0 || page >= l.Pages.Count || !new Rect(0, 0, l.Pages[page].Width, l.Pages[page].Height).Contains(p))
        {
            _surface.Cursor = Cursors.Arrow;
            HideLinkCard();
            return;
        }
        var hit = l.HitTest(page, p, ScopeOf(Editor.Caret.Story), Boxes);
        var link = LinkUnder(hit);
        HoverLink(link, page, hit);
        HoverCorrection(page, p);
        var broken = hit.Character >= 0 && BrokenReferences(l.Pages[page]).Any(b => b.Box.Path == hit.Position.Path && b.Box.Story == hit.Position.Story && hit.Character >= b.From && hit.Character < b.To);
        _surface.ToolTip = broken ? Labels["reference.broken"] : null;
        if (_painter is not null) _surface.Cursor = Cursors.Pen;
        else if (link is not null && Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) _surface.Cursor = Cursors.Hand;
        else if (hit is { Kind: HitKind.Object, Object.Object: DrawingObject } or { Kind: HitKind.Float }) _surface.Cursor = Cursors.SizeAll;
        else if (IsInSelection(hit, page, p)) _surface.Cursor = Cursors.Arrow;
        else _surface.Cursor = hit.LeftOfText ? LineCursor : Cursors.IBeam;
    }

    /// <summary>The arrow leaning to the right that selects whole lines.</summary>
    private static Cursor LineCursor => Cursors.UpArrow;
}
