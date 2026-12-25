using System.Windows;
using System.Windows.Input;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Wpf.View.Input;
using BetterNotepad.Slides.Wpf.View.Objects;

namespace BetterNotepad.Slides.Wpf.View;

// Keyboard and mouse: what a key or click means; the work is done by the editor, the drags and the commands.
public sealed partial class SlidesView
{
    private InputWindow _input = null!;
    private SlideDrag? _drag;

    private void ConnectInput()
    {
        _input = new InputWindow(_surface);
        InputMethod.SetIsInputMethodEnabled(_surface, true);
        _surface.AllowDrop = true;
        _surface.TextInput += (_, e) => OnText(e);
        _surface.KeyDown += (_, e) => OnKey(e);
        _surface.KeyUp += (_, e) =>
        {
            if (e.Key is Key.LeftCtrl or Key.RightCtrl or Key.LeftShift or Key.RightShift or Key.System) FollowModifiers();
        };
        _surface.MouseLeftButtonDown += (_, e) => OnPress(e);
        _surface.MouseDown += (_, e) =>
        {
            if (e.ChangedButton == MouseButton.Middle) StartPan(e);
        };
        _surface.MouseMove += (_, e) => OnPointer(e);
        _surface.MouseLeave += (_, _) => MarkRulers(null);
        _surface.MouseLeftButtonUp += (_, e) => OnRelease(e);
        _surface.MouseUp += (_, e) =>
        {
            if (e.ChangedButton == MouseButton.Middle) OnRelease(e);
        };
        _surface.MouseLeave += (_, _) => ForgetHover();
        _surface.LostMouseCapture += (_, _) =>
        {
            if (_drag is { IsEnding: false }) CancelDrag();
        };
        _surface.MouseRightButtonUp += (_, e) => OnContext(e);
        _surface.GotKeyboardFocus += (_, _) =>
        {
            _input.Focused();
            // the keyboard came back from the notes: the slide is written on again
            if (IsInNotes && FrontSlide is { } s) Editor.SelectPage(s.Part);
            UpdateCaret();
            _surface.RedrawOver();
            _surface.RedrawTop();
        };
        _surface.LostKeyboardFocus += (_, _) =>
        {
            _input.Unfocused();
            Editor.Seal();
            UpdateCaret();
            _surface.RedrawOver();
        };
        // from parts over the slide (an equation, the find bar) Esc leads back to it
        _overlay.KeyDown += (_, e) =>
        {
            if (e.Key == Key.Escape && CloseTopPart()) e.Handled = true;
        };
        _middle.PreviewMouseWheel += (_, e) => OnWheel(e);
        _surface.DragEnter += (_, e) => OnDragAbove(e);
        _surface.DragOver += (_, e) => OnDragAbove(e);
        _surface.DragLeave += (_, _) => EndDropMark();
        _surface.Drop += (_, e) => OnDropped(e);
    }

    /// <summary>Puts the keyboard onto the slide.</summary>
    public void FocusDocument()
    {
        if (_mode == SlidesViewMode.Sorter && _sorter is not null) _sorter.Focus();
        else _surface.Focus();
    }

    // ───────────── keyboard ─────────────

    private void OnText(TextCompositionEventArgs e)
    {
        if (e.Text.Length == 0 || e.Text[0] < ' ' || e.Text[0] == '\u007F') return;
        e.Handled = true;
        Type(e.Text);
    }

    private void OnKey(KeyEventArgs e)
    {
        var key = e.Key == Key.System ? e.SystemKey : e.Key == Key.ImeProcessed ? Key.None : e.Key;
        if (HandleKey(key, Keyboard.Modifiers)) e.Handled = true;
        else if (key is Key.LeftCtrl or Key.RightCtrl or Key.LeftShift or Key.RightShift or Key.LeftAlt or Key.RightAlt) FollowModifiers();
    }

    /// <summary>A modifier changed while something is dragged: the drag shows it at once; otherwise the cursor may be another one.</summary>
    private void FollowModifiers()
    {
        var at = Mouse.GetPosition(_surface);
        if (_drag is { } d) d.Update(at, Keyboard.Modifiers);
        else UpdateCursor(at);
    }

    /// <summary>Runs what a key means on the slide or in the notes; false = not ours. Tests call it without a keyboard.</summary>
    internal bool HandleKey(Key key, ModifierKeys mods)
    {
        bool ctrl = mods.HasFlag(ModifierKeys.Control), shift = mods.HasFlag(ModifierKeys.Shift), alt = mods.HasFlag(ModifierKeys.Alt);
        // AltGr is Ctrl+Alt: letters such as ą and ł come as text
        if (ctrl && alt || key == Key.None) return false;
        if (key == Key.Escape && Escape()) return true;
        if (_drag is not null) return false;
        if (Editor.Selection.Text is not null)
        {
            if (!alt && Navigate(key, ctrl, shift)) return true;
        }
        else if (ObjectKey(key, ctrl, shift, alt)) return true;
        if (_services.AppKey?.Invoke(key, mods) == true) return false;
        if (ShortcutOf(key, mods) is { } command)
        {
            RunCommand(command.Id, command.Value);
            return true;
        }
        return EditKey(key, ctrl, shift, alt);
    }

    private bool EditKey(Key key, bool ctrl, bool shift, bool alt)
    {
        var writing = Editor.Selection.Text is not null;
        switch (key)
        {
            case Key.Back when !alt:
                if (writing) Edit(() => Editor.Backspace(ctrl));
                else if (Editor.Selection.Cells is not null || SelectedIds.Count > 0) Edit(() => Editor.DeleteSelection());
                return true;
            case Key.Delete when !alt && !shift:
                if (writing) Edit(() => Editor.DeleteForward(ctrl));
                else if (Editor.Selection.Cells is not null || SelectedIds.Count > 0) Edit(() => Editor.DeleteSelection());
                return true;
            case Key.Enter when ctrl && !alt && !shift:
                NextPlaceholder();
                return true;
            case Key.Enter when !ctrl && !alt:
                // on a selected shape: its whole text is selected, typing replaces it
                if (!writing)
                {
                    if (OnlyShape is { } s && Writable()) OpenShape(s, all: true);
                }
                else if (shift) Edit(Editor.InsertLineBreak);
                else Edit(EnterParagraph);
                return true;
            case Key.Tab when !ctrl && !alt:
                if (writing) TabKey(shift);
                else StepShape(shift);
                return true;
            case Key.Tab when ctrl && !alt && !shift && Editor.Selection.Text is { Text.InCell: true }:
                Type("\t");
                return true;
            case Key.F2 when !ctrl && !alt && !shift:
                // between the object and its text
                if (writing && !IsInNotes) SelectShapes([.. SelectedIds]);
                else if (OnlyShape is { } o) OpenShape(o, all: false);
                return true;
            case Key.Apps or Key.F10 when key == Key.Apps || shift:
                OpenContextAtSelection();
                return true;
        }
        return false;
    }

    /// <summary>An editing step: nothing in a locked presentation; the caret stays in sight.</summary>
    internal void Edit(Action step)
    {
        if (!Writable()) return;
        ForgetPaste();
        _lineEnd = false;
        Do(step);
        _goal = null;
        UpdateCaret();
        FollowCaret();
    }

    private void TabKey(bool back)
    {
        if (Editor.Selection.Text is not { } t) return;
        if (t.Text.InCell)
        {
            if (CanEdit) Edit(() => Editor.NextCell(back));
            return;
        }
        // at the start of a paragraph, or over several, Tab changes the level
        if (t.IsEmpty && t.Start.Offset == 0 || t.Start.Paragraph != t.End.Paragraph) Edit(() => Editor.ChangeLevel(back ? -1 : 1));
        else if (!back) Type("\t");
    }

    private bool Navigate(Key key, bool ctrl, bool shift)
    {
        if (Editor.Selection.Text is not { } t || Editor.TextOf(t.Text) is not { } body) return false;
        var at = t.Focus;
        switch (key)
        {
            case Key.Left:
                // without Shift a selection only collapses
                MoveCaret(!shift && !t.IsEmpty && !ctrl ? t.Start : ctrl ? TextWalk.WordLeft(body, at) : TextWalk.Left(body, at), shift);
                return true;
            case Key.Right:
                MoveCaret(!shift && !t.IsEmpty && !ctrl ? t.End : ctrl ? TextWalk.WordRight(body, at) : TextWalk.Right(body, at), shift);
                return true;
            case Key.Up when ctrl: MoveCaret(TextWalk.ParagraphUp(at), shift); return true;
            case Key.Down when ctrl: MoveCaret(TextWalk.ParagraphDown(body, at), shift); return true;
            case Key.Up or Key.Down: MoveUpDown(key == Key.Down ? 1 : -1, shift); return true;
            case Key.Home when ctrl: MoveCaret(TextWalk.Start(t.Text), shift); return true;
            case Key.End when ctrl: MoveCaret(TextWalk.End(body, t.Text), shift); return true;
            case Key.Home or Key.End: MoveToLineEdge(key == Key.End, shift); return true;
            case Key.PageUp or Key.PageDown when !shift: StepSlide(key == Key.PageDown ? 1 : -1); return true;
        }
        return false;
    }

    /// <summary>Keys while objects (or nothing) are selected.</summary>
    private bool ObjectKey(Key key, bool ctrl, bool shift, bool alt)
    {
        var chosen = SelectedIds.Count > 0;
        switch (key)
        {
            case Key.PageUp or Key.PageDown when !alt && !shift: StepSlide(key == Key.PageDown ? 1 : -1); return true;
            case Key.Home or Key.End when !alt && !shift && (ctrl || !chosen): GoToSlide(key == Key.Home ? 0 : Document.Slides.Length - 1); return true;
            case Key.Left or Key.Right when alt && !shift && chosen: Edit(() => Editor.RotateShapes(key == Key.Right ? 15 : -15)); return true;
            case Key.Left or Key.Right or Key.Up or Key.Down when !alt && chosen:
                if (Editor.Selection.Cells is not null && MoveCells(key, shift)) return true;
                if (!CanEdit) return true;
                if (shift) Grow(key, ctrl);
                else Nudge(key, ctrl);
                return true;
            case Key.Left or Key.Up when !alt && !shift && !ctrl: StepSlide(-1); return true;
            case Key.Right or Key.Down when !alt && !shift && !ctrl: StepSlide(1); return true;
        }
        return false;
    }

    /// <summary>Esc ends one thing at a time: a drag, a preview, an open part, a tool, the text, the selection.</summary>
    private bool Escape()
    {
        if (_drag is not null)
        {
            CancelDrag();
            return true;
        }
        if (StopPlaying() || CloseTopPart() || EndTool()) return true;
        if (Editor.Selection.Text is not null)
        {
            // out of a cell to the table, out of a text to its shape, out of the notes to the slide
            if (IsInNotes) _surface.Focus();
            else SelectShapes([.. SelectedIds]);
            return true;
        }
        if (SelectedIds is [var one] && Front?.GroupsAround(one) is { Count: > 0 } groups)
        {
            Choose(groups[^1].Id, false);
            return true;
        }
        if (SelectedIds.Count == 0) return false;
        SelectShapes([]);
        return true;
    }

    // ───────────── mouse ─────────────

    private void OnPress(MouseButtonEventArgs e)
    {
        e.Handled = true;
        _surface.Focus();
        Press(e.GetPosition(_surface), e.ClickCount, Keyboard.Modifiers);
        if (_drag is not null && !_surface.CaptureMouse()) CancelDrag();
    }

    private void StartPan(MouseButtonEventArgs e)
    {
        e.Handled = true;
        CancelDrag();
        Begin(new PanDrag(this, e.GetPosition(_surface)));
        if (!_surface.CaptureMouse()) CancelDrag();
    }

    private void OnPointer(MouseEventArgs e)
    {
        var at = e.GetPosition(_surface);
        MarkRulers(at);
        if (_drag is null) UpdateCursor(at);
        else if (e.LeftButton != MouseButtonState.Pressed && e.MiddleButton != MouseButtonState.Pressed) CancelDrag();
        else Pointer(at, Keyboard.Modifiers);
    }

    /// <summary>The pointer moves with the button down.</summary>
    internal void Pointer(Point at, ModifierKeys mods) => _drag?.Update(at, mods);

    private void OnRelease(MouseButtonEventArgs e)
    {
        e.Handled = true;
        Release(e.GetPosition(_surface), Keyboard.Modifiers);
        if (_surface.IsMouseCaptured) _surface.ReleaseMouseCapture();
        UpdateCursor(e.GetPosition(_surface));
    }

    internal void Release(Point at, ModifierKeys mods)
    {
        if (_drag is not { } d) return;
        d.IsEnding = true;
        d.StopScrolling();
        _drag = null;
        d.Finish(at, mods);
        EndDrag();
        // a mere click on an equation: it is written in its place
        if (d is SelectTextDrag && mods == ModifierKeys.None && Editor.Selection.Text is { IsEmpty: true } && EquationUnder(at) is { } equation) EditEquation(equation, at);
    }

    private void CancelDrag()
    {
        if (_drag is not { } d) return;
        d.IsEnding = true;
        d.StopScrolling();
        _drag = null;
        d.Cancel();
        if (_surface.IsMouseCaptured) _surface.ReleaseMouseCapture();
        EndDrag();
    }

    private void EndDrag()
    {
        Tip = null;
        Snapped = Snap.None;
        _surface.PutDown();
        EndTrying();
        UpdateCaret();
        PlaceParts();
        _surface.RedrawTop();
    }

    internal void Begin(SlideDrag drag)
    {
        _drag = drag;
        drag.Start();
    }

    /// <summary>The left button goes down at a place of the surface.</summary>
    internal void Press(Point at, int clicks, ModifierKeys mods)
    {
        StopGlide();
        CancelDrag();
        StopPlaying();
        CloseFloating();
        ForgetPaste();
        if (PressTool(at, mods)) return;
        CloseMath(true);
        if (_scene is not { } scene) return;
        var page = _surface.Geometry.ToPage(at);
        if (clicks == 1 && PressHandle(at, mods) || PressMark(at, clicks)) return;
        var hits = ShapeHits.At(scene, page, 4 / _surface.Geometry.Scale);
        if (hits.Count == 0)
        {
            Begin(new MarqueeDrag(this, at, mods.HasFlag(ModifierKeys.Shift) || mods.HasFlag(ModifierKeys.Control)));
            return;
        }
        if (mods.HasFlag(ModifierKeys.Alt) && clicks == 1)
        {
            // what lies below the selected one, and after the last one the first again
            Choose(hits[(hits.FindIndex(h => SelectedIds.Contains(h.Id)) + 1) % hits.Count].Id, false);
            Begin(new MoveDrag(this, at));
            return;
        }
        var hit = hits[0];
        // a selected shape is dragged by any place of it, also where another one lies on top
        if (clicks == 1 && mods == ModifierKeys.None && hits.FindIndex(h => SelectedIds.Contains(h.Id)) is > 0 and var below && !IsOnText(hit)) hit = hits[below];
        PressShape(hit, at, page, clicks, mods);
    }

    private void PressShape(ShapeHit hit, Point at, Point page, int clicks, ModifierKeys mods)
    {
        bool shift = mods.HasFlag(ModifierKeys.Shift), ctrl = mods.HasFlag(ModifierKeys.Control);
        var selected = SelectedIds;
        var inGroup = hit.Top.Shape is GroupShape;
        // the group (or something in it) is selected already: the click goes to the member
        var member = inGroup && (selected.Contains(hit.Id) || selected.Any(s => Front!.GroupsAround(s).Any(g => g.Id == hit.Id)));
        var id = member ? hit.Piece.Shape.Id : hit.Id;
        if (clicks == 1 && ctrl && FollowLink(hit, page)) return;
        // Shift in the text that is being written extends the selected text
        if (clicks == 1 && (shift || ctrl) && !(shift && IsWriting && selected.Contains(hit.Piece.Shape.Id)))
        {
            // Ctrl may also begin a copy: what is selected goes only when nothing was dragged
            var was = selected.Contains(hit.Id);
            if (!was) Choose(hit.Id, true);
            Begin(new MoveDrag(this, at) { Clicked = was ? () => Choose(hit.Id, true) : null });
            return;
        }
        if (clicks >= 2)
        {
            if (TextUnder(hit) is { } text) StartSelecting(text, at, clicks, false);
            else
            {
                Choose(id, false);
                OpenShape(hit.Piece.Shape, all: false);
            }
            return;
        }
        if ((!inGroup || member) && hit.Piece.Shape is TableShape && PressTable(hit, at, mods)) return;
        if ((!inGroup || member) && IsOnText(hit) && TextUnder(hit) is { } under)
        {
            StartSelecting(under, at, clicks, shift);
            return;
        }
        if (selected.Contains(id) || member && selected.Contains(hit.Id))
        {
            // several are dragged together; a mere click chooses this one alone
            Begin(new MoveDrag(this, at) { Clicked = selected.Count > 1 || !selected.Contains(id) ? () => Choose(id, false) : null });
            return;
        }
        Choose(id, false);
        Begin(new MoveDrag(this, at));
    }

    /// <summary>The text a double click at this place goes into; null = the shape has none.</summary>
    private TextRef? TextUnder(ShapeHit hit)
    {
        if (Front is not { } page) return null;
        if (hit.Piece.Shape is AutoShape s) return s.Locks.HasFlag(ShapeLocks.Text) ? null : new TextRef(page.Part, s.Id);
        return hit.Piece is { Shape: TableShape t, Table: { } cells } && cells.HitTest(hit.Local) is { } c ? new TextRef(page.Part, t.Id, c.Row, c.Column) : null;
    }

    /// <summary>
    /// Does a click here go into the text? In a text box anywhere but at its edge; in a filled shape only on the letters, so that the
    /// rest of it moves the shape.
    /// </summary>
    private bool IsOnText(ShapeHit hit)
    {
        if (hit.Piece.Shape is TableShape) return true;
        if (hit.Piece.Shape is not AutoShape s || s.Locks.HasFlag(ShapeLocks.Text) || _wanted is not { } w) return false;
        if (IsWriting && SelectedIds.Contains(s.Id)) return !IsAtEdge(hit);
        var empty = s.Text is null or { IsEmpty: true };
        if (s.IsTextBox || s.Placeholder is not null || !empty && PageResolver.Of(w.Presentation, w.Page).LookOf(s).Fill is NoFill) return !IsAtEdge(hit) && (CanEdit || !empty);
        if (empty || hit.Piece.Text is not { } flow || !hit.Piece.TextToShape.HasInverse) return false;
        var m = hit.Piece.TextToShape;
        m.Invert();
        var p = m.Transform(hit.Local);
        return flow.Lines.Any(l => l.End > l.Start && Rect.Inflate(l.Box, 2, 0).Contains(p));
    }

    private bool IsAtEdge(ShapeHit hit)
    {
        // a small box keeps some room for the text
        var room = Math.Min(5 / _surface.Geometry.Scale, Math.Min(hit.Piece.Width, hit.Piece.Height) / 5);
        return hit.Local.X < room || hit.Local.Y < room || hit.Local.X > hit.Piece.Width - room || hit.Local.Y > hit.Piece.Height - room;
    }

    private void StartSelecting(TextRef text, Point at, int clicks, bool extend)
    {
        if (Editor.TextOf(text) is not { } body || !CanEdit && body.IsEmpty)
        {
            // a shape without any text gets some with the first letter that is typed
            Choose(text.Shape, false);
            return;
        }
        Begin(new SelectTextDrag(this, at, text, (clicks % 4) switch { 2 => TextUnit.Word, 3 => TextUnit.Paragraph, _ => TextUnit.Character }, extend));
    }

    /// <summary>The next empty or filled placeholder of the slide; behind the last one a new slide.</summary>
    private void NextPlaceholder()
    {
        if (Front is not { } page) return;
        var all = page.AllShapes().OfType<AutoShape>().Where(static s => s.Placeholder is { IsFooter: false } p && p.Type != "sldImg").ToList();
        var now = all.FindIndex(s => SelectedIds.Contains(s.Id));
        if (now + 1 < all.Count) WriteIn(all[now + 1].Id, all: true);
        else if (page is Slide) RunCommand("slides.new");
    }

    /// <summary>Goes inside of a shape: its text, its cells, its data.</summary>
    private void OpenShape(Shape shape, bool all)
    {
        switch (shape)
        {
            case AutoShape or TableShape when !shape.Locks.HasFlag(ShapeLocks.Text): WriteIn(shape.Id, all); break;
            case ChartShape { IsExtended: false }: RunCommand("slides.chart.data"); break;
            case GroupShape g when g.Children.Length > 0: Choose(g.Children[^1].Id, false); break;
            case PictureShape { Media: not null }: RunCommand("slides.media.play"); break;
            case PictureShape: RunCommand("slides.picture.crop"); break;
        }
    }
}
