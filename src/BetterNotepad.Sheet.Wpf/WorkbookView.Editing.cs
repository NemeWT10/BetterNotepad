using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Fonts;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Wpf.Controls;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.Editing;
using BetterNotepad.Sheet.Wpf.Geometry;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>
/// Typing into cells. The editor in the cell and the formula bar show the same text; one of them has the keyboard. While a formula
/// is typed, clicks and arrow keys put references into it, also from other sheets.
/// </summary>
public sealed partial class WorkbookView
{
    /// <summary>One cell being edited.</summary>
    private sealed class EditSession(Worksheet sheet, CellRef cell, string original)
    {
        public Worksheet Sheet { get; } = sheet;
        public CellRef Cell { get; } = cell;
        public string Original { get; } = original;
        /// <summary>Arrow keys end the input (typed over the cell); false = they move the caret (F2, double click).</summary>
        public bool Overwrites { get; set; }
        public bool InBar { get; set; }
        /// <summary>The reference being pointed at: its place in the text, and the cells it reaches between.</summary>
        public (int Start, int Length, Worksheet Sheet, CellRef From, CellRef To, bool Rows, bool Columns)? Point { get; set; }
        /// <summary>Completed from the column above: the added letters are selected.</summary>
        public string[]? Column { get; set; }
        public bool Deleting { get; set; }
    }

    private readonly FormulaBox _editor = new() { TextWrapping = TextWrapping.NoWrap };
    private readonly Border _editorFrame = new() { Visibility = Visibility.Collapsed, BorderThickness = new Thickness(2) };
    private SuggestPopup _suggest = null!;
    private Popup _hint = null!;
    private readonly TextBlock _hintText = new() { TextWrapping = TextWrapping.Wrap, MaxWidth = 460, FontSize = 12.5, LineHeight = 17 };
    private EditSession? _edit;
    private bool _mirroring;

    /// <summary>A cell is being edited.</summary>
    public bool IsEditing => _edit is not null;

    private FormulaBox ActiveBox => _edit is { InBar: true } ? _bar.Box : _editor;

    private void SetUpEditing()
    {
        _editorFrame.Child = _editor;
        _overlay.Children.Add(_editorFrame);
        _suggest = new SuggestPopup(this);
        _suggest.Chosen += Accept;
        _hintText.SetResourceReference(TextBlock.ForegroundProperty, "Brush.TextDim");
        _hint = Kit.Popup(new Border { Padding = new Thickness(8, 4, 8, 4), Child = _hintText }, this, staysOpen: true);
        foreach (var box in new[] { _editor, _bar.Box })
        {
            box.TextChanged += (_, e) => OnBoxText(box, e);
            box.SelectionChanged += (_, _) => OnBoxCaret(box);
            box.PreviewKeyDown += OnBoxKey;
            box.PreviewTextInput += (_, _) =>
            {
                if (_edit is { } s) s.Deleting = false;
            };
        }
        _bar.Box.GotKeyboardFocus += (_, _) => OnBarFocus();
        _editor.PreviewMouseLeftButtonDown += (_, _) =>
        {
            if (_edit is not { } s) return;
            s.InBar = false;
            s.Overwrites = false; // a click into the text means editing it
        };
        _bar.Box.PreviewMouseLeftButtonDown += (_, _) =>
        {
            if (_edit is { } s) s.Overwrites = false;
        };
    }

    private void OnBarFocus()
    {
        if (_edit is { } s)
        {
            s.InBar = true;
            return;
        }
        if (_state is null) return;
        if (_readOnly)
        {
            Focus();
            return;
        }
        var (at, length) = (_bar.Box.SelectionStart, _bar.Box.SelectionLength);
        BeginEdit(null, inBar: true);
        if (_edit is not null) _bar.Box.Select(Math.Min(at, _bar.Box.Text.Length), Math.Min(length, _bar.Box.Text.Length - Math.Min(at, _bar.Box.Text.Length)));
    }

    /// <summary>Starts editing the active cell; <paramref name="typed"/> replaces its content (the first letter typed).</summary>
    public bool BeginEdit(string? typed = null, bool inBar = false)
    {
        if (_state is not { } s || _edit is not null) return _edit is not null;
        if (s.Content.IsChart) return false;
        if (_readOnly)
        {
            Say("error.readOnly");
            return false;
        }
        var sheet = s.Content.Sheet;
        // a small sheet is there in a moment; a big one says that it is still coming
        if (sheet.State == LoadState.Loading) sheet.Loading?.Wait(120);
        if (sheet.State != LoadState.Ready)
        {
            Say("error.NotLoaded");
            return false;
        }
        var cell = s.Selection.Active;
        if (IsLocked(sheet, cell))
        {
            Say("error.protected");
            return false;
        }
        if (_picking is not null || RefusesPivotEdit(sheet, cell)) return false;
        _surface.SelectedObject = null;
        StopScrolling();
        CloseHover();
        CloseChip();
        Reveal(cell);
        var original = EditTextOf(cell);
        _edit = new EditSession(sheet, cell, original) { Overwrites = typed is not null, InBar = inBar };
        _editor.Locale = _bar.Box.Locale = Locale;
        _surface.HidesFrame = true;
        _surface.InvalidateOver();
        UpdateDropDown();
        var text = typed ?? original;
        DressEditor(sheet, cell);
        SetText(text, text.Length);
        _editorFrame.Visibility = Visibility.Visible;
        _bar.IsEditing = true;
        PlaceEditor();
        FocusEditor();
        UpdateMarks();
        UpdateHelp(typed is not null);
        SelectionChanged?.Invoke();
        return true;
    }

    private bool IsLocked(Worksheet sheet, CellRef cell) => sheet.Protection is { Enabled: true } && sheet.Style(cell.Row, cell.Column).Locked;

    private void FocusEditor()
    {
        if (_edit is null) return;
        var box = ActiveBox;
        if (!box.IsKeyboardFocused) box.Focus();
    }

    /// <summary>Same font, colors and place as the drawn text.</summary>
    private void DressEditor(Worksheet sheet, CellRef cell)
    {
        var look = _state!.Content.Look(cell.Row, cell.Column);
        var style = look?.Style ?? sheet.Style(cell.Row, cell.Column);
        var face = CellMetrics.Face(style.Font);
        _editor.FontFamily = Kit.FamilyOf(face);
        _editor.FontWeight = style.Font.Bold ? FontWeights.Bold : FontWeights.Normal;
        _editor.FontStyle = style.Font.Italic ? FontStyles.Italic : FontStyles.Normal;
        _editor.FontSize = CellMetrics.Px(style.Font.Size) * _surface.Zoom;
        var paper = _surface.Paper;
        var fill = style.Fill is { Pattern: FillPattern.Solid, Gradient: null } f && _book!.Palette.Resolve(f.Foreground) is { } c ? paper.Map(c) : paper.Paper;
        var ink = _book!.Palette.Resolve(style.Font.Color) is { } t ? paper.Map(t) : paper.Text;
        _editorFrame.Background = Ink.Brush(fill);
        _editor.Ink = Ink.Brush(ink);
        _editor.CaretBrush = Ink.Brush(ink);
        _editorFrame.BorderBrush = _editor.SelectionBrush = _surface.Theme.Mark;
        _editor.TextAlignment = style.Alignment.Horizontal switch { HorizontalAlign.Right => TextAlignment.Right,
            HorizontalAlign.Center or HorizontalAlign.CenterContinuous => TextAlignment.Center, _ => TextAlignment.Left };
        _editor.TextWrapping = style.Alignment.Wrap ? TextWrapping.Wrap : TextWrapping.NoWrap;
    }

    /// <summary>Lays the editor over its cell; it grows over the neighbours as far as the text needs and the view allows.</summary>
    private void PlaceEditor()
    {
        if (_edit is not { } e) return;
        if (!ReferenceEquals(Sheet, e.Sheet))
        {
            _editorFrame.Visibility = Visibility.Collapsed; // pointing on another sheet: the formula goes on in the bar
            return;
        }
        var range = _state!.Content.MergeAt(e.Cell.Row, e.Cell.Column) ?? new CellRange(e.Cell);
        var pixels = _surface.CellRect(range);
        var cell = _surface.ToDips(pixels);
        var l = _surface.Layout;
        var ppd = _surface.PixelsPerDip;
        var row = l.RowTrackOf(range.Top);
        var column = l.ColumnTrackOf(range.Left);
        // scrolled out of its pane: hidden, but still there
        var seen = pixels.Bottom > row.Start && pixels.Y < row.End && pixels.Right > column.Start && pixels.X < column.End;
        _editorFrame.Visibility = seen ? Visibility.Visible : Visibility.Hidden;
        if (!seen) return;
        var pad = CellMetrics.Padding * _surface.Zoom;
        var style = _state.Content.Sheet.Style(e.Cell.Row, e.Cell.Column);
        var face = CellMetrics.Face(style.Font);
        var (up, down, air) = CellMetrics.LineParts(face, CellMetrics.Px(style.Font.Size));
        double lineTop = (1 + up) * _surface.Zoom - _editor.FontFamily.Baseline * _editor.FontSize, lineHeight = (up + down + air) * _surface.Zoom;
        double top = style.Alignment.Vertical switch
        {
            VerticalAlign.Top or VerticalAlign.Justify or VerticalAlign.Distributed => 0,
            VerticalAlign.Center => Math.Max(0, (cell.Height - lineHeight) / 2),
            _ => Math.Max(0, cell.Height - lineHeight),
        };
        double line = 1 / ppd, frame = 2;
        var wraps = _editor.TextWrapping == TextWrapping.Wrap || style.Alignment.Wrap;
        // the letters inside the frame's border: the frame lies on the cell's edges
        _editor.Padding = new Thickness(Math.Max(0, pad - frame + line * 2 - 2 + 1), Math.Max(0, top + lineTop - 1), 0, 0);
        var text = _editor.Text;
        double widest = 0;
        foreach (var part in text.Split('\n')) widest = Math.Max(widest, MeasureEditor(part));
        var right = Mirrored ? cell.Right : _surface.ActualWidth - cell.X;
        double width = cell.Width + line, need = widest + 2 * pad + 8;
        if (!wraps && need > width) width = Math.Min(need, Math.Max(width, right - 2));
        var breaks = wraps || need > width;
        _editor.TextWrapping = breaks ? TextWrapping.Wrap : TextWrapping.NoWrap;
        _editorFrame.Width = width + 2 * frame - line * 2;
        _editorFrame.MinHeight = cell.Height + 2 * frame - line * 2;
        _editorFrame.MaxHeight = Math.Max(cell.Height + 4, _surface.ActualHeight - cell.Y);
        _editorFrame.Height = double.NaN;
        if (breaks || text.Contains('\n')) _editor.Padding = _editor.Padding with { Top = Math.Max(0, lineTop - 1) };
        Canvas.SetLeft(_editorFrame, Mirrored ? cell.Right - _editorFrame.Width + frame : cell.X - frame);
        Canvas.SetTop(_editorFrame, cell.Y - frame);
        _editor.Repaint();
    }

    private bool Mirrored => _surface.Mirrored;

    private double MeasureEditor(string s) => s.Length == 0 ? 0
        : new System.Windows.Media.FormattedText(s, System.Globalization.CultureInfo.InvariantCulture, FlowDirection.LeftToRight,
            new Typeface(_editor.FontFamily, _editor.FontStyle, _editor.FontWeight, FontStretches.Normal), _editor.FontSize, Brushes.Black, _surface.PixelsPerDip).WidthIncludingTrailingWhitespace;

    private void SetText(string text, int caret)
    {
        _mirroring = true;
        foreach (var box in new[] { _editor, _bar.Box })
        {
            if (box.Text != text) box.Text = text;
            box.Select(Math.Min(caret, text.Length), 0);
        }
        _mirroring = false;
    }

    private void OnBoxText(FormulaBox box, TextChangedEventArgs e)
    {
        if (_mirroring || _edit is not { } s || !ReferenceEquals(box, ActiveBox)) return;
        var other = ReferenceEquals(box, _editor) ? _bar.Box : _editor;
        _mirroring = true;
        other.Text = box.Text;
        _mirroring = false;
        s.Point = null;
        var typed = e.Changes.Count == 1 && e.Changes.First() is { AddedLength: > 0, RemovedLength: 0 } or { AddedLength: 1 };
        if (typed && !s.Deleting) CompleteFromColumn(s, box);
        PlaceEditor();
        UpdateMarks();
        UpdateHelp(typed);
        _bar.TextGrew();
    }

    private void OnBoxCaret(FormulaBox box)
    {
        if (_mirroring || _edit is not { } s || !ReferenceEquals(box, ActiveBox)) return;
        if (s.Point is { } p && box.SelectionStart != p.Start + p.Length) s.Point = null;
        UpdateMarks();
        UpdateHint();
    }

    // ───────────── ending ─────────────

    /// <summary>Enters what was typed. False when it cannot be taken: the editor stays open at the mistake.</summary>
    public bool CommitEdit(bool intoSelection = false, bool asArray = false)
    {
        FlushText(); // the caret stays in the shape
        if (_edit is not { } s) return true;
        var text = FormulaAssist.Completed(_editor.Text.Replace("\r\n", "\n").Replace('\r', '\n'), Locale);
        if (text == s.Original && !intoSelection && !asArray)
        {
            EndEdit();
            return true;
        }
        if (!intoSelection && !Allowed(s, text)) return false;
        InputResult? became = null;
        try
        {
            var editor = _book!.Editor;
            if (asArray && FormulaAssist.IsFormula(text) && ReferenceEquals(Sheet, s.Sheet)) editor.SetArrayFormula(s.Sheet, Selection!.Current, FormulaText.ToFile(text.TrimStart('='), Locale, s.Sheet.TableAt(s.Cell.Row, s.Cell.Column)?.Name, IsTable));
            else if (intoSelection && ReferenceEquals(Sheet, s.Sheet)) editor.SetInput(s.Sheet, SelectedShown, s.Cell, text);
            else if (s.Sheet.RichText(s.Cell.Row, s.Cell.Column) is { } rich && !FormulaAssist.IsFormula(text) && Merge(rich, text) is { } kept) editor.SetRichText(s.Sheet, s.Cell.Row,
                s.Cell.Column, kept);
            else if (PivotAt(s.Sheet, s.Cell) is not null)
            {
                if (EditPivot(null, () => editor.TypeInPivot(s.Sheet, s.Cell.Row, s.Cell.Column, text), silent: true, typing: true) is { Length: > 0 } why)
                {
                    Message?.Invoke(why, true);
                    ActiveBox.SelectAll();
                    return false;
                }
            }
            else became = editor.SetInput(s.Sheet, s.Cell.Row, s.Cell.Column, text);
        }
        catch (FormulaException ex)
        {
            TellFormula(ex);
            var box = ActiveBox;
            box.Focus();
            box.Select(Math.Clamp(ex.Position + (text.StartsWith('=') ? 1 : 0), 0, box.Text.Length), 0);
            return false;
        }
        catch (SheetEditException ex)
        {
            Say("error." + ex.Error);
            return false;
        }
        EndEdit();
        if (became is { } r && ReferenceEquals(Sheet, r.Sheet)) Report(r);
        return true;
    }

    private void TellFormula(FormulaException ex)
    {
        var id = "error.formula." + ex.Code;
        var why = _l[id];
        if (ReferenceEquals(why, id)) why = ex.Code.ToString();
        Message?.Invoke(_l.Format("error.formula", ex.Detail is { } d ? string.Format(_l.Culture, why, d) : why.Replace("„{0}”", "").Replace("“{0}”", "").Replace("{0}", "").Trim()), true);
    }

    /// <summary>Keeps the fonts of the parts of a text that were not changed.</summary>
    internal static RichText? Merge(RichText old, string text)
    {
        var before = old.Text;
        if (text.Length == 0 || before == text) return text.Length == 0 ? null : old;
        int head = 0, max = Math.Min(before.Length, text.Length);
        while (head < max && before[head] == text[head]) head++;
        var tail = 0;
        while (tail < max - head && before[^(tail + 1)] == text[^(tail + 1)]) tail++;
        if (head == 0 && tail == 0) return null; // written anew
        List<TextRun> runs = [];
        void Take(int from, int to)
        {
            var at = 0;
            foreach (var r in old.Runs)
            {
                int a = Math.Max(from, at), b = Math.Min(to, at + r.Text.Length);
                if (b > a) Add(r.Text[(a - at)..(b - at)], r.Font);
                at += r.Text.Length;
            }
        }
        void Add(string t, CellFont? f)
        {
            if (runs.Count > 0 && Equals(runs[^1].Font, f)) runs[^1] = runs[^1] with { Text = runs[^1].Text + t };
            else runs.Add(new TextRun(t, f));
        }
        Take(0, head);
        // new letters look like the ones before them
        if (text.Length - tail > head) Add(text[head..(text.Length - tail)], runs.Count > 0 ? runs[^1].Font : old.Runs.Count > 0 ? old.Runs[0].Font : null);
        Take(before.Length - tail, before.Length);
        return new RichText(runs.ToArray());
    }

    public void CancelEdit()
    {
        if (_edit is null) return;
        EndEdit();
    }

    private void EndEdit()
    {
        var s = _edit!;
        _edit = null;
        _suggest.Close();
        _hint.IsOpen = false;
        _surface.HidesFrame = false;
        UpdateMarks();
        _editorFrame.Visibility = Visibility.Collapsed;
        _bar.IsEditing = false;
        var hadFocus = _editor.IsKeyboardFocusWithin || _bar.Box.IsKeyboardFocusWithin || IsKeyboardFocusWithin;
        if (s.Sheet.Index >= 0) ShowSheet(s.Sheet);
        if (hadFocus) Focus();
        _surface.InvalidateOver();
        AfterSelection();
    }

    /// <summary>Puts a text into the active cell as if typed (automation, ribbon).</summary>
    public bool TypeInto(string text)
    {
        if (!BeginEdit(text)) return false;
        if (CommitEdit()) return true;
        CancelEdit();
        return false;
    }

    /// <summary>Inserts text at the caret of the cell being edited, or starts a cell with it ("=SUM(" from the function list).</summary>
    public void InsertText(string text, int caretBack = 0)
    {
        if (_text is { } shape)
        {
            shape.Editor.Insert(text);
            Focus();
            return;
        }
        if (_edit is null && !BeginEdit(text.StartsWith('=') ? "" : null)) return;
        var box = ActiveBox;
        if (box.Text.Length > 0 && text.StartsWith('=')) text = text[1..];
        box.Put(box.SelectionStart, box.SelectionLength, text);
        box.Select(box.SelectionStart - caretBack, 0);
        FocusEditor();
    }

    // ───────────── references by pointing ─────────────

    private void UpdateMarks()
    {
        if (_edit is not { } s)
        {
            _surface.Marks = _goal is null || _state is null ? [] : GoalMarks();
            return;
        }
        var box = ActiveBox;
        var caret = box.SelectionStart;
        List<RangeMark> marks = [];
        foreach (var r in FormulaAssist.References(box.Text, Locale))
        {
            var sheet = r.Info.Sheet is null ? s.Sheet : _book!.Sheet(r.Info.Sheet);
            if (r.Info.Book is null && ReferenceEquals(sheet, Sheet) && r.Range is { } range) marks.Add(new RangeMark(range, FormulaBox.ColorOf(r.Color), caret >= r.Start && caret <= r.End));
        }
        _surface.Marks = marks;
    }

    /// <summary>A click on the sheet while a formula is typed; false when it means something else.</summary>
    private bool PointAt(Hit hit, bool shift, bool ctrl)
    {
        if (_edit is not { } s) return false;
        var box = ActiveBox;
        var open = s.Point is not null;
        if (!open && !FormulaAssist.TakesReference(box.Text, box.SelectionStart, Locale)) return false;
        var cell = new CellRef(Math.Max(0, hit.Row), Math.Max(0, hit.Column));
        bool rows = hit.Zone == Zone.RowHeading, columns = hit.Zone == Zone.ColumnHeading;
        if (_state!.Content.MergeAt(cell.Row, cell.Column) is { } m && hit.Zone == Zone.Cell) cell = m.TopLeft;
        if (open && shift && s.Point is { } p && ReferenceEquals(p.Sheet, Sheet)) SetPoint(p with { To = cell });
        else if (open && ctrl)
        {
            box.Put(box.SelectionStart, 0, Locale.ArgumentSeparator.ToString());
            SetPoint((box.SelectionStart, 0, Sheet!, cell, cell, rows, columns));
        }
        else SetPoint((open ? s.Point!.Value.Start : box.SelectionStart, open ? s.Point!.Value.Length : box.SelectionLength, Sheet!, cell, cell, rows, columns));
        return true;
    }

    private void ExtendPoint(CellRef cell)
    {
        if (_edit?.Point is { } p) SetPoint(p with { To = cell });
    }

    private void SetPoint((int Start, int Length, Worksheet Sheet, CellRef From, CellRef To, bool Rows, bool Columns) p)
    {
        var s = _edit!;
        var range = CellRange.Between(p.From, p.To);
        if (p.Rows) range = range with { Left = 0, Right = CellRef.MaxColumns - 1 };
        if (p.Columns) range = range with { Top = 0, Bottom = CellRef.MaxRows - 1 };
        var text = PivotReference(p.Sheet, range, s.Sheet) ?? FormulaAssist.Write(range, ReferenceEquals(p.Sheet, s.Sheet) ? null : p.Sheet.Name);
        ActiveBox.Put(p.Start, p.Length, text);
        s.Point = p with { Length = text.Length };
        UpdateMarks();
    }

    /// <summary>Arrow keys while a formula waits for a reference walk over the sheet.</summary>
    private bool PointByKey(Key key, bool shift, bool ctrl)
    {
        if (_edit is not { } s || _state is null) return false;
        var box = ActiveBox;
        if (s.Point is null && !FormulaAssist.TakesReference(box.Text, box.SelectionStart, Locale)) return false;
        var (dr, dc) = key switch { Key.Up => (-1, 0), Key.Down => (1, 0), Key.Left => (0, Mirrored ? 1 : -1), Key.Right => (0, Mirrored ? -1 : 1), _ => (0, 0) };
        if (dr == 0 && dc == 0) return false;
        var from = s.Point is { } p && ReferenceEquals(p.Sheet, Sheet) ? p.To : ReferenceEquals(Sheet, s.Sheet) ? s.Cell : Selection!.Active;
        // walks like the selection does: hidden rows, merged cells, edges of data
        var walk = new Selecting.SelectionModel(_state.Content, _state.Content.Rows, _state.Content.Columns);
        walk.Select(from);
        walk.Move(dr, dc, extend: false, toEdge: ctrl);
        var to = walk.Active;
        if (s.Point is { } q && shift && ReferenceEquals(q.Sheet, Sheet)) SetPoint(q with { To = to });
        else SetPoint((s.Point?.Start ?? box.SelectionStart, s.Point?.Length ?? box.SelectionLength, Sheet!, shift && s.Point is null ? from : to, to, false, false));
        Reveal(to);
        return true;
    }

    // ───────────── help while typing ─────────────

    private Rect HelpPlace()
    {
        var box = ActiveBox;
        FrameworkElement el = ReferenceEquals(box, _editor) && _editorFrame.IsVisible ? _editorFrame : _bar.Box;
        el.UpdateLayout();
        var at = el.TransformToAncestor(this).Transform(default);
        double x = 0;
        if (FormulaAssist.WordAt(box.Text, box.SelectionStart, Locale) is { } w && box.IsVisible && box.GetRectFromCharacterIndex(w.Start) is { IsEmpty: false } r) x = Math.Max(0, r.X);
        return new Rect(at.X + x, at.Y, 1, el.ActualHeight + 2);
    }

    private void UpdateHelp(bool typed)
    {
        if (_edit is null) return;
        var box = ActiveBox;
        if (typed && box.SelectionLength == 0 && FormulaAssist.WordAt(box.Text, box.SelectionStart, Locale) is { } word) _suggest.Show(Suggestions(word.Prefix), HelpPlace());
        else _suggest.Close();
        UpdateHint();
    }

    private List<Suggestion> Suggestions(string prefix)
    {
        List<Suggestion> starts = [], contains = [];
        var pl = Locale.Polish;
        foreach (var f in FunctionCatalog.All)
        {
            var name = f.NameIn(pl);
            // the other language's name finds the function too
            if (name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) starts.Add(new Suggestion(name, f.DescriptionIn(pl), "fx", f));
            else if (f.NameIn(!pl).StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) contains.Add(new Suggestion(name, f.DescriptionIn(pl), "fx", f));
        }
        starts.Sort(static (a, b) => string.Compare(a.Text, b.Text, StringComparison.CurrentCultureIgnoreCase));
        foreach (var n in _book!.Names)
            if (!n.IsBuiltIn && !n.Hidden && n.Name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) starts.Insert(0, new Suggestion(n.Name, n.Comment, null, n));
        foreach (var s in _book.Sheets)
            foreach (var t in s.Tables)
                if (t.Name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) starts.Insert(0, new Suggestion(t.Name, null, null, t));
        starts.AddRange(contains);
        return starts.Count > 60 ? starts[..60] : starts;
    }

    private void Accept(Suggestion s)
    {
        _suggest.Close();
        if (_edit is null)
        {
            if (_listFor is not null) ChooseFromList(s);
            return;
        }
        var box = ActiveBox;
        if (FormulaAssist.WordAt(box.Text, box.SelectionStart, Locale) is not { } w) return;
        var end = box.SelectionStart;
        while (end < box.Text.Length && char.IsLetterOrDigit(box.Text[end])) end++;
        var bracket = s.Tag is FunctionInfo && (end >= box.Text.Length || box.Text[end] != '(');
        box.Put(w.Start, end - w.Start, s.Text + (bracket ? "(" : ""));
        _suggest.Close();
        FocusEditor();
    }

    /// <summary>"SUMA(liczba1; [liczba2]; …)" with the argument being typed in bold.</summary>
    private void UpdateHint()
    {
        if (_edit is null || _suggest.IsOpen || FormulaAssist.FunctionAt(ActiveBox.Text, ActiveBox.SelectionStart, Locale) is not { } f)
        {
            _hint.IsOpen = false;
            return;
        }
        var parameters = f.Info.ParametersIn(Locale.Polish);
        _hintText.Inlines.Clear();
        var name = new Run(f.Info.NameIn(Locale.Polish)) { FontWeight = FontWeights.SemiBold };
        name.SetResourceReference(TextElement.ForegroundProperty, "Brush.AccentText");
        _hintText.Inlines.Add(name);
        _hintText.Inlines.Add(new Run("("));
        var last = parameters.Count - 1;
        var repeats = last >= 0 && parameters[last].Contains('…');
        for (var i = 0; i < parameters.Count; i++)
        {
            if (i > 0) _hintText.Inlines.Add(new Run(Locale.ArgumentSeparator + " "));
            var run = new Run(parameters[i]);
            if (i == f.Argument || (i == last && repeats && f.Argument >= last))
            {
                run.FontWeight = FontWeights.SemiBold;
                run.SetResourceReference(TextElement.ForegroundProperty, "Brush.Text");
            }
            _hintText.Inlines.Add(run);
        }
        _hintText.Inlines.Add(new Run(")"));
        _hint.PlacementRectangle = HelpPlace();
        _hint.Placement = PlacementMode.Bottom;
        _hint.HorizontalOffset = -10;
        _hint.IsOpen = true;
    }

    /// <summary>A text that begins like exactly one other text of the column is completed; the added part stays selected.</summary>
    private void CompleteFromColumn(EditSession s, FormulaBox box)
    {
        var text = box.Text;
        if (text.Length == 0 || box.SelectionStart != text.Length || FormulaAssist.IsFormula(text) || char.IsDigit(text[0]) || !ReferenceEquals(Sheet, s.Sheet)) return;
        s.Column ??= TextsOfColumn(s.Sheet, s.Cell);
        string? match = null;
        foreach (var c in s.Column)
        {
            if (c.Length <= text.Length || !c.StartsWith(text, StringComparison.CurrentCultureIgnoreCase)) continue;
            if (match is not null) return; // more than one: keep typing
            match = c;
        }
        if (match is null) return;
        _mirroring = true;
        box.Text = text + match[text.Length..];
        box.Select(text.Length, match.Length - text.Length);
        (ReferenceEquals(box, _editor) ? _bar.Box : _editor).Text = box.Text;
        _mirroring = false;
    }

    /// <summary>The different texts in the unbroken stretch of cells above and below.</summary>
    internal static string[] TextsOfColumn(Worksheet sheet, CellRef cell)
    {
        var found = new HashSet<string>(StringComparer.CurrentCultureIgnoreCase);
        foreach (var step in new[] { -1, 1 })
            for (int row = cell.Row + step, n = 0; row >= 0 && row < CellRef.MaxRows && n < 5000; row += step, n++)
            {
                var v = sheet.Value(row, cell.Column);
                if (v.IsEmpty) break;
                if (v.Kind == ValueKind.Text && v.Text.Length is > 0 and < 256 && !v.Text.Contains('\n')) found.Add(v.Text);
            }
        return [.. found];
    }

    // ───────────── keys inside the editor ─────────────

    private void OnBoxKey(object sender, KeyEventArgs e)
    {
        var key = e.Key == Key.System ? e.SystemKey : e.Key;
        var mods = Keyboard.Modifiers;
        if (!e.Handled && BelongsToApp(key, mods)) return;
        if (EditorKey((FormulaBox)sender, key, mods.HasFlag(ModifierKeys.Shift), mods.HasFlag(ModifierKeys.Control), mods.HasFlag(ModifierKeys.Alt))) e.Handled = true;
    }

    /// <summary>A key while a cell is edited; false when it is for the text itself.</summary>
    private bool EditorKey(FormulaBox box, Key key, bool shift, bool ctrl, bool alt)
    {
        if (_edit is not { } s) return false;
        s.Deleting = key is Key.Back or Key.Delete;
        switch (key)
        {
            case Key.Escape when _suggest.IsOpen: _suggest.Close(); return true;
            case Key.Escape: CancelEdit(); return true;
            case Key.Enter when alt:
                box.Put(box.SelectionStart, box.SelectionLength, "\n");
                return true;
            case Key.Enter when _suggest is { IsOpen: true, WasMoved: true, Selected: { } chosen }: Accept(chosen); return true;
            case Key.Enter when ctrl && shift: CommitEdit(asArray: true); return true;
            case Key.Enter when ctrl: CommitEdit(intoSelection: true); return true;
            case Key.Enter:
                if (CommitEdit()) StepAfterEnter(shift);
                return true;
            case Key.Tab when _suggest is { IsOpen: true, Selected: { } chosen }: Accept(chosen); return true;
            case Key.Tab when !ctrl:
                if (CommitEdit()) StepAfterTab(shift);
                return true;
            case Key.F4 when !alt && !ctrl:
                var (text, start, length) = FormulaAssist.CycleDollars(box.Text, box.SelectionStart, box.SelectionLength, Locale);
                if (text != box.Text)
                {
                    box.SelectAll();
                    box.SelectedText = text;
                }
                box.Select(start, length);
                return true;
            case Key.F2:
                s.Overwrites = !s.Overwrites;
                return true;
            case Key.Down or Key.Up or Key.PageDown or Key.PageUp when _suggest.Move(key): return true;
            case Key.Left or Key.Right or Key.Up or Key.Down when !alt && (s.Overwrites || s.Point is not null) && PointByKey(key, shift, ctrl): return true;
            case Key.Left or Key.Right or Key.Up or Key.Down or Key.PageUp or Key.PageDown or Key.Home or Key.End when s.Overwrites && !alt && !shift:
                if (CommitEdit()) MoveByKey(key, false, ctrl, false);
                return true;
            case Key.PageUp or Key.PageDown when ctrl:
                ShowNextSheet(key == Key.PageUp ? -1 : 1);
                FocusEditor();
                return true;
        }
        return false;
    }
}
