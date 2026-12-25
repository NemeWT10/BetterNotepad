using System.Windows;
using System.Windows.Input;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.View.Objects;

namespace BetterNotepad.Word.Wpf.View;

// Context menus: what a right click (or the menu key) offers depends on what lies there.
public sealed partial class WordView
{
    private (DocRange Range, string Word, string Language)? _misspelled;

    private void OnContext(MouseButtonEventArgs e)
    {
        e.Handled = true;
        _surface.Focus();
        var at = e.GetPosition(_surface);
        ContextAt(at);
        OpenPopupAt(ContextMenuHere(), at);
    }

    /// <summary>A right click outside of the selection moves the caret there first; inside, the selection stays.</summary>
    internal void ContextAt(Point at)
    {
        CloseFloating();
        if (Layout is not { } l) return;
        var (page, p) = _surface.ToPage(at);
        if (page < 0 || page >= l.Pages.Count) return;
        var hit = l.HitTest(page, p, ScopeOf(Editor.Caret.Story), Boxes);
        if (hit.Kind == HitKind.None) return;
        _page = page;
        if (hit is { Kind: HitKind.Object, Object: { Object: DrawingObject or MathObject } o }) Select(new DocRange(hit.Position.At(o.Offset), hit.Position.At(o.Offset + 1)));
        else if (hit.Kind == HitKind.Float) Select(new DocRange(hit.Position, hit.Position.At(hit.Position.Offset + 1)));
        else if (!IsInSelection(hit, page, p)) Select(new DocRange(hit.Position), hit.LineEnd);
    }

    private void OpenContextAtCaret()
    {
        if (SelectedPlace is { } o && o.Page < _surface.Stack.Count) OpenPopupAt(ContextMenuHere(), _surface.ToSurface(o.Page, new Point(o.Bounds.X + 8, o.Bounds.Y + 8)));
        else if (Layout?.CaretAt(Editor.Selection.Start, false, _page) is { } c && c.Page < _surface.Stack.Count) OpenPopupAt(ContextMenuHere(), _surface.ToSurface(c.Page, c.OnPage.BottomLeft));
    }

    /// <summary>The menu for what is selected now.</summary>
    internal RibbonPopup ContextMenuHere()
    {
        _misspelled = null;
        if (SelectedObject is { } o) return o.Object is MathObject ? MathMenu() : ObjectMenu();
        var parts = new List<RibbonPart>();
        _misspelled = Editor.Selection.IsEmpty || MisspelledAt(Editor.Selection.Start)?.Range == new DocRange(Editor.Selection.Start, Editor.Selection.End) ? MisspelledAt(Editor.Selection.Start) : null;
        if (_misspelled is not null && CanEdit)
        {
            parts.Add(new ChoicesPart("word.spelling.replace", 1, 240, 28));
            parts.Add(Rows(E("word.spelling.add", "plus"), E("word.spelling.ignore", "hide"), RibbonEntry.Line));
        }
        parts.Add(Rows(E("word.cut", "cut", "Ctrl+X"), E("word.copy", "copy", "Ctrl+C"), E("word.paste", "paste", "Ctrl+V"), E("word.paste.text", "paste.text", "Ctrl+Shift+V")));
        var link = Document.IsValid(Editor.Caret) ? Editor.LinkAt(Editor.Caret) : null;
        parts.Add(link is null ? Rows(RibbonEntry.Line, E("word.link", "link", "Ctrl+K"), E("word.comment.new", "comment.new", "Shift+F2")) : Rows(RibbonEntry.Line, E("word.link.open", "link"), E("word.link", "picture.edit", "Ctrl+K"), E("word.link.remove", "eraser"), E("word.comment.new", "comment.new", "Shift+F2")));
        if (_chosenComment >= 0) parts.Add(Rows(E("word.comment.delete", "comment.delete")));
        if (Document.IsValid(Editor.Caret) && Document.ParagraphAt(Editor.Caret).Marks.Any(static m => m.Mark.Kind == MarkKind.FieldStart && m.Mark.FieldType is not "HYPERLINK")) parts.Add(Rows(E("word.toc.update", "toc.update", "F9")));
        if (InTable)
            parts.Add(Rows(RibbonEntry.Line, new RibbonEntry("word.table.insert.menu") { Icon = "row.below", Popup = new RibbonPopup(Rows(E("word.table.row.above", "row.above"), E("word.table.row.below", "row.below"), E("word.table.col.left", "col.left"), E("word.table.col.right", "col.right"))) },
                new RibbonEntry("word.table.delete") { Icon = "table.delete", Popup = new RibbonPopup(Rows(E("word.table.delete.rows", "row.above"), E("word.table.delete.columns", "col.left"), E("word.table.delete.table", "table.delete"))) },
                E("word.table.merge", "cells.merge"), E("word.table.split", "cells.split"), E("word.table.distribute.cols", "distribute.cols")));
        parts.Add(Rows(RibbonEntry.Line, E("word.font.dialog", "font", "Ctrl+D"), E("word.paragraph.dialog", "paragraph")));
        if (Format.List is { Format: not "bullet" }) parts.Add(Rows(E("word.numbering.restart", "numbering"), E("word.numbering.continue", "numbering")));
        return new RibbonPopup([.. parts]);
    }

    private static EntriesPart Rows(params RibbonEntry[] entries) => new(entries);

    private static RibbonEntry E(string id, string icon, string? keys = null) => new(id) { Icon = icon, Keys = keys };

    private RibbonPopup ObjectMenu()
    {
        var kind = SelectedObject is { } o ? ObjectKinds.Of(o.Object) : ObjectKind.Picture;
        var wrap = new RibbonEntry("word.object.wrap")
        {
            Icon = "wrap", Popup = new RibbonPopup(Rows([.. new[] { ("inline", "wrap.inline"), ("square", "wrap"), ("tight", "wrap"), ("topbottom", "wrap.center"), ("behind", "wrap.behind"), ("infront", "wrap.infront") }.Select(static w => new RibbonEntry("wrap." + w.Item1) { Command = "word.object.wrap.set", Value = w.Item1, Icon = w.Item2 }), RibbonEntry.Line,
                E("word.object.anchor.move", "wrap.free"), E("word.object.anchor.fixed", "lock")])),
        };
        var order = new RibbonEntry("word.object.order") { Icon = "front", Popup = new RibbonPopup(Rows(E("word.object.front", "front"), E("word.object.front.all", "front"), E("word.object.back", "back"), E("word.object.back.all", "back"))) };
        var turn = new RibbonEntry("word.object.rotate") { Icon = "rotate", Popup = new RibbonPopup(Rows(E("word.object.rotate.right", "rotate"), E("word.object.rotate.left", "rotate.left"), RibbonEntry.Line, E("word.object.flip.h", "flip.h"), E("word.object.flip.v", "flip.v"))) };
        var first = Rows(E("word.cut", "cut", "Ctrl+X"), E("word.copy", "copy", "Ctrl+C"), E("word.paste", "paste", "Ctrl+V"), RibbonEntry.Line);
        var own = kind switch
        {
            ObjectKind.Picture => Rows(E("word.picture.edit", "picture.edit"), E("word.picture.replace", "picture.replace"), E("word.picture.crop", "crop"), E("word.picture.reset", "picture.reset"), RibbonEntry.Line),
            ObjectKind.Chart => Rows(E("word.chart.data", "chart.data"), RibbonEntry.Line),
            _ => Rows(E("word.object.text", "textbox"), RibbonEntry.Line),
        };
        return new RibbonPopup(first, own, Rows(wrap, order, turn, RibbonEntry.Line, E("word.caption", "caption"), E("word.object.alt", "comment.show"), E("word.object.size.dialog", "scale")));
    }

    private static RibbonPopup MathMenu() => new(Rows(E("word.cut", "cut", "Ctrl+X"), E("word.copy", "copy", "Ctrl+C"), E("word.paste", "paste", "Ctrl+V"), RibbonEntry.Line, E("word.equation.edit", "equation"), E("word.equation.display", "eq.display"), E("word.equation.inline", "eq.inline")));

    private void ConnectMenus(RibbonCommands c)
    {
        Set<string>("word.spelling.replace", w =>
        {
            if (_misspelled is not { } m) return;
            Editor.Group(EditKind.Replace, () =>
            {
                Editor.Select(m.Range);
                Editor.TypeText(w);
            });
        });
        c.Choices("word.spelling.replace", () => _misspelled is { } m && _services.Spelling is { } s ? [.. s.Suggest(m.Word, m.Language).Take(6).Select(static w => new RibbonChoice(w, w))] : []);
        c.Add("word.spelling.add", () => Learn(static (s, m) => s.AddToDictionary(m.Word, m.Language)), () => _misspelled is not null).Add("word.spelling.ignore", () => Learn(static (s, m) => s.Ignore(m.Word, m.Language)), () => _misspelled is not null);
        c.Add("word.link.open", () => { if (Editor.LinkAt(Editor.Caret) is { } l) Follow(l); });
        Do("word.link.remove", Editor.RemoveLink);
        Open("word.equation.edit", () => { if (SelectedObject is { Object: MathObject } o) EditEquation(o.At); });

        void Learn(Action<IWordSpelling, (DocRange Range, string Word, string Language)> what)
        {
            if (_misspelled is not { } m || _services.Spelling is not { } s) return;
            what(s, m);
            // the word may stand anywhere
            _errors.Clear();
            StartSpelling();
            _surface.RedrawOver();
        }
    }

    private MathEquation? MathHere => _math?.Editor.Equation ?? (SelectedObject is { Object: MathObject m } ? OmmlReader.Read(m.Xml) : null);

    private void ConnectEquation(RibbonCommands c)
    {
        c.Add<string>("word.equation.piece", v => { if (Writable()) InsertMathPiece(v); }, () => new RibbonState(CanEdit)).Add<string>("word.equation.symbol", s => { if (Writable()) WithMath(m => m.Type(s)); }, () => new RibbonState(CanEdit));
        c.Add("word.equation.done", () => CloseMath(true, focus: true), () => _math is not null);
        c.Toggle("word.equation.display", () => SetMathDisplay(true), () => MathHere?.Display == true, () => CanEdit && MathHere is not null).Toggle("word.equation.inline", () => SetMathDisplay(false), () => MathHere?.Display == false, () => CanEdit && MathHere is not null);
    }

    /// <summary>Between a line of its own and the line of the text.</summary>
    private void SetMathDisplay(bool display)
    {
        if (!Writable()) return;
        var at = _math is not null ? _mathAt : SelectedObject?.At;
        CloseMath(true);
        if (at is not { } a || !Document.IsValid(a) || Document.ParagraphAt(a).ObjectAtOffset(a.Offset) is not MathObject m || m.Display == display) return;
        var e = OmmlReader.Read(m.Xml);
        Edit(() => Editor.Group(EditKind.Equation, () =>
        {
            Editor.Select(new DocRange(a, a.At(a.Offset + 1)));
            var now = Editor.InsertEquation(OmmlWriter.Write(new MathEquation(e.Lines[0])), display);
            Editor.Select(new DocRange(now, now.At(now.Offset + 1)));
        }));
    }
}
