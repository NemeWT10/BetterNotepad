using System.Windows;
using System.Windows.Input;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View.Objects;
using BetterNotepad.Slides.Wpf.View.Panels;

namespace BetterNotepad.Slides.Wpf.View;

// Context menus: what a right click (or the menu key) offers depends on what lies there.
public sealed partial class SlidesView
{
    private static EntriesPart Rows(params RibbonEntry[] entries) => new(entries);

    private static RibbonEntry E(string id, string icon, string? keys = null) => new(id) { Icon = icon, Keys = keys };

    private static RibbonEntry Line => RibbonEntry.Line;

    private static RibbonEntry Sub(string id, string icon, params RibbonPart[] parts) => new(id) { Icon = icon, Popup = new RibbonPopup(parts) };

    private static EntriesPart ClipRows(bool objects = true) => objects
        ? Rows(E("slides.cut", "cut", "Ctrl+X"), E("slides.copy", "copy", "Ctrl+C"), Sub("slides.paste.menu", "paste", Rows(E("slides.paste", "paste", "Ctrl+V"), E("slides.paste.theme", "paste.merge"), E("slides.paste.keep", "paste.keep"), E("slides.paste.picture", "picture"), E("slides.paste.text", "paste.text", "Ctrl+Shift+V"))))
        : Rows(E("slides.paste", "paste", "Ctrl+V"), E("slides.paste.text", "paste.text", "Ctrl+Shift+V"));

    private void OnContext(MouseButtonEventArgs e)
    {
        e.Handled = true;
        _surface.Focus();
        var at = e.GetPosition(_surface);
        ContextAt(at);
        OpenMenu(ContextMenuHere(), _surface, at);
    }

    private void OpenMenu(RibbonPopup menu, FrameworkElement on, Point at)
    {
        if (PresentationSource.FromVisual(this) is not null) _menu.OpenAt(menu, on, at);
    }

    /// <summary>A right click outside of the selection selects what is there first; inside, the selection stays.</summary>
    internal void ContextAt(Point at)
    {
        CloseFloating();
        EndTool();
        if (_scene is not { } scene) return;
        var page = _surface.Geometry.ToPage(at);
        var hits = ShapeHits.At(scene, page, 4 / _surface.Geometry.Scale);
        if (hits.Count == 0)
        {
            SelectShapes([]);
            return;
        }
        // in the text that is written, or in selected cells
        var writing = Editor.Selection.Text;
        var hit = hits.FirstOrDefault(h => SelectedIds.Contains(h.Id) || SelectedIds.Contains(h.Piece.Shape.Id)) is { Top: not null } chosen ? chosen : hits[0];
        if (hit.Piece.Shape is TableShape table && CellAt(table.Id, page) is { } cell)
        {
            if (Editor.Selection.Cells is { } cells && SelectedIds.Contains(table.Id) && cells.Contains(cell.Row, cell.Column)) return;
            if (writing is { } w && w.Text == new TextRef(scene.Page.Part, table.Id, cell.Row, cell.Column) && !w.IsEmpty) return;
            if (TextAt(new TextRef(scene.Page.Part, table.Id, cell.Row, cell.Column), page) is { } inCell) Select(new TextRange(inCell.Position), inCell.LineEnd);
            return;
        }
        if (writing is { } t && t.Text.Shape == hit.Piece.Shape.Id && IsWriting)
        {
            if (TextAt(t.Text, page) is { } p && (t.IsEmpty || p.Position < t.Start || p.Position > t.End)) Select(new TextRange(p.Position), p.LineEnd);
            return;
        }
        if (!SelectedIds.Contains(hit.Id) && !SelectedIds.Contains(hit.Piece.Shape.Id)) Choose(hit.Id, false);
    }

    private void OpenContextAtSelection()
    {
        var r = _surface.Geometry.ToView(SelectionBounds);
        OpenMenu(ContextMenuHere(), _surface, r.IsEmpty ? new Point(_surface.ActualWidth / 2, _surface.ActualHeight / 3) : IsWriting ? r.BottomLeft : new Point(r.X + 10, r.Y + 10));
    }

    /// <summary>For the notes pane.</summary>
    internal void OpenTextMenu(FrameworkElement on, Point at) => OpenMenu(ContextMenuHere(), on, at);

    /// <summary>The menu for what is selected now.</summary>
    internal RibbonPopup ContextMenuHere()
    {
        if (Editor.Selection.Text is { } t) return TextMenu(t);
        if (Editor.Selection.Cells is not null) return new RibbonPopup([ClipRows(), Rows(Line), .. TableParts(), Rows(Line, E("slides.object.format", "scale"))]);
        return SelectedIds.Count == 0 ? SlideMenu() : ObjectMenu();
    }

    private RibbonPopup TextMenu(TextRange t)
    {
        var parts = new List<RibbonPart>(SpellingParts()) { ClipRows() };
        parts.Add(Rows(Line, E("slides.font.dialog", "font", "Ctrl+T"), E("slides.paragraph.dialog", "paragraph"), E("slides.list.dialog", "bullets")));
        parts.Add(LinkHere is null ? Rows(Line, E("slides.link", "link", "Ctrl+K")) : Rows(Line, E("slides.link.open", "link"), E("slides.link", "picture.edit", "Ctrl+K"), E("slides.link.remove", "eraser")));
        if (t.Text.InCell)
        {
            parts.Add(Rows(Line));
            parts.AddRange(TableParts());
        }
        else if (!IsInNotes) parts.Add(Rows(Line, E("slides.textbox.format", "textbox"), E("slides.object.format", "scale"), E("slides.comment.new", "comment.new")));
        return new RibbonPopup([.. parts]);
    }

    private static List<RibbonPart> TableParts() =>
    [
        Rows(Sub("slides.table.insert.menu", "row.below", Rows(E("slides.table.row.above", "row.above"), E("slides.table.row.below", "row.below"), E("slides.table.col.left", "col.left"), E("slides.table.col.right", "col.right"))),
            Sub("slides.table.delete.menu", "table.delete", Rows(E("slides.table.delete.rows", "row.delete"), E("slides.table.delete.columns", "col.delete"), E("slides.table.delete.table", "table.delete"))),
            E("slides.table.merge", "cells.merge"), E("slides.table.split", "cells.split"), E("slides.table.distribute.cols", "distribute.cols"), E("slides.table.distribute.rows", "distribute.rows")),
    ];

    private static EntriesPart Arrange() => Rows(
        Sub("slides.object.order.menu", "front", Rows(E("slides.object.front.all", "front"), E("slides.object.front", "front", "Ctrl+]"), E("slides.object.back", "back", "Ctrl+["), E("slides.object.back.all", "back"))),
        Sub("slides.object.group.menu", "group", Rows(E("slides.object.group.make", "group", "Ctrl+G"), E("slides.object.group.split", "ungroup", "Ctrl+Shift+G"), E("slides.object.group.again", "group", "Ctrl+Shift+J"))),
        Sub("slides.object.rotate.menu", "rotate", Rows(E("slides.object.rotate.right", "rotate"), E("slides.object.rotate.left", "rotate.left"), Line, E("slides.object.flip.v", "flip.v"), E("slides.object.flip.h", "flip.h"))));

    private RibbonPopup ObjectMenu()
    {
        var own = OnlyShape switch
        {
            PictureShape { Media: not null } => Rows(E("slides.media.play", "play", "Alt+P"), Line),
            PictureShape => Rows(E("slides.picture.edit", "picture.edit"), E("slides.picture.replace", "picture.replace"), E("slides.picture.crop", "crop"), E("slides.picture.reset", "picture.reset"), Line),
            ChartShape => Rows(E("slides.chart.data", "chart.data"), Line),
            AutoShape => Rows(E("slides.object.text", "textbox", "F2"), E("slides.textbox.format", "margins"), Line),
            _ => null,
        };
        var parts = new List<RibbonPart> { ClipRows(), Rows(E("slides.duplicate", "copy", "Ctrl+D"), Line) };
        if (own is not null) parts.Add(own);
        parts.Add(Arrange());
        parts.Add(LinkHere is null ? Rows(Line, E("slides.link", "link", "Ctrl+K")) : Rows(Line, E("slides.link.open", "link"), E("slides.link", "picture.edit", "Ctrl+K"), E("slides.link.remove", "eraser")));
        parts.Add(Rows(E("slides.object.alt", "comment.show"), E("slides.comment.new", "comment.new"), E("slides.object.save", "file"), Line, E("slides.object.format", "scale")));
        return new RibbonPopup([.. parts]);
    }

    private static RibbonPopup SlideMenu() => new(ClipRows(objects: false), Rows(Line), LayoutPart(), Rows(E("slides.layout.reset", "undo"), Line, Sub("slides.guides.menu", "show", Rows(E("slides.guide.vertical", "plus"), E("slides.guide.horizontal", "plus"), Line, E("slides.guide.clear", "eraser"))), E("slides.grid.dialog", "sheet.options"), E("slides.view.ruler", "show", "Alt+Shift+F9"), Line,
        E("slides.background.dialog", "fill"), E("slides.comment.new", "comment.new")));

    private static EntriesPart LayoutPart() => Rows(Sub("slides.layout.menu", "columns", new ChoicesPart("slides.layout.set", 3, 132, 92)));

    void IStripHost.PanelMenu(SlideStrip strip, Point at, StripItem? item) => OpenMenu(PanelMenuFor(item), strip, at);

    internal RibbonPopup PanelMenuFor(StripItem? item)
    {
        if (_mode == SlidesViewMode.Master) return new RibbonPopup(Rows(E("slides.master.layout.add", "plus"), E("slides.master.rename", "picture.edit"), Line, E("slides.master.delete", "slide.delete")));
        if (item is SectionItem) return new RibbonPopup(Rows(E("slides.section.rename", "picture.edit"), E("slides.section.remove", "eraser"), E("slides.section.remove.slides", "slide.delete"), E("slides.section.remove.all", "eraser"), Line,
            E("slides.section.up", "fill.up"), E("slides.section.down", "fill.down"), Line, E("slides.section.collapse", "detail.hide"), E("slides.section.expand", "detail.show")));
        if (item is null) return new RibbonPopup(ClipRows(objects: false), Rows(Line, E("slides.new", "plus", "Ctrl+M"), E("slides.section.add", "header")));
        return new RibbonPopup(ClipRows(), Rows(Line, E("slides.new", "plus", "Ctrl+M"), E("slides.slide.duplicate", "copy", "Ctrl+Shift+D"), E("slides.slide.delete", "slide.delete", "Del"), E("slides.section.add", "header"), Line), LayoutPart(),
            Rows(E("slides.layout.reset", "undo"), E("slides.background.dialog", "fill"), E("slides.slide.hide", "hide"), Line, E("slides.comment.new", "comment.new")));
    }
}
