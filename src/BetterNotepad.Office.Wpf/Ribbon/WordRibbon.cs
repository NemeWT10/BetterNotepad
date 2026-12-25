using static BetterNotepad.Office.Wpf.Ribbon.Build;

namespace BetterNotepad.Office.Wpf.Ribbon;

/// <summary>The ribbon of a Word tab as data: which commands there are, how they are grouped and what their popups offer.</summary>
public static class WordRibbon
{
    private static readonly Lazy<RibbonDefinition> Made = new(static () => new RibbonDefinition([Button("word.undo", "undo", "Ctrl+Z"), Button("word.redo", "redo", "Ctrl+Y")],
    [
        new("word.tab.home", null, Home),
        new("word.tab.insert", null, Insert),
        new("word.tab.layout", null, Layout),
        new("word.tab.references", null, References),
        new("word.tab.review", null, Review),
        new("word.tab.view", null, View),
        new("word.tab.table", "table", Table),
        new("word.tab.picture", "picture", Picture),
        new("word.tab.shape", "shape", Shape),
        new("word.tab.chart", "chart", Chart),
        new("word.tab.equation", "equation", static () => Build.Equation("word")),
        new("word.tab.headerfooter", "headerfooter", HeaderFooter),
    ]));

    public static RibbonDefinition Definition => Made.Value;

    private static RibbonGroup[] Home() =>
    [
        new RibbonGroup("word.group.clipboard", "paste",
            Hero(Split("word.paste", "paste", Popup(Rows(Entry("word.paste.keep", "paste.keep"), Entry("word.paste.merge", "paste.merge"), Entry("word.paste.text", "paste.text", "Ctrl+Shift+V"))), "Ctrl+V")),
            Stack(Button("word.cut", "cut", "Ctrl+X"), Button("word.copy", "copy", "Ctrl+C"), Toggle("word.painter", "painter", "Ctrl+Shift+C"))) { Rank = 1 },
        new RibbonGroup("word.group.font", "font", new RowsBlock(
            Clusters([Font("word.font"), Size("word.font.size")], [Button("word.font.grow", "font.grow", "Ctrl+Shift+."), Button("word.font.shrink", "font.shrink", "Ctrl+Shift+,")],
                [CaseMenu("word.case"), Button("word.format.clear", "clear.format", "Ctrl+Space")]),
            Clusters([
                Toggle("word.bold", "bold", "Ctrl+B"), Toggle("word.italic", "italic", "Ctrl+I"), Underline(), Toggle("word.strike", "strike"), Toggle("word.subscript", "sub", "Ctrl+="), Toggle("word.superscript", "sup", "Ctrl+Shift+=")],
                [Highlight("word.highlight"), Color("word.font.color", "font.color", "color.auto")]))) { Launcher = "word.font.dialog", Rank = 5 },
        new RibbonGroup("word.group.paragraph", "paragraph", new RowsBlock(
            Clusters([Bullets(), Numbering(), Multilevel()], [Button("word.outdent", "outdent", "Ctrl+Shift+M"), Button("word.indent", "indent", "Ctrl+M")], [Button("word.sort", "sort"), Toggle("word.marks", "marks", "Ctrl+Shift+8")]),
            Clusters([Toggle("word.align.left", "align.left", "Ctrl+L"), Toggle("word.align.center", "align.center", "Ctrl+E"), Toggle("word.align.right", "align.right", "Ctrl+R"), Toggle("word.align.justify", "align.justify", "Ctrl+J")],
                [LineSpacing(), Color("word.shading", "fill", "color.none"), Borders("word.borders")]))) { Launcher = "word.paragraph.dialog", Rank = 4 },
        new RibbonGroup("word.group.styles", "styles", new GalleryBlock(Gallery("word.style", "styles", 98, 3, 9, Popup(
            new ChoicesPart("word.style", 4, 124, 48),
            Rows(Line, Entry("word.style.new", "plus"), Entry("word.format.clear", "clear.format")))))) { Launcher = "word.styles.pane", Rank = 3 },
        new RibbonGroup("word.group.editing", "find", Stack(Button("word.find", "find", "Ctrl+F"), Button("word.replace", "replace", "Ctrl+H"),
            Menu("word.select", "select", Entry("word.select.all", "select.all", "Ctrl+A"), Entry("word.select.similar", "styles")))),
    ];

    private static RibbonGroup[] Insert() =>
    [
        new RibbonGroup("word.group.pages", "page.blank", Big(Button("word.page.blank", "page.blank")), Big(Button("word.page.break", "page.break", "Ctrl+Enter"))),
        new RibbonGroup("word.group.tables", "table", Big(Menu("word.table", "table", Popup(new TableSizePart("word.table.insert"), Rows(Line, Entry("word.table.dialog", "table"), Entry("word.table.fromtext", "table.text")))))) { Rank = 3 },
        new RibbonGroup("word.group.illustrations", "picture",
            Big(Split("word.picture", "picture", Popup(Rows(Entry("word.picture", "file"), Entry("word.picture.paste", "paste"))))),
            Big(Menu("word.shape", "shapes", Shapes("word.shape.insert"))), Big(Menu("word.chart", "chart", Build.Charts("word.chart.insert")))) { Rank = 4 },
        new RibbonGroup("word.group.links", "link", Big(Button("word.link", "link", "Ctrl+K")), Big(Button("word.bookmark", "bookmark")), Big(Button("word.crossref", "crossref"))),
        new RibbonGroup("word.group.comments", "comment.new", Big(Button("word.comment.new", "comment.new"))),
        new RibbonGroup("word.group.headerfooter", "header",
            Big(Menu("word.header", "header", HeaderFooterRows("word.header"))), Big(Menu("word.footer", "footer", HeaderFooterRows("word.footer"))), Big(PageNumber())) { Rank = 1 },
        new RibbonGroup("word.group.text", "textbox", Big(Button("word.textbox", "textbox")), Big(Menu("word.date", "date", Popup(new ChoicesPart("word.date.insert"))))),
        new RibbonGroup("word.group.symbols", "symbol",
            Big(Split("word.equation", "equation", Popup(new EquationsPart("word.equation.insert", ""), Rows(Line, new RibbonEntry("equation.new") { Command = "word.equation", Icon = "plus" })), "Alt+=")),
            Big(Menu("word.symbol", "symbol", Popup(new SymbolsPart("word.symbol.insert"))))),
    ];

    private static RibbonGroup[] Layout() =>
    [
        new RibbonGroup("word.group.page", "margins",
            Big(Menu("word.margins", "margins", Popup(Rows([.. Picks("margins", "word.margins.set", true, "normal", "narrow", "moderate", "wide"), Line, Entry("word.margins.dialog", "margins")])))),
            Big(Menu("word.orientation", "orientation", Popup(Rows([Entry("word.page.turn", "page.turn"), Line, .. Picks("orientation", "word.orientation.set", true, "portrait", "landscape")])))),
            Big(Menu("word.paper", "paper.size", Popup(Rows([.. Picks("paper", "word.paper.set", true, "a4", "a5", "a3", "b5", "letter", "legal"), Line, Entry("word.paper.dialog", "paper.size")])))),
            Big(Menu("word.columns", "columns", Popup(Rows([.. Picks("columns", "word.columns.set", true, "one", "two", "three", "left", "right"), Line, Entry("word.columns.dialog", "columns")])))),
            Big(Menu("word.breaks", "breaks", Popup(
                new EntriesPart(Entry("word.break.page", "page.break", "Ctrl+Enter"), Entry("word.break.column", "break.column", "Ctrl+Shift+Enter")) { Heading = "word.breaks.pages" },
                new EntriesPart(Entry("word.break.section.next", "break.section"), Entry("word.break.section.continuous", "break.section"), Entry("word.break.section.even", "break.section"), Entry("word.break.section.odd", "break.section")) { Heading = "word.breaks.sections" }))),
            Big(Menu("word.hyphenation", "hyphenation", Popup(Rows(Pick("hyphenation.none", "word.hyphenation.set", "none", "hyphenation.none"), Pick("hyphenation.auto", "word.hyphenation.set", "auto", "hyphenation"), Line, Entry("word.hyphenation.paragraph", "paragraph"), Line, Entry("word.hyphenation.dialog", "hyphenation")))))) { Launcher = "word.page.dialog", Rank = 2 },
        new RibbonGroup("word.group.spacing", "paragraph",
            new StackBlock(Spin("word.indent.left", "indent.left", RibbonUnit.Centimeters, -10, 40, 0.1), Spin("word.indent.right", "indent.right", RibbonUnit.Centimeters, -10, 40, 0.1)) { Caption = "word.caption.indent" },
            new StackBlock(Spin("word.space.before", "space.before", RibbonUnit.Points, 0, 1584, 6), Spin("word.space.after", "space.after", RibbonUnit.Points, 0, 1584, 6)) { Caption = "word.caption.spacing" }) { Launcher = "word.paragraph.dialog", Rank = 3 },
        new RibbonGroup("word.group.arrange", "position", Big(Position("word.object")), Big(Wrap("word.object")), Arrange("word.object"), Big(Align("word.object.align"))),
    ];

    private static RibbonGroup[] References() =>
    [
        new RibbonGroup("word.group.toc", "toc",
            Big(Menu("word.toc", "toc", Popup(Rows(Pick("toc.auto1", "word.toc.insert", "auto1", art: "toc.auto1"), Pick("toc.auto2", "word.toc.insert", "auto2", art: "toc.auto2"), Line, Entry("word.toc.dialog", "toc"), Entry("word.toc.remove", "eraser"))))),
            Stack(Menu("word.toc.level", "toc.add", Pick("toc.level.0", "word.toc.level.set", "0"), Pick("toc.level.1", "word.toc.level.set", "1"), Pick("toc.level.2", "word.toc.level.set", "2"), Pick("toc.level.3", "word.toc.level.set", "3")),
                Button("word.toc.update", "toc.update", "F9"))) { Rank = 1 },
        new RibbonGroup("word.group.footnotes", "footnote", Big(Button("word.footnote", "footnote")), Stack(Button("word.endnote", "endnote"), Button("word.footnote.next", "footnote.next"), Button("word.footnote.show", "footnote.show"))) { Launcher = "word.footnote.dialog", Rank = 2 },
        new RibbonGroup("word.group.captions", "caption", Big(Button("word.caption", "caption")), Stack(Button("word.tof", "tof"), Button("word.crossref", "crossref"))),
    ];

    private static RibbonGroup[] Review() =>
    [
        new RibbonGroup("word.group.proofing", "spelling", Big(Toggle("word.spelling", "spelling", "F7")), Big(Menu("word.language", "language", Popup(new ChoicesPart("word.language.set")))), Big(Button("word.shortwords", "shortwords")), Big(Button("word.count", "count"))) { Rank = 1 },
        new RibbonGroup("word.group.comments", "comment",
            Big(Button("word.comment.new", "comment.new")), Big(Split("word.comment.delete", "comment.delete", Popup(Rows(Entry("word.comment.delete", "comment.delete"), Entry("word.comment.delete.all", "comment.delete"))))),
            Big(Button("word.comment.prev", "comment.prev")), Big(Button("word.comment.next", "comment.next")), Big(Toggle("word.comment.show", "comment.show"))) { Rank = 2 },
    ];

    private static RibbonGroup[] View() =>
    [
        new RibbonGroup("word.group.show", "show", Stack(Check("word.view.ruler"), Check("word.view.marks"), Check("word.view.navigation"))) { Rank = 3 },
        new RibbonGroup("word.group.zoom", "zoom",
            Big(Menu("word.zoom", "zoom", ZoomRows("word.zoom.set"))), Big(Button("word.zoom.100", "zoom.100", "Ctrl+0")),
            Stack(Button("word.zoom.page", "page.one"), Button("word.zoom.pages", "page.many"), Button("word.zoom.width", "page.width"))) { Rank = 2 },
        new RibbonGroup("word.group.paper", "paper.light", Big(Toggle("word.view.light", "paper.light")), Big(Toggle("word.view.dark", "paper.dark"))) { Rank = 1 },
    ];

    private static RibbonGroup[] Table() =>
    [
        new RibbonGroup("word.group.table.options", "header.repeat", Stack(Check("word.table.header"), Check("word.table.total"), Check("word.table.banded"), Check("word.table.first"), Check("word.table.last"), Check("word.table.bandedcols"))),
        new RibbonGroup("word.group.table.styles", "table.style",
            new GalleryBlock(Gallery("word.table.style", "table.style", 72, 2, 7, Popup(new ChoicesPart("word.table.style", 7, 68, 52), Rows(Line, Entry("word.table.style.clear", "eraser"))))),
            Stack(Color("word.table.shading", "fill", "color.none"), Borders("word.table.borders"))) { Rank = 4 },
        new RibbonGroup("word.group.table.rows", "row.below",
            Big(Menu("word.table.delete", "table.delete", Entry("word.table.delete.cells", "cells.delete"), Entry("word.table.delete.columns", "col.delete"), Entry("word.table.delete.rows", "row.delete"), Line, Entry("word.table.delete.table", "table.delete"))),
            Big(Button("word.table.row.above", "row.above")), Big(Button("word.table.row.below", "row.below")), Big(Button("word.table.col.left", "col.left")), Big(Button("word.table.col.right", "col.right"))) { Rank = 5 },
        new RibbonGroup("word.group.table.merge", "cells.merge", Stack(Button("word.table.merge", "cells.merge"), Button("word.table.split", "cells.split"), Button("word.table.splittable", "break.section"))) { Rank = 3 },
        new RibbonGroup("word.group.table.size", "width",
            Stack(Spin("word.table.height", "height", RibbonUnit.Centimeters, 0, 55, 0.1), Spin("word.table.width", "width", RibbonUnit.Centimeters, 0.1, 55, 0.1),
                Menu("word.table.autofit", "page.width", Pick("autofit.contents", "word.table.autofit.set", "contents", "width"), Pick("autofit.window", "word.table.autofit.set", "window", "page.width"), Pick("autofit.fixed", "word.table.autofit.set", "fixed", "lock"))),
            Stack(Button("word.table.distribute.rows", "distribute.rows"), Button("word.table.distribute.cols", "distribute.cols"), Toggle("word.table.header.repeat", "header.repeat"))) { Rank = 1 },
        new RibbonGroup("word.group.table.align", "cell.middle.center", Stack([.. CellAlign("word.table.align")])) { Rank = 2 },
    ];

    private static RibbonGroup[] Picture() =>
    [
        new RibbonGroup("word.group.picture.adjust", "picture.edit", Big(Button("word.picture.edit", "picture.edit")), Stack(Button("word.picture.replace", "picture.replace"), Button("word.picture.reset", "picture.reset"), Button("word.picture.crop", "crop"))) { Rank = 3 },
        new RibbonGroup("word.group.picture.layout", "wrap.left",
            Big(Toggle("word.picture.inline", "wrap.inline")), Big(Toggle("word.picture.left", "wrap.left")), Big(Toggle("word.picture.center", "wrap.center")), Big(Toggle("word.picture.right", "wrap.right")), Big(Toggle("word.picture.free", "wrap.free"))) { Rank = 5 },
        new RibbonGroup("word.group.captions", "caption", Big(Button("word.caption", "caption")), Big(Button("word.object.alt", "comment.show"))) { Rank = 4 },
        new RibbonGroup("word.group.arrange", "position", Big(Position("word.object")), Big(Wrap("word.object")), Arrange("word.object"), Big(Align("word.object.align"))) { Rank = 1 },
        new RibbonGroup("word.group.object.look", "pen.color", Big(Outline("word.object.outline"))),
        new RibbonGroup("word.group.object.size", "width", ObjectSize("word.object")) { Rank = 2 },
    ];

    private static RibbonGroup[] Shape() =>
    [
        new RibbonGroup("word.group.object.look", "fill", Stack(Color("word.object.fill", "fill", "color.none"), Outline("word.object.outline"))) { Rank = 3 },
        new RibbonGroup("word.group.object.text", "textbox", Big(Button("word.object.text", "textbox", "F2")), Stack(
            Menu("word.object.text.direction", "text.rotate", Pick("textdirection.horz", "word.object.text.direction.set", "horz", "align.left"), Pick("textdirection.vert", "word.object.text.direction.set", "vert", "rotate"), Pick("textdirection.vert270", "word.object.text.direction.set", "vert270", "rotate.left")),
            Menu("word.object.text.align", "align.middle", Pick("textalign.t", "word.object.text.align.set", "t", "align.top"), Pick("textalign.ctr", "word.object.text.align.set", "ctr", "align.middle"), Pick("textalign.b", "word.object.text.align.set", "b", "align.bottom")),
            Button("word.object.text.margins", "margins"), Toggle("word.object.text.fit", "height"))) { Rank = 4 },
        new RibbonGroup("word.group.arrange", "position", Big(Position("word.object")), Big(Wrap("word.object")), Arrange("word.object"), Big(Align("word.object.align"))) { Rank = 1 },
        new RibbonGroup("word.group.object.size", "width", ObjectSize("word.object")) { Rank = 2 },
    ];

    private static RibbonGroup[] Chart() =>
    [
        new RibbonGroup("word.group.chart.data", "chart.data", Big(Menu("word.chart.type", "chart", Build.Charts("word.chart.type.set"))), Big(Button("word.chart.data", "chart.data"))) { Rank = 3 },
        new RibbonGroup("word.group.chart.parts", "chart.legend", Stack(Check("word.chart.title"), Check("word.chart.legend"), Check("word.chart.labels"))) { Rank = 2 },
        new RibbonGroup("word.group.arrange", "position", Big(Position("word.object")), Big(Wrap("word.object")), Big(Align("word.object.align"))),
        new RibbonGroup("word.group.object.size", "width", ObjectSize("word.object")) { Rank = 1 },
    ];

    private static RibbonGroup[] HeaderFooter() =>
    [
        new RibbonGroup("word.group.hf.insert", "page.number", Big(PageNumber()), Big(Menu("word.date", "date", Popup(new ChoicesPart("word.date.insert")))), Big(Menu("word.field", "field", Popup(new ChoicesPart("word.field.insert")))), Big(Button("word.picture", "picture"))) { Rank = 2 },
        new RibbonGroup("word.group.hf.go", "goto.header", Big(Button("word.hf.header", "goto.header")), Big(Button("word.hf.footer", "goto.footer")), Stack(Button("word.hf.prev", "section.prev"), Button("word.hf.next", "section.next"), Toggle("word.hf.linked", "link"))) { Rank = 1 },
        new RibbonGroup("word.group.hf.options", "header", Stack(Check("word.hf.first"), Check("word.hf.oddeven"), Check("word.hf.body"))) { Rank = 3 },
        new RibbonGroup("word.group.hf.position", "height", Stack(Spin("word.hf.top", "space.before", RibbonUnit.Centimeters, 0, 20, 0.1), Spin("word.hf.bottom", "space.after", RibbonUnit.Centimeters, 0, 20, 0.1))),
        new RibbonGroup("word.group.hf.close", "done", Big(Button("word.hf.close", "done", "Esc"))) { Rank = 4 },
    ];

    // ── popups ──

    private static RibbonItem Underline() => Split("word.underline", "underline", Popup(
        Rows(Picks("underline", "word.underline.style", true, "single", "double", "thick", "dotted", "dash", "dotDash", "wave", "words")),
        Rows(Line, Pick("underline.none", "word.underline.style", "none"), Sub("underline.color", "pen.color", new ColorsPart("word.underline.color", "color.auto")))), "Ctrl+U");

    private static RibbonItem Bullets() => Split("word.bullets", "bullets", Popup(
        new CellsPart(5, 46, 46, Picks("bullet", "word.bullets.set", true, "disc", "circle", "square", "dash", "arrow", "check", "diamond", "star", "triangle", "none")) { Heading = "word.bullets.library" },
        Rows(Line, Entry("word.list.dialog", "bullets"))));

    private static RibbonItem Numbering() => Split("word.numbering", "numbering", Popup(
        new CellsPart(4, 72, 76, Picks("number", "word.numbering.set", true, "decimal.dot", "decimal.paren", "roman.upper", "letter.upper", "letter.paren", "letter.dot", "roman.lower", "none")) { Heading = "word.numbering.library" },
        Rows(Line, Entry("word.numbering.restart", "numbering"), Entry("word.numbering.continue", "numbering"), Entry("word.list.dialog", "numbering"))));

    private static RibbonItem Multilevel() => Menu("word.multilevel", "multilevel", Popup(
        new CellsPart(3, 96, 84, Picks("multilevel", "word.multilevel.set", true, "none", "paren", "decimal", "bullets", "headings", "chapters")) { Heading = "word.multilevel.library" }));

    private static RibbonItem LineSpacing() => Menu("word.spacing", "line.spacing", Popup(
        Rows([.. new[] { 1.0, 1.15, 1.5, 2.0, 2.5, 3.0 }.Select(v => Pick("spacing." + v.ToString("0.0#", System.Globalization.CultureInfo.InvariantCulture), "word.spacing.set", v, art: "spacing"))]),
        Rows(Line, Entry("word.space.before.toggle", "space.before"), Entry("word.space.after.toggle", "space.after"), Line, Entry("word.paragraph.dialog", "paragraph"))));

    private static RibbonItem Borders(string id) => Split(id, "borders", Popup(
        Rows(Picks("border", id + ".set", false, "bottom", "top", "left", "right")),
        Rows([Line, .. Picks("border", id + ".set", false, "none", "all", "outside", "inside")]),
        Rows([Line, .. Picks("border", id + ".set", false, "insideh", "insidev", "diagdown", "diagup")]),
        Rows(Line, Pick("border.rule", "word.rule", "rule", "border.rule"), LineColor(id + ".color"), Entry("word.borders.dialog", "borders"))));

    private static RibbonItem Position(string prefix) => Menu(prefix + ".position", "position", Popup(
        new CellsPart(1, 62, 72, Pick("position.inline", prefix + ".position.set", "inline", art: "position.inline")) { Heading = "position.heading.inline" },
        new CellsPart(3, 62, 72, [.. new[] { "top", "middle", "bottom" }.SelectMany(static v => new[] { "left", "center", "right" }, static (v, h) => v + "." + h).Select(p => Pick("position." + p, prefix + ".position.set", p, art: "position." + p))]) { Heading = "position.heading.wrap" }));

    private static RibbonItem Wrap(string prefix) => Menu(prefix + ".wrap", "wrap", Popup(Rows(
        Pick("wrap.inline", prefix + ".wrap.set", "inline", "wrap.inline"), Line, Pick("wrap.square", prefix + ".wrap.set", "square", "wrap"), Pick("wrap.tight", prefix + ".wrap.set", "tight", "wrap"),
        Pick("wrap.topbottom", prefix + ".wrap.set", "topbottom", "wrap.center"), Line, Pick("wrap.behind", prefix + ".wrap.set", "behind", "wrap.behind"), Pick("wrap.infront", prefix + ".wrap.set", "infront", "wrap.infront"), Line,
        Entry(prefix + ".anchor.move", "wrap.free"), Entry(prefix + ".anchor.fixed", "lock"))));

    private static RibbonPopup HeaderFooterRows(string id) => Popup(
        Rows(Pick("hf.blank", id + ".insert", "blank", art: "hf.blank"), Pick("hf.three", id + ".insert", "three", art: "hf.three"), Pick("hf.title", id + ".insert", "title", art: "hf.title")),
        Rows(Line, Entry(id + ".edit", id == "word.header" ? "header" : "footer"), Entry(id + ".remove", "eraser")));

    private static RibbonItem PageNumber() => Menu("word.pagenumber", "page.number", Popup(Rows(
        Sub("pagenumber.top", "header", Cells("top")), Sub("pagenumber.bottom", "footer", Cells("bottom")), Pick("pagenumber.current", "word.pagenumber.insert", "current", "page.number"), Line,
        Entry("word.pagenumber.from", "page.number.from"), Entry("word.pagenumber.dialog", "page.number"), Entry("word.pagenumber.remove", "eraser"))));

    private static RibbonPart Cells(string edge) => new CellsPart(3, 84, 92, [.. new[] { "left", "center", "right" }.Select(h => Pick("align." + h, "word.pagenumber.insert", edge + "." + h, art: "pagenumber." + edge + "." + h))]) { Labels = true };

    private static RibbonItem[] CellAlign(string id)
    {
        // column by column, because a stack fills its columns from the top
        return [.. new[] { "left", "center", "right" }.SelectMany(static _ => new[] { "top", "middle", "bottom" }, (h, v) => Toggle($"{id}.{v}.{h}", $"cell.{v}.{h}") with { IconOnly = true })];
    }

    internal static RibbonEntry[] ZoomRows(string command) =>
        [.. new[] { 200.0, 150, 125, 100, 75, 50 }.Select(z => new RibbonEntry("zoom." + z.ToString(System.Globalization.CultureInfo.InvariantCulture)) { Command = command, Value = z })];
}
