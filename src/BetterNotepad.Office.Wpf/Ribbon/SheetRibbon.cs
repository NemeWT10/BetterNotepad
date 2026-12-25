using static BetterNotepad.Office.Wpf.Ribbon.Build;

namespace BetterNotepad.Office.Wpf.Ribbon;

/// <summary>The ribbon of an Excel tab as data: which commands there are, how they are grouped and what their popups offer.</summary>
public static partial class SheetRibbon
{
    private static readonly Lazy<RibbonDefinition> Made = new(static () => new RibbonDefinition([Button("sheet.undo", "undo", "Ctrl+Z"), Button("sheet.redo", "redo", "Ctrl+Y")],
    [
        new("sheet.tab.home", null, Home),
        new("sheet.tab.insert", null, Insert),
        new("sheet.tab.layout", null, Layout),
        new("sheet.tab.formulas", null, Formulas),
        new("sheet.tab.data", null, Data),
        new("sheet.tab.review", null, Review),
        new("sheet.tab.view", null, View),
        new("sheet.tab.table", "table", Table),
        new("sheet.tab.chart", "chart", Chart),
        new("sheet.tab.pivot", "pivot", Pivot),
        new("sheet.tab.pivotdesign", "pivot", PivotDesign),
        new("sheet.tab.slicer", "slicer", Slicer),
        new("sheet.tab.timeline", "timeline", Timeline),
        new("sheet.tab.shape", "shape", Shape),
        new("sheet.tab.picture", "picture", Picture),
    ]));

    public static RibbonDefinition Definition => Made.Value;

    private static RibbonGroup[] Home() =>
    [
        new RibbonGroup("sheet.group.clipboard", "paste",
            Hero(Split("sheet.paste", "paste", Popup(Rows(Entry("sheet.paste.values", "paste.text", "Ctrl+Shift+V"), Entry("sheet.paste.formulas", "fx"), Entry("sheet.paste.formats", "paste.keep"), Line, Entry("sheet.paste.transpose", "chart.switch"), Entry("sheet.paste.dialog", "paste"))), "Ctrl+V")),
            Stack(Button("sheet.cut", "cut", "Ctrl+X"), Button("sheet.copy", "copy", "Ctrl+C"), Toggle("sheet.painter", "painter"))) { Rank = 1 },
        new RibbonGroup("sheet.group.font", "font", new RowsBlock(
            Clusters([Font("sheet.font"), Size("sheet.font.size")], [Button("sheet.font.grow", "font.grow"), Button("sheet.font.shrink", "font.shrink")]),
            Clusters([Toggle("sheet.bold", "bold", "Ctrl+B"), Toggle("sheet.italic", "italic", "Ctrl+I"), Underline(), Toggle("sheet.strike", "strike", "Ctrl+5")], [Borders(), Color("sheet.fill", "fill", "color.none"), Color("sheet.font.color", "font.color", "color.auto")])))
            { Launcher = "sheet.format.font", Rank = 6 },
        new RibbonGroup("sheet.group.alignment", "align.center", new RowsBlock(
            Clusters([Toggle("sheet.valign.top", "align.top"), Toggle("sheet.valign.middle", "align.middle"), Toggle("sheet.valign.bottom", "align.bottom")],
                [Menu("sheet.rotate", "text.rotate", Popup(Rows([.. Picks("rotation", "sheet.rotate.set", true, "up45", "down45", "stacked", "up90", "down90", "none"), Line, Entry("sheet.format.align", "text.rotate")])))],
                [Toggle("sheet.wrap", "text.wrap") with { Wide = true }]),
            Clusters([Toggle("sheet.align.left", "align.left"), Toggle("sheet.align.center", "align.center"), Toggle("sheet.align.right", "align.right")], [Button("sheet.outdent", "outdent"), Button("sheet.indent", "indent")],
                [Split("sheet.merge", "cells.center", Popup(Rows(Entry("sheet.merge", "cells.center"), Entry("sheet.merge.across", "distribute.rows"), Entry("sheet.merge.cells", "cells.merge"), Entry("sheet.centeracross", "center.across"), Line,
                    Entry("sheet.unmerge", "cells.split"), Entry("sheet.unmergefill", "split.fill")))) with { Wide = true }])))
            { Launcher = "sheet.format.align", Rank = 5 },
        new RibbonGroup("sheet.group.number", "percent", new RowsBlock(
            Clusters([List("sheet.numfmt", "currency", 150, Popup(Rows([.. NumberFormats(), Line, Entry("sheet.format.number", "more")])))]),
            Clusters([Split("sheet.numfmt.currency", "currency", Popup(Rows(Currency()))), Button("sheet.numfmt.percent", "percent", "Ctrl+Shift+%"), Button("sheet.numfmt.thousands", "thousands", "Ctrl+Shift+!")],
                [Button("sheet.decimals.more", "decimal.more"), Button("sheet.decimals.less", "decimal.less")]))) { Launcher = "sheet.format.number", Rank = 4 },
        new RibbonGroup("sheet.group.styles", "cell.styles",
            Big(Menu("sheet.cf", "conditional", ConditionalFormats())),
            Big(Menu("sheet.table.format", "format.table", Popup(new ChoicesPart("sheet.table.format.set", 7, 68, 52)))),
            Big(Menu("sheet.styles", "cell.styles", Popup(new ChoicesPart("sheet.style", 6, 104, 32), Rows(Line, Entry("sheet.style.new", "plus")))))) { Rank = 3 },
        new RibbonGroup("sheet.group.cells", "cells.insert",
            Big(Split("sheet.cells.insert", "cells.insert", Popup(Rows(Entry("sheet.cells.insert", "cells.insert", "Ctrl+Shift+="), Entry("sheet.rows.insert", "row.above"), Entry("sheet.columns.insert", "col.left"), Line, Entry("sheet.sheet.insert", "plus", "Shift+F11"))))),
            Big(Split("sheet.cells.delete", "cells.delete", Popup(Rows(Entry("sheet.cells.delete", "cells.delete", "Ctrl+-"), Entry("sheet.rows.delete", "row.delete"), Entry("sheet.columns.delete", "col.delete"), Line, Entry("sheet.sheet.delete", "close"))))),
            Big(Menu("sheet.cells.format", "cells.format", Popup(
                new EntriesPart(Entry("sheet.row.height", "row.height"), Entry("sheet.row.autofit", "height"), Entry("sheet.column.width", "width"), Entry("sheet.column.autofit", "page.width")) { Heading = "sheet.format.size" },
                new EntriesPart(Sub("sheet.hide", "hide", Rows(Entry("sheet.rows.hide", keys: "Ctrl+9"), Entry("sheet.columns.hide", keys: "Ctrl+0"), Entry("sheet.sheet.hide"), Line, Entry("sheet.rows.unhide", keys: "Ctrl+Shift+9"), Entry("sheet.columns.unhide"), Entry("sheet.sheet.unhide")))) { Heading = "sheet.format.visibility" },
                new EntriesPart(Entry("sheet.sheet.rename", "case"), Entry("sheet.sheet.move", "chart.switch"), Sub("sheet.sheet.color", "sheet.color", new ColorsPart("sheet.sheet.color.set", "color.none"))) { Heading = "sheet.format.sheets" },
                Rows(Line, Entry("sheet.format.cells", "cells.format", "Ctrl+1")))))) { Rank = 2 },
        new RibbonGroup("sheet.group.editing", "sum",
            Stack(AutoSum(),
                Menu("sheet.fillrange", "fill.down", Entry("sheet.fill.down", "fill.down", "Ctrl+D"), Entry("sheet.fill.right", "fill.right", "Ctrl+R"), Entry("sheet.fill.up", "fill.up"), Entry("sheet.fill.left", "fill.left"), Line, Entry("sheet.fill.series", "fill.series"), Entry("sheet.fill.flash", "fill.flash", "Ctrl+E")),
                Menu("sheet.clear", "eraser", Entry("sheet.clear.all", "eraser"), Entry("sheet.clear.formats", "clear.format"), Entry("sheet.clear.contents", "close", "Delete"), Entry("sheet.clear.comments", "comment.delete"), Entry("sheet.clear.links", "link"))),
            Big(Menu("sheet.sortfilter", "sort.filter", Entry("sheet.sort.asc", "sort"), Entry("sheet.sort.desc", "sort.desc"), Entry("sheet.sort.dialog", "sort.dialog"), Line, Entry("sheet.filter", "filter", "Ctrl+Shift+L"), Entry("sheet.filter.clear", "filter.clear"), Entry("sheet.filter.again", "filter.again"))),
            Big(Menu("sheet.findselect", "find", Entry("sheet.find", "find", "Ctrl+F"), Entry("sheet.replace", "replace", "Ctrl+H"), Entry("sheet.goto", "crossref", "Ctrl+G"), Line, Entry("sheet.select.formulas", "fx"), Entry("sheet.select.comments", "comment"), Entry("sheet.select.constants", "case"), Entry("sheet.select.blanks", "page.blank")))) { Rank = 0 },
    ];

    private static RibbonGroup[] Insert() =>
    [
        new RibbonGroup("sheet.group.tables", "table", Big(Button("sheet.pivot.new", "pivot")), Big(Button("sheet.pivot.recommended", "pivot.recommended")), Big(Button("sheet.table", "table", "Ctrl+T"))) { Rank = 4 },
        new RibbonGroup("sheet.group.illustrations", "picture",
            Big(Split("sheet.picture", "picture", Popup(Rows(Entry("sheet.picture", "file"), Entry("sheet.picture.paste", "paste"))))), Big(Menu("sheet.shape", "shapes", Shapes("sheet.shape.insert"))), Big(Button("sheet.textbox", "textbox"))) { Rank = 1 },
        new RibbonGroup("sheet.group.charts", "chart",
            Big(ChartMenu("column", "clustered", "stacked", "percent")), Big(ChartMenu("line", "plain", "markers", "stacked")), Big(ChartMenu("pie", "plain", "doughnut")),
            Stack(ChartMenu("bar", "clustered", "stacked", "percent"), ChartMenu("area", "plain", "stacked", "percent"), ChartMenu("scatter", "plain", "lines", "smooth")), Big(Button("sheet.pivot.chart", "pivot.chart"))) { Rank = 3 },
        new RibbonGroup("sheet.group.filters", "slicer", Big(Button("sheet.pivot.slicer", "slicer")), Big(Button("sheet.pivot.timeline", "timeline"))),
        new RibbonGroup("sheet.group.links", "link", Big(Button("sheet.link", "link", "Ctrl+K"))),
        new RibbonGroup("sheet.group.comments", "comment.new", Big(Button("sheet.comment.new", "comment.new", "Shift+F2"))),
        new RibbonGroup("sheet.group.symbols", "symbol", Big(Menu("sheet.symbol", "symbol", Popup(new SymbolsPart("sheet.symbol.insert"))))),
    ];

    private static RibbonGroup[] Layout() =>
    [
        new RibbonGroup("sheet.group.page", "margins",
            Big(Menu("sheet.margins", "margins", Popup(Rows([.. Picks("margins", "sheet.margins.set", true, "normal", "wide", "narrow"), Line, Entry("sheet.margins.dialog", "margins")])))),
            Big(Menu("sheet.orientation", "orientation", Popup(Rows(Picks("orientation", "sheet.orientation.set", true, "portrait", "landscape"))))),
            Big(Menu("sheet.paper", "paper.size", Popup(Rows([.. Picks("paper", "sheet.paper.set", true, "a4", "a5", "a3", "b5", "letter", "legal"), Line, Entry("sheet.paper.dialog", "paper.size")])))),
            Big(Menu("sheet.printarea", "print.area", Entry("sheet.printarea.set", "print.area"), Entry("sheet.printarea.clear", "eraser"))),
            Big(Menu("sheet.breaks", "page.break", Entry("sheet.break.insert", "page.break"), Entry("sheet.break.remove", "eraser"), Entry("sheet.break.reset", "undo"))),
            Big(Button("sheet.printtitles", "print.titles")), Big(Button("sheet.headerfooter", "header"))) { Launcher = "sheet.page.dialog", Rank = 3 },
        new RibbonGroup("sheet.group.scale", "scale", Stack(
            List("sheet.scale.width", "scale.width", 112, Popup(Rows(Pages("sheet.scale.width")))), List("sheet.scale.height", "scale.height", 112, Popup(Rows(Pages("sheet.scale.height")))),
            Spin("sheet.scale", "scale", RibbonUnit.Percent, 10, 400, 5, 112))) { Launcher = "sheet.page.dialog", Rank = 2 },
        new RibbonGroup("sheet.group.options", "sheet.options",
            Stack(Check("sheet.grid.show"), Check("sheet.headings.show")), Stack(Check("sheet.grid.print"), Check("sheet.headings.print"))) { Rank = 1 },
        new RibbonGroup("sheet.group.arrange", "front", Arrange("sheet.object"), Big(Align("sheet.object.align"))),
    ];

    private static RibbonGroup[] Formulas() =>
    [
        new RibbonGroup("sheet.group.functions", "fx",
            Hero(Button("sheet.fn.insert", "fx", "Shift+F3")), Big(AutoSum()), Big(Functions("recent")), Big(Functions("financial")), Big(Functions("logical")), Big(Functions("text")), Big(Functions("date")), Big(Functions("lookup")), Big(Functions("math")),
            Big(Menu("sheet.fn.more", "fn.more", Popup(Rows(FunctionsRow("statistical"), FunctionsRow("engineering"), FunctionsRow("information"), FunctionsRow("database")))))) { Rank = 2 },
        new RibbonGroup("sheet.group.names", "names", Big(Button("sheet.names", "names", "Ctrl+F3")), Stack(Button("sheet.name.define", "name.define"), Menu("sheet.name.use", "name.use", Popup(new ChoicesPart("sheet.name.insert"))), Button("sheet.name.create", "name.create", "Ctrl+Shift+F3"))) { Rank = 1 },
        new RibbonGroup("sheet.group.audit", "formulas.show", Stack(Toggle("sheet.formulas.show", "formulas.show", "Ctrl+`"), Button("sheet.errors.next", "warning"), Button("sheet.errors.explain", "info"))),
        new RibbonGroup("sheet.group.calculation", "calc", Big(Menu("sheet.calc.mode", "calc", Popup(Rows(Pick("calc.auto", "sheet.calc.mode.set", "auto"), Pick("calc.manual", "sheet.calc.mode.set", "manual"))))), Stack(Button("sheet.calc.now", "calc.now", "F9"), Button("sheet.calc.sheet", "calc.sheet", "Shift+F9"))) { Rank = 3 },
    ];

    private static RibbonGroup[] Data() =>
    [
        new RibbonGroup("sheet.group.sort", "sort.filter",
            Stack(Button("sheet.sort.asc", "sort"), Button("sheet.sort.desc", "sort.desc")), Big(Button("sheet.sort.dialog", "sort.dialog")),
            Hero(Toggle("sheet.filter", "filter", "Ctrl+Shift+L")), Stack(Button("sheet.filter.clear", "filter.clear"), Button("sheet.filter.again", "filter.again"))) { Rank = 3 },
        new RibbonGroup("sheet.group.tools", "text.columns",
            Big(Button("sheet.numbers.convert", "text.number")), Big(Button("sheet.textcolumns", "text.columns")), Big(Button("sheet.fill.flash", "fill.flash", "Ctrl+E")), Big(Button("sheet.duplicates", "duplicates")),
            Big(Split("sheet.validation", "validation", Popup(Rows(Entry("sheet.validation", "validation"), Entry("sheet.validation.circle", "warning"), Entry("sheet.validation.clear", "eraser"))))),
            Big(Menu("sheet.whatif", "whatif", Entry("sheet.goalseek", "goalseek")))) { Rank = 2 },
        new RibbonGroup("sheet.group.outline", "group",
            Big(Split("sheet.group.rows", "group", Popup(Rows(Entry("sheet.group.rows", "group", "Shift+Alt+Right"), Entry("sheet.group.auto", "group"))))),
            Big(Split("sheet.ungroup.rows", "ungroup", Popup(Rows(Entry("sheet.ungroup.rows", "ungroup", "Shift+Alt+Left"), Entry("sheet.ungroup.all", "eraser"))))),
            Big(Button("sheet.subtotal", "subtotal")), Stack(Button("sheet.detail.show", "detail.show"), Button("sheet.detail.hide", "detail.hide"))) { Rank = 1 },
    ];

    private static RibbonGroup[] Review() =>
    [
        new RibbonGroup("sheet.group.proofing", "spelling", Big(Button("sheet.spelling", "spelling", "F7")), Big(Button("sheet.stats", "count"))) { Rank = 1 },
        new RibbonGroup("sheet.group.comments", "comment",
            Big(Button("sheet.comment.new", "comment.new", "Shift+F2")), Big(Button("sheet.comment.delete", "comment.delete")), Big(Button("sheet.comment.prev", "comment.prev")), Big(Button("sheet.comment.next", "comment.next")), Big(Toggle("sheet.comment.show", "comment.show"))) { Rank = 2 },
        new RibbonGroup("sheet.group.protect", "lock", Big(Toggle("sheet.protect", "lock")), Big(Toggle("sheet.protect.book", "lock.book"))),
    ];

    private static RibbonGroup[] View() =>
    [
        new RibbonGroup("sheet.group.show", "show", Stack(Check("sheet.grid.show"), Check("sheet.headings.show"), Check("sheet.formulabar.show"))) { Rank = 3 },
        new RibbonGroup("sheet.group.zoom", "zoom", Big(Menu("sheet.zoom", "zoom", WordRibbon.ZoomRows("sheet.zoom.set"))), Big(Button("sheet.zoom.100", "zoom.100")), Big(Button("sheet.zoom.selection", "zoom.selection"))) { Rank = 1 },
        new RibbonGroup("sheet.group.window", "freeze", Big(Menu("sheet.freeze", "freeze", Entry("sheet.freeze.header", "freeze.header"), Line, Entry("sheet.freeze.panes", "freeze"), Entry("sheet.freeze.row", "freeze.row"), Entry("sheet.freeze.column", "freeze.col"), Line, Entry("sheet.unfreeze", "eraser")))) { Rank = 2 },
        new RibbonGroup("sheet.group.paper", "paper.light", Big(Toggle("sheet.view.light", "paper.light")), Big(Toggle("sheet.view.dark", "paper.dark"))),
    ];

    private static RibbonGroup[] Table() =>
    [
        new RibbonGroup("sheet.group.table.name", "table", Stack(new RibbonItem("sheet.table.name", RibbonKind.Combo, "case") { Width = 118, Editable = true }, Button("sheet.table.resize", "table.resize"))) { Rank = 3 },
        new RibbonGroup("sheet.group.table.tools", "table.convert", Big(Button("sheet.pivot.new", "pivot")), Big(Button("sheet.duplicates", "duplicates")), Big(Button("sheet.table.convert", "table.convert"))) { Rank = 1 },
        new RibbonGroup("sheet.group.table.options", "header.repeat", Stack(Check("sheet.table.header"), Check("sheet.table.total"), Check("sheet.table.banded"), Check("sheet.table.first"), Check("sheet.table.last"), Check("sheet.table.bandedcols"), Check("sheet.table.filter"))) { Rank = 2 },
        new RibbonGroup("sheet.group.table.styles", "table.style", new GalleryBlock(Gallery("sheet.table.style", "table.style", 72, 3, 12, Popup(new ChoicesPart("sheet.table.style", 7, 68, 52), Rows(Line, Entry("sheet.table.style.clear", "eraser")))))) { Rank = 4 },
    ];

    private static RibbonGroup[] Chart() =>
    [
        new RibbonGroup("sheet.group.chart.type", "chart", Big(Menu("sheet.chart.type", "chart", Build.Charts("sheet.chart.type.set")))) { Rank = 4 },
        new RibbonGroup("sheet.group.chart.data", "chart.data", Big(Button("sheet.chart.switch", "chart.switch")), Big(Button("sheet.chart.data", "chart.data"))) { Rank = 3 },
        new RibbonGroup("sheet.group.chart.parts", "chart.legend",
            Big(Menu("sheet.chart.title", "chart.title", Popup(Rows(Pick("chart.title.none", "sheet.chart.title.set", "none"), Pick("chart.title.above", "sheet.chart.title.set", "above"), Pick("chart.title.overlay", "sheet.chart.title.set", "overlay"))))),
            Big(Menu("sheet.chart.legend", "chart.legend", Popup(Rows(Pick("chart.legend.none", "sheet.chart.legend.set", "none"), Pick("align.right", "sheet.chart.legend.set", "right"), Pick("align.top", "sheet.chart.legend.set", "top"), Pick("align.left", "sheet.chart.legend.set", "left"), Pick("align.bottom", "sheet.chart.legend.set", "bottom"))))),
            Stack(Check("sheet.chart.labels"), Check("sheet.chart.grid"), Check("sheet.chart.axes"))) { Rank = 2 },
        new RibbonGroup("sheet.group.object.look", "fill", Stack(Color("sheet.object.fill", "fill", "color.none"), Outline("sheet.object.outline"))) { Rank = 1 },
        new RibbonGroup("sheet.group.arrange", "front", Arrange("sheet.object"), Big(Align("sheet.object.align"))),
        new RibbonGroup("sheet.group.object.size", "width", ObjectSize("sheet.object")),
    ];

    /// <summary>For shapes, text boxes, lines and groups.</summary>
    private static RibbonGroup[] Shape() =>
    [
        new RibbonGroup("sheet.group.object.look", "pen.color", Big(Button("sheet.object.text", "textbox")), Stack(Color("sheet.object.fill", "fill", "color.none"), Outline("sheet.object.outline"))) { Rank = 1 },
        new RibbonGroup("sheet.group.arrange", "front", Arrange("sheet.object"), Big(Align("sheet.object.align")), Big(Button("sheet.object.alt", "comment.show"))),
        new RibbonGroup("sheet.group.object.size", "width", ObjectSize("sheet.object")) { Rank = 2 },
    ];

    private static RibbonGroup[] Picture() =>
    [
        new RibbonGroup("sheet.group.picture.adjust", "picture.edit", Big(Button("sheet.picture.edit", "picture.edit")), Stack(Button("sheet.picture.replace", "picture.replace"), Button("sheet.picture.reset", "picture.reset"), Button("sheet.picture.crop", "crop"))) { Rank = 3 },
        new RibbonGroup("sheet.group.object.look", "pen.color", Stack(Color("sheet.object.fill", "fill", "color.none"), Outline("sheet.object.outline"))) { Rank = 1 },
        new RibbonGroup("sheet.group.arrange", "front", Arrange("sheet.object"), Big(Align("sheet.object.align")), Big(Button("sheet.object.alt", "comment.show"))),
        new RibbonGroup("sheet.group.object.size", "width", ObjectSize("sheet.object")) { Rank = 2 },
    ];

    // ── popups ──

    private static RibbonItem Underline() => Split("sheet.underline", "underline", Popup(Rows(Picks("underline", "sheet.underline.style", true, "single", "double"))), "Ctrl+U");

    private static RibbonItem Borders() => Split("sheet.borders", "borders", Popup(
        Rows(Picks("border", "sheet.borders.set", false, "bottom", "top", "left", "right")),
        Rows([Line, .. Picks("border", "sheet.borders.set", false, "none", "all", "outside", "thick")]),
        Rows([Line, .. Picks("border", "sheet.borders.set", false, "double", "thickbottom", "topbottom")]),
        Rows(Line, LineColor("sheet.borders.color"), Entry("sheet.format.border", "borders"))));

    private static RibbonItem AutoSum() => Split("sheet.sum", "sum", Popup(Rows([.. Picks("sum", "sheet.sum.insert", false, "sum", "average", "count", "max", "min").Select(static e => e with { Icon = null }), Line, Entry("sheet.fn.insert", "fx")])), "Alt+=");

    /// <summary>Number formats by name; the list shows an example under each name.</summary>
    private static RibbonEntry[] NumberFormats() => Picks("numfmt", "sheet.numfmt", true, "general", "number", "currency", "accounting", "date", "longdate", "time", "percent", "fraction", "scientific", "text");

    private static RibbonEntry[] Currency() => Picks("currency", "sheet.numfmt.currency.set", true, "pln", "eur", "usd", "gbp", "chf");

    private static RibbonEntry[] Pages(string command) => [Pick("scale.auto", command, "auto"), .. Enumerable.Range(1, 5).Select(n => Pick("scale." + n, command, n.ToString(System.Globalization.CultureInfo.InvariantCulture)))];

    private static RibbonItem ChartMenu(string type, params string[] kinds) => Menu("sheet.chart." + type, "chart." + type, Popup(new CellsPart(kinds.Length, 84, 78, [.. kinds.Select(k => Pick("chart." + type + "." + k, "sheet.chart.insert", type + "." + k, art: "chart." + type + "." + k))]) { Labels = true }));

    private static RibbonItem Functions(string category) => Menu("sheet.fn." + category, "fn." + category, Popup(new ChoicesPart("sheet.fn." + category + ".insert", 1, 300), Rows(Line, Entry("sheet.fn.insert", "fx"))));

    private static RibbonEntry FunctionsRow(string category) => Sub("sheet.fn." + category, "fn.more", new ChoicesPart("sheet.fn." + category + ".insert", 1, 300));

    private static RibbonPopup ConditionalFormats() => Popup(Rows(
        Sub("cf.highlight", "cf.highlight", Rows(Entry("sheet.cf.greater"), Entry("sheet.cf.less"), Entry("sheet.cf.between"), Entry("sheet.cf.equal"), Entry("sheet.cf.text"), Entry("sheet.cf.date"), Entry("sheet.cf.duplicates"))),
        Sub("cf.top", "cf.top", Rows(Entry("sheet.cf.top10"), Entry("sheet.cf.top10percent"), Entry("sheet.cf.bottom10"), Entry("sheet.cf.bottom10percent"), Line, Entry("sheet.cf.above"), Entry("sheet.cf.below"))),
        Line,
        Sub("cf.bars", "cf.bars", new CellsPart(3, 52, 44, Picks("cf.bar", "sheet.cf.bars", true, "blue", "green", "red", "orange", "lightblue", "purple"))),
        Sub("cf.scales", "cf.scales", new CellsPart(4, 52, 44, Picks("cf.scale", "sheet.cf.scales", true, "green-yellow-red", "red-yellow-green", "green-white-red", "red-white-green", "blue-white-red", "red-white-blue", "white-red", "red-white", "green-white", "white-green", "green-yellow", "yellow-green"))),
        Sub("cf.icons", "cf.icons", new CellsPart(3, 92, 34, Picks("cf.icon", "sheet.cf.icons", true, "3Arrows", "3TrafficLights1", "3Symbols", "3Flags", "3Signs", "4Arrows", "4Rating", "5Arrows", "5Quarters"))),
        Line, Entry("sheet.cf.new", "cf.new"), Sub("cf.clear", "cf.clear", Rows(Entry("sheet.cf.clear.selection"), Entry("sheet.cf.clear.sheet"))), Entry("sheet.cf.manage", "cf.manage")));
}
