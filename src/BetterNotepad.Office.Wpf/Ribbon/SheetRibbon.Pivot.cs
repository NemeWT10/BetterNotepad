using static BetterNotepad.Office.Wpf.Ribbon.Build;

namespace BetterNotepad.Office.Wpf.Ribbon;

/// <summary>The tabs of pivot tables, slicers and timelines.</summary>
public static partial class SheetRibbon
{
    private static RibbonGroup[] Pivot() =>
    [
        new RibbonGroup("sheet.group.pivot.table", "pivot", Stack(new RibbonItem("sheet.pivot.name", RibbonKind.Combo, "case") { Width = 138, Editable = true },
            Split("sheet.pivot.options", "pivot.settings", Popup(Rows(Entry("sheet.pivot.options", "pivot.settings"), Entry("sheet.pivot.pages", "page.many")))))) { Rank = 6 },
        new RibbonGroup("sheet.group.pivot.field", "pivot.settings", Stack(new RibbonItem("sheet.pivot.field", RibbonKind.Combo, "case") { Width = 138, Editable = true }, Button("sheet.pivot.field.settings", "pivot.settings")),
            Stack(Button("sheet.pivot.expand", "detail.show"), Button("sheet.pivot.collapse", "detail.hide"))) { Rank = 6 },
        new RibbonGroup("sheet.group.pivot.group", "group", Stack(Button("sheet.pivot.group", "group", "Shift+Alt+Right"), Button("sheet.pivot.ungroup", "ungroup", "Shift+Alt+Left"))) { Rank = 3 },
        new RibbonGroup("sheet.group.pivot.filter", "slicer", Big(Button("sheet.pivot.slicer", "slicer")), Big(Button("sheet.pivot.timeline", "timeline")), Big(Button("sheet.pivot.connections", "pivot.relations"))) { Rank = 5 },
        new RibbonGroup("sheet.group.pivot.data", "pivot.refresh", Hero(Split("sheet.pivot.refresh", "pivot.refresh", Popup(Rows(Entry("sheet.pivot.refresh", "pivot.refresh", "Alt+F5"), Entry("sheet.pivot.refresh.all", "pivot.refresh"))), "Alt+F5")),
            Big(Button("sheet.pivot.source", "pivot.source"))) { Rank = 8, Keep = true },
        new RibbonGroup("sheet.group.pivot.actions", "pivot.select", Big(Menu("sheet.pivot.clear", "pivot.clear", Entry("sheet.pivot.clear.filters", "filter.clear"), Entry("sheet.pivot.clear.all", "eraser"), Line, Entry("sheet.pivot.delete", "table.delete"))),
            Big(Menu("sheet.pivot.select", "pivot.select", Popup(Rows([.. Picks("pivot.select", "sheet.pivot.select.set", false, "all", "labels", "values", "item").Select(static e => e with { Icon = null })])))),
            Big(Button("sheet.pivot.move", "pivot.move"))) { Rank = 2 },
        new RibbonGroup("sheet.group.pivot.calc", "pivot.calculated", Big(Menu("sheet.pivot.calc", "pivot.calculated", Entry("sheet.pivot.calc.field", "pivot.calculated"), Entry("sheet.pivot.calc.item", "pivot.calculated")))) { Rank = 1 },
        new RibbonGroup("sheet.group.pivot.tools", "pivot.chart", Big(Button("sheet.pivot.chart", "pivot.chart"))),
        new RibbonGroup("sheet.group.pivot.show", "pivot.fields", Big(Toggle("sheet.pivot.list", "pivot.fields")), Stack(Toggle("sheet.pivot.buttons", "pivot.buttons"), Toggle("sheet.pivot.headers", "pivot.headers"), Toggle("sheet.pivot.chartbuttons", "pivot.chart"))) { Rank = 7 },
    ];

    private static RibbonGroup[] PivotDesign() =>
    [
        new RibbonGroup("sheet.group.pivot.layout", "pivot.layout",
            Big(Menu("sheet.pivot.subtotals", "pivot.subtotals", Popup(Rows(Picks("pivot.subtotals", "sheet.pivot.subtotals.set", true, "none", "bottom", "top").Select(static e => e with { Art = null }).ToArray())))),
            Big(Menu("sheet.pivot.totals", "pivot.totals", Popup(Rows(Picks("pivot.totals", "sheet.pivot.totals.set", true, "none", "both", "rows", "columns").Select(static e => e with { Art = null }).ToArray())))),
            Big(Menu("sheet.pivot.form", "pivot.layout", Popup(Rows([.. Picks("pivot.form", "sheet.pivot.form.set", true, "compact", "outline", "tabular").Select(static e => e with { Art = null })]), Rows(Line, Entry("sheet.pivot.repeat"), Entry("sheet.pivot.norepeat"))))),
            Big(Menu("sheet.pivot.blank", "pivot.blank", Entry("sheet.pivot.blank.add", "pivot.blank"), Entry("sheet.pivot.blank.remove", "eraser")))) { Rank = 3 },
        new RibbonGroup("sheet.group.pivot.styleoptions", "header.repeat", Stack(Check("sheet.pivot.rowheads"), Check("sheet.pivot.columnheads"), Check("sheet.pivot.rowbands"), Check("sheet.pivot.columnbands"))) { Rank = 2 },
        new RibbonGroup("sheet.group.pivot.styles", "table.style", new GalleryBlock(Gallery("sheet.pivot.style", "table.style", 72, 3, 12, Popup(new ChoicesPart("sheet.pivot.style", 7, 68, 52), Rows(Line, Entry("sheet.pivot.style.clear", "eraser")))))) { Rank = 4 },
    ];

    private static RibbonGroup[] Slicer() =>
    [
        new RibbonGroup("sheet.group.slicer", "slicer", Stack(new RibbonItem("sheet.slicer.caption", RibbonKind.Combo, "case") { Width = 128, Editable = true }, Button("sheet.slicer.settings", "pivot.settings")), Big(Button("sheet.slicer.connections", "pivot.relations"))) { Rank = 3 },
        new RibbonGroup("sheet.group.slicer.styles", "table.style", new GalleryBlock(Gallery("sheet.slicer.style", "table.style", 72, 2, 8, Popup(new ChoicesPart("sheet.slicer.style", 6, 68, 52))))) { Rank = 4 },
        new RibbonGroup("sheet.group.slicer.buttons", "columns", Stack(Spin("sheet.slicer.columns", "columns", RibbonUnit.None, 1, 40, 1), Spin("sheet.slicer.height", "height", RibbonUnit.Centimeters, 0.2, 10, 0.1), Toggle("sheet.slicer.multi", "slicer.multi", "Alt+S"))) { Rank = 2 },
        new RibbonGroup("sheet.group.arrange", "front", Arrange("sheet.object"), Big(Align("sheet.object.align"))),
        new RibbonGroup("sheet.group.object.size", "width", ObjectSize("sheet.object")) { Rank = 1 },
    ];

    private static RibbonGroup[] Timeline() =>
    [
        new RibbonGroup("sheet.group.timeline", "timeline", Stack(new RibbonItem("sheet.timeline.caption", RibbonKind.Combo, "case") { Width = 128, Editable = true }), Big(Button("sheet.slicer.connections", "pivot.relations"))) { Rank = 3 },
        new RibbonGroup("sheet.group.slicer.styles", "table.style", new GalleryBlock(Gallery("sheet.timeline.style", "table.style", 72, 2, 8, Popup(new ChoicesPart("sheet.timeline.style", 6, 68, 52))))) { Rank = 4 },
        new RibbonGroup("sheet.group.timeline.show", "show", Big(Menu("sheet.timeline.level", "timeline", Popup(Rows(Picks("timeline.level", "sheet.timeline.level.set", true, "years", "quarters", "months", "days").Select(static e => e with { Art = null }).ToArray())))),
            Stack(Check("sheet.timeline.header"), Check("sheet.timeline.label"), Check("sheet.timeline.scroll"), Check("sheet.timeline.levels"))) { Rank = 2 },
        new RibbonGroup("sheet.group.arrange", "front", Arrange("sheet.object"), Big(Align("sheet.object.align"))),
        new RibbonGroup("sheet.group.object.size", "width", ObjectSize("sheet.object")) { Rank = 1 },
    ];
}
