using static BetterNotepad.Office.Wpf.Ribbon.Build;

namespace BetterNotepad.Office.Wpf.Ribbon;

/// <summary>
/// The ribbon of a PowerPoint tab as data: which commands there are, how they are grouped and what their popups offer. Galleries that are the
/// same in every presentation come from <see cref="SlidesGalleries"/>; layouts, themes and variants from the view.
/// </summary>
public static class SlidesRibbon
{
    private static readonly Lazy<RibbonDefinition> Made = new(static () => new RibbonDefinition(
        [Button("slides.undo", "undo", "Ctrl+Z"), Button("slides.redo", "redo", "Ctrl+Y"), Button("slides.show.start", "show.start", "F5")],
    [
        new("slides.tab.home", null, Home),
        new("slides.tab.insert", null, Insert),
        new("slides.tab.design", null, Design),
        new("slides.tab.transitions", null, Transitions),
        new("slides.tab.animations", null, Animations),
        new("slides.tab.show", null, Show),
        new("slides.tab.review", null, Review),
        new("slides.tab.view", null, View),
        new("slides.tab.master", "master", Master) { First = true },
        new("slides.tab.shape", "shape", Shape),
        new("slides.tab.picture", "picture", Picture),
        new("slides.tab.table", "table", Table),
        new("slides.tab.chart", "chart", Chart),
        new("slides.tab.equation", "equation", static () => Build.Equation("slides")),
        new("slides.tab.media", "media", Media),
    ]));

    public static RibbonDefinition Definition => Made.Value;

    private static RibbonGroup[] Home() =>
    [
        new RibbonGroup("slides.group.clipboard", "paste",
            Hero(Split("slides.paste", "paste", Popup(Rows(Entry("slides.paste.theme", "paste.merge"), Entry("slides.paste.keep", "paste.keep"), Entry("slides.paste.picture", "picture"), Entry("slides.paste.text", "paste.text", "Ctrl+Shift+V"))), "Ctrl+V")),
            Stack(Button("slides.cut", "cut", "Ctrl+X"), Split("slides.copy", "copy", Popup(Rows(Entry("slides.copy", "copy", "Ctrl+C"), Entry("slides.duplicate", "duplicate", "Ctrl+D"))), "Ctrl+C"), Toggle("slides.painter", "painter", "Ctrl+Shift+C"))) { Rank = 2 },
        new RibbonGroup("slides.group.slides", "slide.new", Hero(NewSlide()),
            Stack(Menu("slides.layout", "slide.layout", Popup(new ChoicesPart("slides.layout.set", 3, 132, 96) { Labels = true })), Button("slides.layout.reset", "slide.reset"), Sections())) { Rank = 4, Keep = true },
        new RibbonGroup("slides.group.font", "font", new RowsBlock(
            Clusters([Font("slides.font"), Size("slides.font.size")], [Button("slides.font.grow", "font.grow", "Ctrl+Shift+."), Button("slides.font.shrink", "font.shrink", "Ctrl+Shift+,")], [Button("slides.format.clear", "clear.format", "Ctrl+Space")]),
            Clusters([Toggle("slides.bold", "bold", "Ctrl+B"), Toggle("slides.italic", "italic", "Ctrl+I"), Toggle("slides.underline", "underline", "Ctrl+U"), Toggle("slides.shadow", "text.shadow"), Toggle("slides.strike", "strike")],
                [Spacing(), CaseMenu("slides.case")],
                [Highlight("slides.highlight"), Color("slides.font.color", "font.color", "color.auto")]))) { Launcher = "slides.font.dialog", Rank = 6, Keep = true },
        new RibbonGroup("slides.group.paragraph", "paragraph", new RowsBlock(
            Clusters([Bullets(), Numbering()], [Button("slides.outdent", "outdent", "Shift+Tab"), Button("slides.indent", "indent", "Tab")], [LineSpacing()]),
            Clusters([Toggle("slides.align.left", "align.left", "Ctrl+L"), Toggle("slides.align.center", "align.center", "Ctrl+E"), Toggle("slides.align.right", "align.right", "Ctrl+R"), Toggle("slides.align.justify", "align.justify", "Ctrl+J")], [Columns()])),
            Stack(Direction(), VerticalAlign(), Fit())) { Launcher = "slides.paragraph.dialog", Rank = 5, Keep = true },
        new RibbonGroup("slides.group.drawing", "shapes",
            Big(Menu("slides.shape", "shapes", SlidesShapes.Insert("slides.shape.insert"))), Big(ArrangeAll()), Big(Menu("slides.style", "shape.styles", ShapeStyles())),
            Stack(Fill(), Outline(), Effects())) { Rank = 3 },
        new RibbonGroup("slides.group.editing", "find", Stack(Button("slides.find", "find", "Ctrl+F"),
            Split("slides.replace", "replace", Popup(Rows(Entry("slides.replace", "replace", "Ctrl+H"), Entry("slides.fonts", "fonts.check"))), "Ctrl+H"),
            Menu("slides.select", "select", Entry("slides.select.all", "select.all", "Ctrl+A"), Entry("slides.select.objects", "select"), Line, Entry("slides.selection", "selection.pane", "Alt+F10")))) { Rank = 1 },
        new RibbonGroup("slides.group.export", "print", Big(Export())),
    ];

    private static RibbonGroup[] Insert() =>
    [
        new RibbonGroup("slides.group.slides", "slide.new", Big(NewSlide())) { Rank = 6 },
        new RibbonGroup("slides.group.tables", "table", Big(Menu("slides.table", "table", Popup(new TableSizePart("slides.table.insert"), Rows(Line, Entry("slides.table.dialog", "table")))))) { Rank = 6 },
        new RibbonGroup("slides.group.images", "picture", Big(Split("slides.picture", "picture", Popup(Rows(FromFile("slides.picture"), Entry("slides.picture.paste", "paste")))))) { Rank = 6 },
        new RibbonGroup("slides.group.illustrations", "shapes", Big(Menu("slides.shape", "shapes", SlidesShapes.Insert("slides.shape.insert"))), Big(Menu("slides.chart", "chart", Build.Charts("slides.chart.insert")))) { Rank = 5 },
        new RibbonGroup("slides.group.links", "link", Big(Button("slides.link", "link", "Ctrl+K"))),
        new RibbonGroup("slides.group.comments", "comment.new", Big(Button("slides.comment.new", "comment.new"))),
        new RibbonGroup("slides.group.text", "textbox", Big(Button("slides.textbox", "textbox")), Big(Button("slides.headerfooter", "slide.footer")), Big(Menu("slides.wordart", "wordart", Popup(new ChoicesPart("slides.wordart.insert", 6, 58, 52)))),
            Big(Menu("slides.date", "date", Popup(new ChoicesPart("slides.date.insert")))), Big(SlideNumber())) { Rank = 3 },
        new RibbonGroup("slides.group.symbols", "symbol",
            Big(Split("slides.equation", "equation", Popup(new EquationsPart("slides.equation.insert", ""), Rows(Line, new RibbonEntry("equation.insert") { Command = "slides.equation", Icon = "plus" })), "Alt+=")),
            Big(Menu("slides.symbol", "symbol", Popup(new SymbolsPart("slides.symbol.insert"))))) { Rank = 1 },
        new RibbonGroup("slides.group.media", "video", Big(Button("slides.video", "video")), Big(Button("slides.audio", "audio"))) { Rank = 2 },
    ];

    private static RibbonGroup[] Design() =>
    [
        new RibbonGroup("slides.group.themes", "theme", new GalleryBlock(Gallery("slides.theme", "theme", 98, 3, 9, Popup(new ChoicesPart("slides.theme", 4, 116, 86) { Labels = true }, Rows(Line, Entry("slides.theme.file", "theme")))))) { Rank = 4 },
        new RibbonGroup("slides.group.variants", "palette", new GalleryBlock(Gallery("slides.variant", "palette", 98, 2, 4, Popup(new ChoicesPart("slides.variant", 4, 104, 66)))), Stack(Colors(), Fonts(), Background())) { Rank = 3 },
        new RibbonGroup("slides.group.customize", "slide.size", Big(SlideSize()), Big(Button("slides.background.dialog", "background"))) { Rank = 2 },
    ];

    private static RibbonGroup[] Transitions() =>
    [
        new RibbonGroup("slides.group.preview", "preview", Big(Button("slides.transition.preview", "preview"))) { Rank = 1 },
        new RibbonGroup("slides.group.transition", "transition",
            new GalleryBlock(Gallery("slides.transition", "transition", 78, 3, 14, Popup(new ChoicesPart("slides.transition", 7, 84, 66) { Labels = true })) with { Labels = true }),
            Big(Menu("slides.transition.options", "effect.options", Popup(new ChoicesPart("slides.transition.effect", 1, 220))))) { Rank = 4 },
        new RibbonGroup("slides.group.timing", "duration",
            Stack(Spin("slides.transition.duration", "duration", RibbonUnit.Seconds, 0, 59, 0.25), Button("slides.transition.all", "apply.all")),
            new StackBlock(Check("slides.advance.click"), Spin("slides.advance.after", "advance", RibbonUnit.Seconds, 0, 86399, 1)) { Caption = "slides.caption.advance" }) { Rank = 3 },
    ];

    private static RibbonGroup[] Animations() =>
    [
        new RibbonGroup("slides.group.preview", "preview", Big(Split("slides.anim.preview", "preview", Popup(Rows(Entry("slides.anim.preview", "preview"), Entry("slides.anim.preview.auto", "check")))))) { Rank = 1 },
        new RibbonGroup("slides.group.animation", "animation",
            new GalleryBlock(Gallery("slides.anim", "animation", 78, 3, 12, Popup(new ChoicesPart("slides.anim", 7, 84, 66) { Labels = true, MaxHeight = 560 })) with { Labels = true }),
            Big(Menu("slides.anim.options", "effect.options", Popup(new ChoicesPart("slides.anim.effect", 1, 220), new ChoicesPart("slides.anim.sequence", 1, 220))))) { Rank = 5 },
        new RibbonGroup("slides.group.animation.more", "animation.add", Big(Menu("slides.anim.more", "animation.add", Popup(new ChoicesPart("slides.anim.add", 7, 84, 66) { Labels = true, MaxHeight = 560 }))),
            Stack(Toggle("slides.anim.pane", "animation.pane"), Toggle("slides.anim.painter", "animation.painter", "Alt+Shift+C"))) { Rank = 3 },
        new RibbonGroup("slides.group.timing", "duration",
            Stack(List("slides.anim.start", "anim.start", 128, Popup(Rows(Picks("animstart", "slides.anim.start", false, "click", "with", "after")))),
                Spin("slides.anim.duration", "duration", RibbonUnit.Seconds, 0, 600, 0.25, 128), Spin("slides.anim.delay", "delay", RibbonUnit.Seconds, 0, 600, 0.25, 128)),
            new StackBlock(Button("slides.anim.earlier", "order.earlier", "Ctrl+Up"), Button("slides.anim.later", "order.later", "Ctrl+Down")) { Caption = "slides.caption.order" }) { Rank = 4 },
    ];

    private static RibbonGroup[] Show() =>
    [
        new RibbonGroup("slides.group.start", "show.start", Hero(Button("slides.show.start", "show.start", "F5")), Hero(Button("slides.show.current", "show.current", "Shift+F5"))) { Rank = 4 },
        new RibbonGroup("slides.group.setup", "slide.hide", Big(Toggle("slides.slide.hide", "slide.hide")), Big(Button("slides.show.check", "media.check")), Stack(Button("slides.show.setup", "show.setup"), Check("slides.show.timings"), Check("slides.show.loop"))) { Rank = 2 },
        new RibbonGroup("slides.group.monitors", "screen", Stack(List("slides.show.screen", "screen", 168, Popup(new ChoicesPart("slides.show.screen", 1, 260))), Check("slides.show.presenter"))) { Rank = 3 },
    ];

    private static RibbonGroup[] Review() =>
    [
        new RibbonGroup("slides.group.proofing", "spelling", Big(Toggle("slides.spelling", "spelling", "F7")),
            Big(Menu("slides.language", "language", Popup(new ChoicesPart("slides.language.all") { Heading = "slides.language.all" }, Rows(Line, Sub("slides.language.selection", "select", new ChoicesPart("slides.language.set"))))))) { Rank = 3 },
        new RibbonGroup("slides.group.presentation", "file.size", Big(Button("slides.fonts", "fonts.check")), Big(Button("slides.filesize", "file.size"))) { Rank = 2 },
        new RibbonGroup("slides.group.comments", "comment", Big(Button("slides.comment.new", "comment.new")),
            Big(Split("slides.comment.delete", "comment.delete", Popup(Rows(Entry("slides.comment.delete", "comment.delete"), Entry("slides.comment.delete.slide", "comment.delete"), Entry("slides.comment.delete.all", "comment.delete"))))),
            Big(Button("slides.comment.prev", "comment.prev")), Big(Button("slides.comment.next", "comment.next")), Big(Toggle("slides.comment.show", "comment.show"))) { Rank = 1 },
    ];

    private static RibbonGroup[] View() =>
    [
        new RibbonGroup("slides.group.views", "view.normal", Big(Toggle("slides.view.normal", "view.normal")), Big(Toggle("slides.view.sorter", "view.sorter"))) { Rank = 5 },
        new RibbonGroup("slides.group.masters", "master", Big(Toggle("slides.view.master", "master"))) { Rank = 5 },
        new RibbonGroup("slides.group.show", "show", Stack(Check("slides.view.ruler"), Check("slides.view.grid"), Check("slides.view.guides"), Check("slides.view.snap"), Check("slides.view.smalltext")), Big(Toggle("slides.view.notes", "notes"))) { Launcher = "slides.grid.dialog", Rank = 4 },
        new RibbonGroup("slides.group.zoom", "zoom", Big(Menu("slides.zoom", "zoom", WordRibbon.ZoomRows("slides.zoom.set"))), Big(Button("slides.zoom.fit", "zoom.fit", "Ctrl+0"))) { Rank = 3 },
    ];

    private static RibbonGroup[] Master() =>
    [
        new RibbonGroup("slides.group.master.edit", "master", Big(Button("slides.master.layout.add", "layout.add")), Stack(Button("slides.master.delete", "slide.delete"), Button("slides.master.rename", "case"))) { Rank = 4 },
        new RibbonGroup("slides.group.master.layout", "placeholder",
            Big(Menu("slides.master.placeholder", "placeholder", Popup(Rows(Picks("placeholder", "slides.master.placeholder.insert", false, "content", "text", "picture", "chart", "table", "media"))))),
            Stack(Check("slides.master.title"), Check("slides.master.footers"))) { Rank = 5 },
        new RibbonGroup("slides.group.master.theme", "theme", Big(Menu("slides.master.theme", "theme", Popup(new ChoicesPart("slides.theme", 4, 116, 86) { Labels = true }, Rows(Line, Entry("slides.theme.file", "theme")))))) { Rank = 2 },
        new RibbonGroup("slides.group.background", "background", Stack(Colors(), Fonts(), Background()), Big(Button("slides.background.dialog", "background"))) { Rank = 3 },
        new RibbonGroup("slides.group.customize", "slide.size", Big(SlideSize())) { Rank = 1 },
        new RibbonGroup("slides.group.master.close", "done", Big(Button("slides.master.close", "done"))) { Rank = 6 },
    ];

    private static RibbonGroup[] Shape() =>
    [
        new RibbonGroup("slides.group.shape.insert", "shapes", Big(Menu("slides.shape", "shapes", SlidesShapes.Insert("slides.shape.insert"))), Stack(Menu("slides.shape.edit", "shape.change", SlidesShapes.Change("slides.shape.change")), Button("slides.textbox", "textbox"))) { Rank = 2 },
        new RibbonGroup("slides.group.shape.styles", "shape.styles", new GalleryBlock(Gallery("slides.shape.style", "shape.styles", 62, 3, 7, ShapeStyles())), Stack(Fill(), Outline(), Effects())) { Rank = 5 },
        new RibbonGroup("slides.group.wordart", "wordart", Big(Menu("slides.wordart.styles", "wordart", WordArt())),
            Stack(Color("slides.wordart.fill", "font.color", "color.nofill"), Build.Outline("slides.wordart.outline") with { Icon = "text.outline" },
                Menu("slides.wordart.effects", "text.effects", Popup(Rows(EffectSub("shadow", "slides.wordart.shadow"), EffectSub("reflection", "slides.wordart.reflection"), EffectSub("glow", "slides.wordart.glow")))))) { Rank = 1 },
        new RibbonGroup("slides.group.alt", "alt.text", Big(Button("slides.object.alt", "alt.text"))),
        ArrangeGroup(3),
        SizeGroup(),
    ];

    private static RibbonGroup[] Picture() =>
    [
        new RibbonGroup("slides.group.picture.adjust", "picture.edit", Big(Button("slides.picture.edit", "picture.edit")),
            Stack(Menu("slides.picture.corrections", "picture.light", Popup(
                    new CellsPart(5, 62, 50, Levels("brightness")) { Heading = "slides.picture.brightness" }, new CellsPart(5, 62, 50, Levels("contrast")) { Heading = "slides.picture.contrast" })),
                Menu("slides.picture.color", "picture.color", Popup(new ChoicesPart("slides.picture.recolor", 4, 84, 70) { Labels = true })),
                Menu("slides.picture.opacity", "picture.opacity", Popup(new CellsPart(6, 62, 64, [.. new[] { 0.0, 15, 30, 50, 65, 80 }.Select(static v => Number("opacity", "slides.picture.transparency", v))]) { Labels = true }))),
            Stack(Split("slides.picture.replace", "picture.replace", Popup(Rows(FromFile("slides.picture.replace"), Entry("slides.picture.replace.paste", "paste")))), Button("slides.picture.compress", "compress"), Button("slides.picture.reset", "picture.reset"))) { Rank = 4 },
        new RibbonGroup("slides.group.picture.styles", "picture.style", new GalleryBlock(Gallery("slides.picture.style", "picture.style", 72, 2, 7, Popup(new ChoicesPart("slides.picture.style", 4, 84, 66), Rows(Line, Entry("slides.picture.style.clear", "eraser"))))), Stack(Outline(), Effects())) { Rank = 5 },
        new RibbonGroup("slides.group.alt", "alt.text", Big(Button("slides.object.alt", "alt.text"))),
        ArrangeGroup(1),
        new RibbonGroup("slides.group.object.size", "width", Hero(Split("slides.picture.crop", "crop", Popup(Rows(
            Entry("slides.picture.crop", "crop"),
            new RibbonEntry("slides.picture.crop.shape") { Icon = "shape.change", Popup = SlidesShapes.Change("slides.picture.crop.shape") },
            Sub("slides.picture.crop.ratio", "crop.ratio", Rows(Picks("cropratio", "slides.picture.crop.ratio", false, "1:1", "4:3", "3:2", "16:9", "3:4", "2:3", "9:16").Select(static e => e with { Icon = null }).ToArray())), Line,
            Entry("slides.picture.crop.fill", "crop.fill"), Entry("slides.picture.crop.fit", "crop.fit"))))), ObjectSize("slides.object")) { Launcher = "slides.object.format", Rank = 2 },
    ];

    private static RibbonGroup[] Table() =>
    [
        new RibbonGroup("slides.group.table.options", "header.repeat", Stack(Check("slides.table.header"), Check("slides.table.total"), Check("slides.table.banded"), Check("slides.table.first"), Check("slides.table.last"), Check("slides.table.bandedcols"))) { Rank = 3 },
        new RibbonGroup("slides.group.table.styles", "table.style",
            new GalleryBlock(Gallery("slides.table.style", "table.style", 72, 2, 7, Popup(new ChoicesPart("slides.table.style", 7, 68, 52), Rows(Line, Entry("slides.table.style.clear", "eraser"))))),
            Stack(Color("slides.table.shading", "fill", "color.nofill"), TableBorders())) { Rank = 6 },
        new RibbonGroup("slides.group.table.rows", "row.below",
            Big(Menu("slides.table.delete", "table.delete", Entry("slides.table.delete.columns", "col.delete"), Entry("slides.table.delete.rows", "row.delete"), Line, Entry("slides.table.delete.table", "table.delete"))),
            Big(Button("slides.table.row.above", "row.above")), Big(Button("slides.table.row.below", "row.below")), Big(Button("slides.table.col.left", "col.left")), Big(Button("slides.table.col.right", "col.right"))) { Rank = 7 },
        new RibbonGroup("slides.group.table.merge", "cells.merge", Stack(Button("slides.table.merge", "cells.merge"), Button("slides.table.split", "cells.split"))) { Rank = 5 },
        new RibbonGroup("slides.group.table.size", "width", Stack(Spin("slides.table.height", "height", RibbonUnit.Centimeters, 0.1, 55, 0.1), Spin("slides.table.width", "width", RibbonUnit.Centimeters, 0.1, 55, 0.1)),
            Stack(Button("slides.table.distribute.rows", "distribute.rows"), Button("slides.table.distribute.cols", "distribute.cols"))) { Rank = 2 },
        new RibbonGroup("slides.group.table.align", "cell.middle.center", new RowsBlock(
            Clusters([Toggle("slides.align.left", "align.left", "Ctrl+L"), Toggle("slides.align.center", "align.center", "Ctrl+E"), Toggle("slides.align.right", "align.right", "Ctrl+R")]),
            Clusters([Toggle("slides.valign.top", "align.top"), Toggle("slides.valign.middle", "align.middle"), Toggle("slides.valign.bottom", "align.bottom")])),
            Stack(Direction(), Menu("slides.table.margins", "cell.margins", Popup(Rows(Picks("cellmargin", "slides.table.margins.set", true, "normal", "none", "narrow", "wide")))))) { Rank = 4 },
    ];

    private static RibbonGroup[] Chart() =>
    [
        new RibbonGroup("slides.group.chart.type", "chart", Big(Menu("slides.chart.type", "chart", Build.Charts("slides.chart.type.set")))) { Rank = 5 },
        new RibbonGroup("slides.group.chart.data", "chart.data", Big(Button("slides.chart.data", "chart.data")), Big(Button("slides.chart.switch", "chart.switch"))) { Rank = 5 },
        new RibbonGroup("slides.group.chart.parts", "chart.legend",
            Big(Menu("slides.chart.title", "chart.title", Popup(Rows(Pick("chart.title.none", "slides.chart.title.set", "none"), Pick("chart.title.above", "slides.chart.title.set", "above"), Pick("chart.title.overlay", "slides.chart.title.set", "overlay"))))),
            Big(Menu("slides.chart.legend", "chart.legend", Popup(Rows(Pick("chart.legend.none", "slides.chart.legend.set", "none"), Pick("align.right", "slides.chart.legend.set", "right"), Pick("align.top", "slides.chart.legend.set", "top"), Pick("align.left", "slides.chart.legend.set", "left"), Pick("align.bottom", "slides.chart.legend.set", "bottom"))))),
            Stack(Check("slides.chart.labels"), Check("slides.chart.grid"), Check("slides.chart.axes"))) { Rank = 4 },
        new RibbonGroup("slides.group.object.look", "fill", Stack(Fill(), Outline())) { Rank = 3 },
        new RibbonGroup("slides.group.alt", "alt.text", Big(Button("slides.object.alt", "alt.text"))),
        ArrangeGroup(1),
        SizeGroup(),
    ];

    private static RibbonGroup[] Media() =>
    [
        new RibbonGroup("slides.group.preview", "play", Big(Toggle("slides.media.play", "play"))) { Rank = 5 },
        new RibbonGroup("slides.group.media.options", "volume",
            Big(Menu("slides.media.volume", "volume", Popup(Rows(Picks("volume", "slides.media.volume.set", false, "low", "medium", "high", "mute"))))),
            Stack(List("slides.media.start", "anim.start", 168, Popup(Rows(Picks("mediastart", "slides.media.start", false, "sequence", "auto", "click").Select(static e => e with { Icon = null }).ToArray()))), Check("slides.media.loop"), Check("slides.media.across")),
            Stack(Check("slides.media.fullscreen"), Check("slides.media.hide"))) { Rank = 4 },
        new RibbonGroup("slides.group.object.look", "pen.color", Big(Outline())) { Rank = 1 },
        new RibbonGroup("slides.group.alt", "alt.text", Big(Button("slides.object.alt", "alt.text"))),
        ArrangeGroup(2),
        SizeGroup(),
    ];

    // ── groups and buttons that several tabs have ──

    private static RibbonGroup ArrangeGroup(int rank) => new("slides.group.arrange", "arrange",
        Stack(Split("slides.object.front", "front", Popup(Rows(Entry("slides.object.front", "front", "Ctrl+]"), Entry("slides.object.front.all", "front.all", "Ctrl+Shift+]"))), "Ctrl+]"),
            Split("slides.object.back", "back", Popup(Rows(Entry("slides.object.back", "back", "Ctrl+["), Entry("slides.object.back.all", "back.all", "Ctrl+Shift+["))), "Ctrl+["), Toggle("slides.selection", "selection.pane", "Alt+F10")),
        Stack(Menu("slides.object.align", "align.objects", Popup(AlignRows())), Menu("slides.object.group", "objects.group", GroupRows()), Menu("slides.object.rotate", "rotate", RotateRows()))) { Rank = rank };

    private static RibbonGroup SizeGroup() => new("slides.group.object.size", "width", ObjectSize("slides.object")) { Launcher = "slides.object.format", Rank = 2 };

    private static RibbonItem NewSlide() => Split("slides.new", "slide.new", Popup(new ChoicesPart("slides.new.layout", 3, 132, 96) { Labels = true }, Rows(Line, Entry("slides.slide.duplicate", "duplicate", "Ctrl+Shift+D"))), "Ctrl+M");

    private static RibbonItem Sections() => Menu("slides.section", "section", Entry("slides.section.add", "plus"), Entry("slides.section.rename", "case"), Line,
        Entry("slides.section.remove", "close"), Entry("slides.section.remove.all", "close"), Line, Entry("slides.section.collapse", "section.collapse"), Entry("slides.section.expand", "section.expand"));

    private static RibbonItem ArrangeAll() => Menu("slides.arrange", "arrange", Popup(
        new EntriesPart(Entry("slides.object.front.all", "front.all", "Ctrl+Shift+]"), Entry("slides.object.back.all", "back.all", "Ctrl+Shift+["), Entry("slides.object.front", "front", "Ctrl+]"), Entry("slides.object.back", "back", "Ctrl+[")) { Heading = "slides.heading.order" },
        new EntriesPart(GroupRows()) { Heading = "slides.heading.group" },
        new EntriesPart(Sub("slides.object.align", "align.objects", AlignRows()), Sub("slides.object.rotate", "rotate", Rows(RotateRows())), Entry("slides.selection", "selection.pane", "Alt+F10")) { Heading = "slides.heading.position" }));

    private static RibbonEntry[] GroupRows() => [Entry("slides.object.group.make", "objects.group", "Ctrl+G"), Entry("slides.object.group.split", "objects.ungroup", "Ctrl+Shift+G"), Entry("slides.object.group.again", "objects.regroup", "Ctrl+Shift+J")];

    private static RibbonEntry[] RotateRows() => [Entry("slides.object.rotate.right", "rotate"), Entry("slides.object.rotate.left", "rotate.left"), Line, Entry("slides.object.flip.v", "flip.v"), Entry("slides.object.flip.h", "flip.h"), Line, Entry("slides.object.format", "width")];

    /// <summary>Alignment and equal gaps; the last two rows choose what "aligned" refers to and stay chosen.</summary>
    private static RibbonPart AlignRows()
    {
        const string id = "slides.object.align.set";
        return Rows(Pick("objalign.left", id, "left", "align.objects"), Pick("objalign.center", id, "center", "align.objects.center"), Pick("objalign.right", id, "right", "align.objects.right"), Line,
            Pick("objalign.top", id, "top", "align.objects.top"), Pick("objalign.middle", id, "middle", "align.objects.middle"), Pick("objalign.bottom", id, "bottom", "align.objects.bottom"), Line,
            Pick("distribute.h", id, "distributeH", "distribute.h"), Pick("distribute.v", id, "distributeV", "distribute.v"), Line,
            Pick("alignto.slide", "slides.object.align.to", "slide", "align.slide"), Pick("alignto.selection", "slides.object.align.to", "selection", "select"));
    }

    private static RibbonItem Fill() => new("slides.object.fill", RibbonKind.Color, "fill")
    {
        Popup = Popup(new ColorsPart("slides.object.fill", "color.nofill"), Rows(
            Entry("slides.object.fill.picture", "picture"),
            Sub("slides.object.fill.gradients", "gradient", new ChoicesPart("slides.object.fill.gradient", 4, 58, 48)), Sub("slides.object.fill.patterns", "pattern", new ChoicesPart("slides.object.fill.pattern", 6, 46, 40)))),
    };

    private static RibbonItem Outline()
    {
        const string id = "slides.object.outline";
        var plain = Build.Outline(id);
        var rows = (EntriesPart)plain.Popup!.Parts[1];
        return plain with
        {
            Popup = Popup(plain.Popup.Parts[0], Rows([.. rows.Entries, Sub("outline.ends", null, Rows(Picks("ends", id + ".ends", true, "none", "end", "start", "both", "stealth", "open", "oval", "diamond")))])),
        };
    }

    private static RibbonItem Effects() => Menu("slides.object.effects", "effects", Popup(Rows(EffectSub("shadow", "slides.object.shadow"), EffectSub("reflection", "slides.object.reflection"), EffectSub("glow", "slides.object.glow"), EffectSub("soft", "slides.object.softedge"))));

    /// <summary>One kind of effect with its choices as drawings.</summary>
    private static RibbonEntry EffectSub(string kind, string command)
    {
        RibbonPart cells = kind switch
        {
            "shadow" => new CellsPart(3, 66, 52, Picks("shadow", command, true, "bottomRight", "bottom", "bottomLeft", "right", "center", "left", "topRight", "top", "topLeft")),
            "reflection" => new CellsPart(3, 66, 62, Picks("reflection", command, true, "tight", "half", "full")),
            "soft" => new CellsPart(3, 66, 62, [.. new[] { 1.0, 2.5, 5, 10, 25, 50 }.Select(v => Number("soft", command, v))]) { Labels = true },
            _ => new ChoicesPart(command, 6, 50, 46),
        };
        return Sub("effect." + kind, "effect." + kind, Rows(Pick("effect.none." + kind, command, kind == "soft" ? 0.0 : "none", "close"), Line), cells);
    }

    private static RibbonPopup ShapeStyles() => Popup(new ChoicesPart("slides.shape.style", 7, 60, 48));

    private static RibbonPopup WordArt() => Popup(new ChoicesPart("slides.wordart.style", 6, 58, 52), Rows(Line, Entry("slides.wordart.clear", "eraser")));

    // ── text ──

    private static RibbonItem Spacing() => Menu("slides.spacing.chars", "char.spacing", Popup(
        Rows(new[] { ("tighter", -3.0), ("tight", -1.5), ("normal", 0), ("loose", 3), ("looser", 6) }.Select(static v => Pick("charspace." + v.Item1, "slides.spacing.chars.set", v.Item2, art: "charspace." + v.Item1)).ToArray()), Rows(Line, Entry("slides.font.dialog", "font", "Ctrl+T"))));

    private static RibbonItem Bullets() => Split("slides.bullets", "bullets", Popup(
        new CellsPart(5, 46, 46, Picks("bullet", "slides.bullets.set", true, "disc", "circle", "square", "box", "diamonds", "arrow", "check", "dash", "star", "none")) { Heading = "slides.bullets" }, Rows(Line, Entry("slides.list.dialog", "bullets"))));

    private static RibbonItem Numbering() => Split("slides.numbering", "numbering", Popup(
        new CellsPart(4, 72, 76, Picks("number", "slides.numbering.set", true, "decimal.dot", "decimal.paren", "roman.upper", "letter.upper", "letter.paren", "letter.dot", "roman.lower", "none")) { Heading = "slides.numbering" }, Rows(Line, Entry("slides.list.dialog", "numbering"))));

    private static RibbonItem LineSpacing() => Menu("slides.spacing", "line.spacing", Popup(
        Rows([.. new[] { 1.0, 1.5, 2.0, 2.5, 3.0 }.Select(static v => Pick("spacing." + v.ToString("0.0", System.Globalization.CultureInfo.InvariantCulture), "slides.spacing.set", v, art: "spacing"))]), Rows(Line, Entry("slides.paragraph.dialog", "paragraph"))));

    private static RibbonItem Columns() => Menu("slides.columns", "columns", Popup(Rows(Pick("columns.one", "slides.columns.set", 1.0, art: "columns.one"), Pick("columns.two", "slides.columns.set", 2.0, art: "columns.two"), Pick("columns.three", "slides.columns.set", 3.0, art: "columns.three"), Line, Entry("slides.textbox.format", "textbox"))));

    private static RibbonItem Direction() => Menu("slides.direction", "text.direction", Popup(Rows(
        Pick("textdir.horz", "slides.direction.set", "horz", art: "rotation.none"), Pick("textdir.vert", "slides.direction.set", "vert", art: "rotation.down90"), Pick("textdir.vert270", "slides.direction.set", "vert270", art: "rotation.up90"), Pick("textdir.stacked", "slides.direction.set", "wordArtVert", art: "rotation.stacked"))));

    private static RibbonItem VerticalAlign() => Menu("slides.valign", "align.middle", Entry("slides.valign.top", "align.top"), Entry("slides.valign.middle", "align.middle"), Entry("slides.valign.bottom", "align.bottom"), Line, Entry("slides.textbox.format", "textbox"));

    /// <summary>The button makes the text fit once, on request; the popup says what the box does by itself.</summary>
    private static RibbonItem Fit() => Split("slides.fit", "text.fit", Popup(
        Rows(Entry("slides.fit", "text.fit"), Entry("slides.fit.all", "apply.all")), new EntriesPart(Picks("autofit.text", "slides.autofit.set", true, "none", "shrink", "resize")) { Heading = "slides.heading.autofit" }));

    private static RibbonItem SlideNumber() => Menu("slides.number", "slide.number", Entry("slides.number.show", "slide.number"), Entry("slides.number.skiptitle", "slide.number.skip"), Line, Entry("slides.number.insert", "textbox"), Entry("slides.number.first", "page.number.from"));

    // ── design ──

    private static RibbonItem Colors() => Menu("slides.colors", "palette", Popup(new ChoicesPart("slides.colors.set", 1, 310)));

    private static RibbonItem Fonts() => Menu("slides.themefonts", "font", Popup(new ChoicesPart("slides.themefonts.set", 1, 310)));

    private static RibbonItem Background() => Menu("slides.background", "background", Popup(new ChoicesPart("slides.background.set", 4, 84, 56), Rows(Line, Entry("slides.background.hide", "hide"), Entry("slides.background.reset", "slide.reset"), Entry("slides.background.dialog", "background"))));

    private static RibbonItem SlideSize() => Menu("slides.size", "slide.size", Popup(Rows([.. Picks("slidesize", "slides.size.set", true, "4:3", "16:9"), Line, Entry("slides.size.dialog", "slide.size")])));

    // ── printing and files ──

    private static RibbonItem Export() => Menu("slides.export", "print", Popup(
        new EntriesPart(Pick("print.slides", "slides.print", "slides", "print.slides"), Sub("print.handouts", "print.handouts", new CellsPart(3, 72, 84, Picks("handout", "slides.print", true, "handout1", "handout2", "handout3", "handout4", "handout6", "handout9")) { Labels = true }),
            Pick("print.notes", "slides.print", "notes", "notes"), Pick("print.outline", "slides.print", "outline", "multilevel")) { Heading = "slides.heading.print" },
        new EntriesPart(Entry("slides.export.pdf", "pdf"), Entry("slides.export.png", "picture"), Entry("slides.export.png.all", "print.handouts")) { Heading = "slides.heading.export" }));

    private static RibbonItem TableBorders()
    {
        const string id = "slides.table.borders";
        var line = (EntriesPart)Build.Outline(id).Popup!.Parts[1];
        return Split(id, "borders", Popup(
            Rows(Picks("border", id + ".set", false, "none", "all", "outside", "inside")),
            Rows([Line, .. Picks("border", id + ".set", false, "top", "bottom", "left", "right")]),
            Rows([Line, .. Picks("border", id + ".set", false, "insideh", "insidev", "diagdown", "diagup")]),
            Rows([Line, LineColor(id + ".color"), .. line.Entries])));
    }

    // ── small helpers ──

    private static RibbonEntry FromFile(string command) => new("picture.file") { Command = command, Icon = "file" };

    private static RibbonEntry[] Levels(string kind) => [.. new[] { -40.0, -20, 0, 20, 40 }.Select(v => Number(kind, "slides.picture." + kind, v))];

    /// <summary>A numeric choice: text key and drawing "kind.40".</summary>
    private static RibbonEntry Number(string kind, string command, double value)
    {
        var name = kind + "." + value.ToString(System.Globalization.CultureInfo.InvariantCulture);
        return new RibbonEntry(name) { Command = command, Value = value, Art = name };
    }
}
