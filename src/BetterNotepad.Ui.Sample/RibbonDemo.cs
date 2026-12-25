using System.Globalization;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;

namespace BetterNotepad.Ui.Sample;

/// <summary>A made-up document behind the ribbon: believable states and lists for the pictures, and a record of what was run.</summary>
internal sealed class RibbonDemo : IRibbonCommands
{
    private static readonly HashSet<string> Off =
    [
        "word.redo", "word.crossref", "word.comment.delete", "word.comment.prev", "word.comment.next", "word.toc.update", "sheet.redo", "sheet.filter.clear", "sheet.filter.again", "sheet.detail.hide", "sheet.comment.delete", "sheet.table.last",
        "slides.redo", "slides.comment.delete", "slides.object.group.split", "slides.object.group.again", "slides.section.rename", "slides.section.remove",
    ];
    private readonly Dictionary<string, object?> _values = new()
    {
        ["slides.font"] = "Calibri", ["slides.font.size"] = 28.0, ["slides.layout.set"] = "obj", ["slides.theme"] = "office", ["slides.variant"] = "v1", ["slides.transition"] = "push", ["slides.transition.effect"] = "bottom", ["slides.transition.duration"] = 1.0, ["slides.advance.after"] = 0.0,
        ["slides.anim"] = "in.fly", ["slides.anim.effect"] = "bottom", ["slides.anim.sequence"] = "paragraph", ["slides.anim.start"] = "click", ["slides.anim.duration"] = 0.5, ["slides.anim.delay"] = 0.0, ["slides.show.screen"] = "auto", ["slides.language.all"] = "pl", ["slides.spacing.set"] = 1.0,
        ["slides.spacing.chars.set"] = 0.0, ["slides.columns.set"] = 1.0, ["slides.direction.set"] = "horz", ["slides.autofit.set"] = "shrink", ["slides.bullets.set"] = "disc", ["slides.size.set"] = "16:9", ["slides.background.set"] = "1001.bg1", ["slides.shape.style"] = "2.accent1", ["slides.object.height"] = 170.0,
        ["slides.object.width"] = 255.0, ["slides.object.shadow"] = "none", ["slides.picture.brightness"] = 0.0, ["slides.picture.contrast"] = 0.0, ["slides.picture.recolor"] = "none", ["slides.picture.transparency"] = 0.0, ["slides.table.style"] = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}", ["slides.table.height"] = 29.2,
        ["slides.table.width"] = 113.4, ["slides.table.margins.set"] = "normal", ["slides.media.volume.set"] = "medium", ["slides.media.start"] = "sequence", ["slides.object.align.to"] = "slide", ["slides.chart.title.set"] = "above", ["slides.chart.legend.set"] = "bottom", ["slides.zoom.set"] = 75.0,
        ["word.font"] = "Calibri", ["word.font.size"] = 11.0, ["sheet.font"] = "Calibri", ["sheet.font.size"] = 11.0, ["word.style"] = "Normal", ["word.indent.left"] = 0.0, ["word.indent.right"] = 0.0, ["word.space.before"] = 0.0, ["word.space.after"] = 8.0,
        ["sheet.numfmt"] = "general", ["sheet.scale.width"] = "auto", ["sheet.scale.height"] = "1", ["sheet.scale"] = 100.0, ["word.table.style"] = "TableStyleMedium2", ["sheet.table.style"] = "TableStyleMedium2", ["sheet.table.name"] = "Tabela1",
        ["word.table.height"] = 15.6, ["word.table.width"] = 113.4, ["word.object.height"] = 170.0, ["word.object.width"] = 255.0, ["sheet.object.height"] = 170.0, ["sheet.object.width"] = 255.0, ["word.hf.top"] = 35.4, ["word.hf.bottom"] = 35.4,
        ["word.margins.set"] = "normal", ["word.orientation.set"] = "portrait", ["word.paper.set"] = "a4", ["word.columns.set"] = "one", ["word.hyphenation.set"] = "auto", ["word.spacing.set"] = 1.15, ["word.bullets.set"] = "disc", ["word.zoom.set"] = 100.0, ["sheet.zoom.set"] = 100.0, ["word.underline.style"] = "single",
        ["sheet.calc.mode.set"] = "auto", ["word.language.set"] = "pl", ["word.multilevel.set"] = "decimal", ["word.object.wrap.set"] = "square", ["word.object.position.set"] = "top.right", ["sheet.style"] = "Normal", ["sheet.borders.set"] = "bottom",
    };
    private readonly HashSet<string> _on =
    [
        "slides.bold", "slides.align.left", "slides.valign.middle", "slides.advance.click", "slides.anim.pane", "slides.anim.preview.auto", "slides.show.timings", "slides.show.presenter", "slides.spelling", "slides.comment.show", "slides.view.normal", "slides.view.guides", "slides.view.snap",
        "slides.view.smalltext", "slides.view.notes", "slides.master.title", "slides.master.footers", "slides.table.header", "slides.table.banded", "slides.object.lock", "slides.chart.grid", "slides.chart.axes", "slides.media.loop", "slides.number.show", "slides.number.skiptitle",
        "word.bold", "word.align.left", "word.view.ruler", "word.view.light", "sheet.view.light", "word.table.header", "word.table.banded", "word.table.first", "sheet.table.header", "sheet.table.banded", "sheet.table.filter", "word.picture.right", "word.object.lock", "sheet.object.lock",
        "sheet.valign.bottom", "sheet.wrap", "sheet.grid.show", "sheet.headings.show", "sheet.formulabar.show", "sheet.filter", "word.equation.display", "word.hf.body", "word.hf.first", "word.table.align.middle.left", "sheet.chart.grid", "sheet.chart.axes", "word.chart.legend", "word.spelling", "word.bullets",
    ];

    public RibbonDemo(RibbonLabels labels) => Labels = labels;

    public RibbonLabels Labels { get; set; }

    public List<(string Id, object? Value)> Ran { get; } = [];

    public Func<string, bool>? Disabled { get; set; }

    public RibbonState State(string id) => Off.Contains(id) || Disabled?.Invoke(id) == true ? RibbonState.Disabled : new RibbonState(true, _on.Contains(id), _values.GetValueOrDefault(id), id == "slides.show.screen" ? L("Automatycznie", "Automatic") : id == "slides.advance.after" ? "—" : null);

    public void Set(string id, object? value) => _values[id] = value;

    public void Execute(string id, object? value)
    {
        Ran.Add((id, value));
        if (value is bool b) { if (b) _on.Add(id); else _on.Remove(id); }
        else if (value is not null) _values[id] = value;
        else if (!_on.Remove(id)) _on.Add(id);
    }

    public void Preview(string id, object? value)
    {
    }

    private string L(string pl, string en) => Labels.Culture.TwoLetterISOLanguageName == "pl" ? pl : en;

    public IReadOnlyList<RibbonChoice> Choices(string id)
    {
        var blue = new Rgba(0xFF2E74B5);
        var navy = new Rgba(0xFF1F3763);
        if (id.StartsWith("slides.", StringComparison.Ordinal))
        {
            _slides ??= new SlidesGalleries(Labels);
            return _slides.Of(id, id == "slides.transition.effect" ? _values["slides.transition"] as string : id == "slides.anim.effect" ? _values["slides.anim"] as string : null) ?? SlidesOwn(id);
        }
        return id switch
        {
            "word.style" =>
            [
                new("Normal", L("Normalny", "Normal"), new TextLook("Calibri")), new("NoSpacing", L("Bez odstępów", "No spacing"), new TextLook("Calibri")), new("Heading1", L("Nagłówek 1", "Heading 1"), new TextLook("Calibri Light", 16, Color: blue)),
                new("Heading2", L("Nagłówek 2", "Heading 2"), new TextLook("Calibri Light", 13, Color: blue)), new("Heading3", L("Nagłówek 3", "Heading 3"), new TextLook("Calibri Light", 12, Color: navy)), new("Title", L("Tytuł", "Title"), new TextLook("Calibri Light", 28)),
                new("Subtitle", L("Podtytuł", "Subtitle"), new TextLook("Calibri", Color: new Rgba(0xFF5A5A5A))), new("SubtleEmphasis", L("Wyróżnienie", "Emphasis"), new TextLook("Calibri", Italic: true)), new("Strong", L("Pogrubienie", "Strong"), new TextLook("Calibri", Bold: true)),
                new("Quote", L("Cytat", "Quote"), new TextLook("Calibri", Italic: true, Color: new Rgba(0xFF404040))), new("IntenseQuote", L("Cytat intensywny", "Intense quote"), new TextLook("Calibri", Italic: true, Color: blue)),
                new("Reference", L("Odwołanie", "Reference"), new TextLook("Calibri", Color: new Rgba(0xFF5A5A5A)) { Caps = true }), new("ListParagraph", L("Akapit z listą", "List paragraph"), new TextLook("Calibri")), new("Code", L("Kod źródłowy", "Source code"), new TextLook("Consolas", 9)),
            ],
            "word.table.style" or "sheet.table.style" or "sheet.table.format.set" => SheetLooks.TableStyles(Theme.Default, Labels),
            "sheet.style" => SheetLooks.CellStyles(Theme.Default, Labels),
            "word.date.insert" => [.. new[] { "d", "D", "dd.MM.yyyy", "yyyy-MM-dd", "MMMM yyyy", "g", "t" }.Select(f => new RibbonChoice(f, new DateTime(2026, 3, 14, 9, 5, 0).ToString(f, Labels.Culture)))],
            "word.language.set" => [new("pl", "Polski"), new("en", "English"), new("de", "Deutsch")],
            "word.field.insert" => [new("TITLE", L("Tytuł dokumentu", "Document title")), new("AUTHOR", L("Autor", "Author")), new("NUMPAGES", L("Liczba stron", "Number of pages")), new("FILENAME", L("Nazwa pliku", "File name"))],
            "sheet.name.insert" => [new("Stawka_VAT", "Stawka_VAT"), new("Kurs_EUR", "Kurs_EUR")],
            _ when id.StartsWith("sheet.fn.", StringComparison.Ordinal) =>
            [
                new("IF", L("JEŻELI", "IF")) { Detail = L("Jedna wartość, gdy warunek jest prawdziwy, druga, gdy nie", "One value when a condition is true, another when it is not") }, new("AND", L("ORAZ", "AND")) { Detail = L("PRAWDA, gdy wszystkie warunki są prawdziwe", "TRUE when all conditions are true") },
                new("OR", L("LUB", "OR")) { Detail = L("PRAWDA, gdy choć jeden warunek jest prawdziwy", "TRUE when at least one condition is true") }, new("NOT", L("NIE", "NOT")) { Detail = L("Odwraca wartość logiczną", "Reverses a logical value") },
                new("IFERROR", L("JEŻELI.BŁĄD", "IFERROR")) { Detail = L("Wartość zastępcza, gdy formuła daje błąd", "A substitute when a formula gives an error") }, new("IFS", L("WARUNKI", "IFS")) { Detail = L("Pierwsza wartość, której warunek jest prawdziwy", "The first value whose condition is true") },
            ],
            _ => [],
        };
    }

    private SlidesGalleries? _slides;

    /// <summary>Layouts, themes and lists a real presentation would bring.</summary>
    private IReadOnlyList<RibbonChoice> SlidesOwn(string id)
    {
        static System.Windows.Rect R(double x, double y, double w, double h) => new(x, y, w, h);
        LayoutBox title = new(LayoutBoxKind.Title, R(0.07, 0.06, 0.86, 0.19)), footer = new(LayoutBoxKind.Footer, R(0.07, 0.92, 0.2, 0.05)), number = new(LayoutBoxKind.Footer, R(0.8, 0.92, 0.13, 0.05));
        RibbonChoice Layout(string value, string label, params LayoutBox[] boxes) => new(value, label, new LayoutLook(16.0 / 9, [.. boxes, footer, number]));
        RibbonChoice Look(string value, string label, uint ground, uint ink, string font, params uint[] accents) => new(value, label, new SlideThemeLook(new SolidFill(new Rgba(ground | 0xFF000000)), new Rgba(ink | 0xFF000000), font, [.. accents.Select(static a => new Rgba(a | 0xFF000000))]));
        return id switch
        {
            "slides.new.layout" or "slides.layout.set" =>
            [
                Layout("title", L("Slajd tytułowy", "Title slide"), new(LayoutBoxKind.Title, R(0.12, 0.16, 0.76, 0.34)), new(LayoutBoxKind.Text, R(0.12, 0.53, 0.76, 0.24))),
                Layout("obj", L("Tytuł i zawartość", "Title and content"), title, new(LayoutBoxKind.Content, R(0.07, 0.29, 0.86, 0.58))),
                Layout("secHead", L("Nagłówek sekcji", "Section header"), new(LayoutBoxKind.Title, R(0.07, 0.25, 0.86, 0.36)), new(LayoutBoxKind.Text, R(0.07, 0.64, 0.86, 0.2))),
                Layout("twoObj", L("Dwa elementy zawartości", "Two content"), title, new(LayoutBoxKind.Content, R(0.07, 0.29, 0.42, 0.58)), new(LayoutBoxKind.Content, R(0.51, 0.29, 0.42, 0.58))),
                Layout("twoTxTwoObj", L("Porównanie", "Comparison"), title, new(LayoutBoxKind.Text, R(0.07, 0.27, 0.42, 0.13)), new(LayoutBoxKind.Text, R(0.51, 0.27, 0.42, 0.13)), new(LayoutBoxKind.Content, R(0.07, 0.42, 0.42, 0.46)), new(LayoutBoxKind.Content, R(0.51, 0.42, 0.42, 0.46))),
                Layout("titleOnly", L("Tylko tytuł", "Title only"), title), Layout("blank", L("Pusty", "Blank")),
                Layout("objTx", L("Zawartość z podpisem", "Content with caption"), new(LayoutBoxKind.Title, R(0.07, 0.08, 0.3, 0.24)), new(LayoutBoxKind.Text, R(0.07, 0.34, 0.3, 0.5)), new(LayoutBoxKind.Content, R(0.42, 0.12, 0.51, 0.72))),
                Layout("picTx", L("Obraz z podpisem", "Picture with caption"), new(LayoutBoxKind.Title, R(0.07, 0.08, 0.3, 0.24)), new(LayoutBoxKind.Text, R(0.07, 0.34, 0.3, 0.5)), new(LayoutBoxKind.Picture, R(0.42, 0.12, 0.51, 0.72))),
            ],
            "slides.theme" =>
            [
                Look("office", L("Pakiet Office", "Office"), 0xFFFFFF, 0x000000, "Calibri Light", 0x156082, 0xE97132, 0x196B24, 0x0F9ED5, 0xA02B93, 0x4EA72E), Look("a", L("Granat", "Navy"), 0x14213D, 0xFFFFFF, "Georgia", 0xFCA311, 0xE5E5E5, 0x4A6FA5, 0x7FB069, 0xD1495B, 0x9BC1BC),
                Look("b", L("Piasek", "Sand"), 0xF4EFE6, 0x3D3427, "Cambria", 0xB5651D, 0x7A8450, 0xC9A66B, 0x5B7B7A, 0x8C4843, 0x3F4B3B), Look("c", L("Mięta", "Mint"), 0xE8F5F0, 0x12372A, "Segoe UI Semibold", 0x2A9D8F, 0x264653, 0xE9C46A, 0xF4A261, 0xE76F51, 0x8AB17D),
                Look("d", L("Grafit", "Graphite"), 0x2B2D33, 0xF2F2F2, "Bahnschrift", 0x5BC0EB, 0xFDE74C, 0x9BC53D, 0xE55934, 0xFA7921, 0xC3C7D1),
            ],
            "slides.variant" => [Look("v1", L("Wariant 1", "Variant 1"), 0xFFFFFF, 0x000000, "Calibri Light", 0x156082, 0xE97132, 0x196B24, 0x0F9ED5), Look("v2", L("Wariant 2", "Variant 2"), 0xE8E8E8, 0x0E2841, "Calibri Light", 0x156082, 0xE97132, 0x196B24, 0x0F9ED5), Look("v3", L("Wariant 3", "Variant 3"), 0x0E2841, 0xFFFFFF, "Calibri Light", 0x156082, 0xE97132, 0x196B24, 0x0F9ED5), Look("v4", L("Wariant 4", "Variant 4"), 0x000000, 0xFFFFFF, "Calibri Light", 0x156082, 0xE97132, 0x196B24, 0x0F9ED5)],
            "slides.date.insert" => Choices("word.date.insert"),
            "slides.language.all" or "slides.language.set" => Choices("word.language.set"),
            "slides.show.screen" => [new("auto", L("Automatycznie", "Automatic")) { Icon = "screen" }, new("1", L("Ekran 1 (ten)", "Screen 1 (this one)")) { Icon = "screen", Detail = "2560 × 1440" }, new("2", L("Ekran 2 — projektor", "Screen 2 — projector")) { Icon = "screen", Detail = "1920 × 1080" }],
            _ => [],
        };
    }

    public static RibbonLabels LabelsOf(string language) => new()
    {
        Culture = CultureInfo.GetCultureInfo(language == "pl" ? "pl-PL" : "en-US"),
        Text = key => RibbonTexts.All.TryGetValue(key, out var t) || Core.Localization.Loc.AllEntries.TryGetValue(key, out t) ? language == "pl" ? t.Pl : t.En : null,
    };
}
