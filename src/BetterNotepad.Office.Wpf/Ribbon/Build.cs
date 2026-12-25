namespace BetterNotepad.Office.Wpf.Ribbon;

/// <summary>Short forms the ribbon definitions are written with, and what more than one of them has.</summary>
internal static class Build
{
    public static RibbonItem Button(string id, string icon, string? keys = null) => new(id, RibbonKind.Button, icon) { Keys = keys };

    public static RibbonItem Toggle(string id, string icon, string? keys = null) => new(id, RibbonKind.Toggle, icon) { Keys = keys };

    public static RibbonItem Split(string id, string icon, RibbonPopup popup, string? keys = null) => new(id, RibbonKind.Split, icon) { Keys = keys, Popup = popup };

    public static RibbonItem Menu(string id, string icon, RibbonPopup popup) => new(id, RibbonKind.Menu, icon) { Popup = popup };

    public static RibbonItem Menu(string id, string icon, params RibbonEntry[] entries) => Menu(id, icon, new RibbonPopup(new EntriesPart(entries)));

    /// <summary>A color button; <paramref name="empty"/> = "color.auto" or "color.none".</summary>
    public static RibbonItem Color(string id, string icon, string empty) => new(id, RibbonKind.Color, icon) { Popup = new RibbonPopup(new ColorsPart(id, empty)) };

    public static RibbonItem Check(string id) => new(id, RibbonKind.Check, "");

    public static RibbonItem Spin(string id, string icon, RibbonUnit unit, double min, double max, double step, double width = 78) => new(id, RibbonKind.Spin, icon) { Unit = unit, Range = (min, max, step), Width = width };

    public static RibbonItem Font(string id) => new(id, RibbonKind.Combo, "font") { Width = 142, Editable = true, Popup = new RibbonPopup(new FontsPart(id)) };

    public static RibbonItem Size(string id) => new(id, RibbonKind.Combo, "font") { Width = 54, Editable = true, Popup = new RibbonPopup(new SizesPart(id)) };

    public static RibbonItem List(string id, string icon, double width, RibbonPopup popup) => new(id, RibbonKind.Combo, icon) { Width = width, Popup = popup };

    public static RibbonItem Gallery(string id, string icon, double cell, int min, int max, RibbonPopup popup) => new(id, RibbonKind.Gallery, icon) { Width = cell, Cells = (min, max), Popup = popup };

    public static BigBlock Big(RibbonItem item) => new(item);

    public static BigBlock Hero(RibbonItem item) => new(item with { Hero = true });

    public static StackBlock Stack(params RibbonItem[] items) => new(items);

    public static RibbonPopup Popup(params RibbonPart[] parts) => new(parts);

    public static EntriesPart Rows(params RibbonEntry[] entries) => new(entries);

    public static RibbonEntry Entry(string id, string? icon = null, string? keys = null) => new(id) { Icon = icon, Keys = keys };

    public static RibbonEntry Line => RibbonEntry.Line;

    /// <summary>A row that opens another popup beside it.</summary>
    public static RibbonEntry Sub(string id, string? icon, params RibbonPart[] parts) => new(id) { Icon = icon, Popup = new RibbonPopup(parts) };

    /// <summary>A value of a common command. Texts are shared by both programs, so the entry's id is a text key, not a command.</summary>
    public static RibbonEntry Pick(string text, string command, object value, string? icon = null, string? art = null) => new(text) { Command = command, Value = value, Icon = icon, Art = art };

    /// <summary>One entry per value: text key "<paramref name="prefix"/>.value", icon or drawing of the same name.</summary>
    public static RibbonEntry[] Picks(string prefix, string command, bool art, params string[] values) =>
        [.. values.Select(v => new RibbonEntry(prefix + "." + v) { Command = command, Value = v, Icon = art ? null : prefix + "." + v, Art = art ? prefix + "." + v : null })];

    /// <summary>Shapes, grouped as people look for them.</summary>
    public static RibbonPopup Shapes(string command)
    {
        return Popup(
            Part("shape.group.lines", "line", "straightConnector1", "bentConnector3", "curvedConnector3"),
            Part("shape.group.basic", "rect", "roundRect", "ellipse", "triangle", "rtTriangle", "parallelogram", "trapezoid", "diamond", "pentagon", "hexagon", "octagon", "plus", "donut", "can", "heart", "cloud", "bracketPair", "bracePair"),
            Part("shape.group.arrows", "rightArrow", "leftArrow", "upArrow", "downArrow", "leftRightArrow", "chevron", "homePlate"),
            Part("shape.group.other", "star4", "star5", "flowChartDecision", "flowChartTerminator", "flowChartDocument", "wedgeRectCallout", "wedgeRoundRectCallout", "wedgeEllipseCallout"));

        RibbonPart Part(string heading, params string[] names) => new CellsPart(9, 32, 32, Picks("shape", command, false, names)) { Heading = heading };
    }

    /// <summary>Chart types with their names.</summary>
    public static RibbonPopup Charts(string command) => Popup(new CellsPart(4, 84, 70, Picks("chart", command, false, "column", "bar", "line", "area", "pie", "doughnut", "scatter", "radar")) { Labels = true });

    /// <summary>Order of overlapping objects, alignment and rotation: the same in both programs.</summary>
    public static StackBlock Arrange(string prefix) => Stack(
        Split(prefix + ".front", "front", Popup(Rows(Entry(prefix + ".front", "front"), Entry(prefix + ".front.all", "front")))),
        Split(prefix + ".back", "back", Popup(Rows(Entry(prefix + ".back", "back"), Entry(prefix + ".back.all", "back")))),
        Menu(prefix + ".rotate", "rotate", Entry(prefix + ".rotate.right", "rotate"), Entry(prefix + ".rotate.left", "rotate.left"), Line, Entry(prefix + ".flip.v", "flip.v"), Entry(prefix + ".flip.h", "flip.h")));

    public static RibbonItem Align(string id) => Menu(id, "align.objects", Popup(Rows(
        Pick("align.left", id, "left", "align.objects"), Pick("align.center", id, "center", "align.objects.center"), Pick("align.right", id, "right", "align.objects.right"), Line,
        Pick("align.top", id, "top", "align.objects.top"), Pick("align.middle", id, "middle", "align.objects.middle"), Pick("align.bottom", id, "bottom", "align.objects.bottom"))));

    /// <summary>Outline of a picture, shape or chart: color, then width and dashes.</summary>
    public static RibbonItem Outline(string id) => new(id, RibbonKind.Color, "pen.color")
    {
        Popup = Popup(new ColorsPart(id, "color.noline"), Rows(
            Sub("outline.width", null, new EntriesPart([.. new[] { 0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6 }.Select(w => new RibbonEntry("outline.width." + w.ToString(System.Globalization.CultureInfo.InvariantCulture)) { Command = id + ".width", Value = w, Art = "line.width" })])),
            Sub("outline.dash", null, new EntriesPart(Picks("dash", id + ".dash", true, "solid", "sysDot", "sysDash", "dash", "dashDot", "lgDash"))))),
    };

    public static StackBlock ObjectSize(string prefix) => Stack(
        Spin(prefix + ".height", "height", RibbonUnit.Centimeters, 0.1, 55, 0.1), Spin(prefix + ".width", "width", RibbonUnit.Centimeters, 0.1, 55, 0.1), Check(prefix + ".lock"));

    /// <summary>Colors of the lines of a table style menu or border menu.</summary>
    public static RibbonEntry LineColor(string command) => Sub("border.color", "pen.color", new ColorsPart(command, "color.auto"));

    public static RibbonItem CaseMenu(string id) => Menu(id, "case", Popup(Rows(
        Pick("case.sentence", id + ".set", "sentence"), Pick("case.lower", id + ".set", "lower"), Pick("case.upper", id + ".set", "upper"), Pick("case.title", id + ".set", "title"), Pick("case.toggle", id + ".set", "toggle"))));

    /// <summary>The fifteen colors the highlighter of Word and PowerPoint offers (w:highlight names).</summary>
    public static RibbonItem Highlight(string id) => new(id, RibbonKind.Color, "highlight")
    {
        Popup = Popup(new CellsPart(5, 34, 34, Picks("highlight", id, true,
            "yellow", "green", "cyan", "magenta", "blue", "red", "darkBlue", "darkCyan", "darkGreen", "darkMagenta", "darkRed", "darkYellow", "darkGray", "lightGray", "black")), Rows(Line, Pick("color.none", id, "none", "eraser"))),
    };

    /// <summary>The tab of an equation, the same in Word and in presentations; <paramref name="app"/> = "word", "slides".</summary>
    public static RibbonGroup[] Equation(string app) =>
    [
        new RibbonGroup(app + ".group.equation.structures", "eq.fraction",
            Big(Pieces(app, "fraction", "math.frac")), Big(Pieces(app, "script", "math.script")), Big(Pieces(app, "radical", "math.rad")), Big(Pieces(app, "integral", "math.int")), Big(Pieces(app, "operator", "math.nary")), Big(Pieces(app, "bracket", "math.bracket")),
            Big(Pieces(app, "function", "math.func")), Big(Pieces(app, "accent", "math.accent")), Big(Pieces(app, "limit", "math.limit")), Big(Pieces(app, "relation", "math.oper")), Big(Pieces(app, "matrix", "math.matrix"))) { Rank = 2 },
        new RibbonGroup(app + ".group.equation.symbols", "eq.symbols", Big(Menu(app + ".equation.symbols", "eq.symbols", Popup(new MathSymbolsPart(app + ".equation.symbol"))))) { Rank = 3 },
        new RibbonGroup(app + ".group.equation.place", "eq.display", Stack(Toggle(app + ".equation.display", "eq.display"), Toggle(app + ".equation.inline", "eq.inline")), Big(Button(app + ".equation.done", "done"))) { Rank = 1 },
    ];

    /// <summary>A drop-down of the equation tab: a category of the gallery the equation editor brings.</summary>
    private static RibbonItem Pieces(string app, string kind, string category) => Menu(app + ".equation." + kind, "eq." + kind, Popup(new EquationsPart(app + ".equation.piece", category)));

    public static RibbonItem[][] Clusters(params RibbonItem[][] clusters) => clusters;
}
