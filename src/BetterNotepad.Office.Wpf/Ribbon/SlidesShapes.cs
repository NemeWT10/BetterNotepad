using static BetterNotepad.Office.Wpf.Ribbon.Build;

namespace BetterNotepad.Office.Wpf.Ribbon;

/// <summary>What stands behind a name in the shape gallery of a presentation.</summary>
/// <param name="Preset">Name of the shape in DrawingML (a:prstGeom).</param>
/// <param name="Connector">A line that can hold on to shapes (p:cxnSp).</param>
/// <param name="Head">An arrow head where the line starts.</param>
/// <param name="Tail">An arrow head where it ends.</param>
public readonly record struct SlideShapeKind(string Preset, bool Connector = false, bool Head = false, bool Tail = false)
{
    /// <summary>A box for text: no fill, no line, grows with its text.</summary>
    public bool IsTextBox { get; init; }

    /// <summary>Where a click on an action button leads in the show: "next", "previous", "first", "last", "viewed" (the slide shown before); null = the user picks a link.</summary>
    public string? Jump { get; init; }
}

/// <summary>The shapes a presentation offers, by PowerPoint's categories and in its order; after them the shapes only files can have in PowerPoint.</summary>
public static class SlidesShapes
{
    private const string
        Lines = "line lineArrow lineArrows elbow elbowArrow elbowArrows curve curveArrow curveArrows",
        Rectangles = "rect roundRect snip1Rect snip2SameRect snip2DiagRect snipRoundRect round1Rect round2SameRect round2DiagRect",
        Basic = "ellipse triangle rtTriangle parallelogram trapezoid diamond pentagon hexagon heptagon octagon decagon dodecagon pie chord teardrop frame halfFrame corner diagStripe plus plaque can cube bevel donut noSmoking blockArc foldedCorner smileyFace heart lightningBolt sun moon cloud arc bracketPair bracePair leftBracket rightBracket leftBrace rightBrace",
        Arrows = "rightArrow leftArrow upArrow downArrow leftRightArrow upDownArrow quadArrow leftRightUpArrow bentArrow uturnArrow leftUpArrow bentUpArrow curvedRightArrow curvedLeftArrow curvedUpArrow curvedDownArrow stripedRightArrow notchedRightArrow homePlate chevron rightArrowCallout downArrowCallout leftArrowCallout upArrowCallout leftRightArrowCallout quadArrowCallout circularArrow",
        Equation = "mathPlus mathMinus mathMultiply mathDivide mathEqual mathNotEqual",
        Flowchart = "flowChartProcess flowChartAlternateProcess flowChartDecision flowChartInputOutput flowChartPredefinedProcess flowChartInternalStorage flowChartDocument flowChartMultidocument flowChartTerminator flowChartPreparation flowChartManualInput flowChartManualOperation flowChartConnector flowChartOffpageConnector flowChartPunchedCard flowChartPunchedTape flowChartSummingJunction flowChartOr flowChartCollate flowChartSort flowChartExtract flowChartMerge flowChartOnlineStorage flowChartDelay flowChartMagneticTape flowChartMagneticDisk flowChartMagneticDrum flowChartDisplay",
        Stars = "irregularSeal1 irregularSeal2 star4 star5 star6 star7 star8 star10 star12 star16 star24 star32 ribbon2 ribbon ellipseRibbon2 ellipseRibbon verticalScroll horizontalScroll wave doubleWave",
        Callouts = "wedgeRectCallout wedgeRoundRectCallout wedgeEllipseCallout cloudCallout borderCallout1 borderCallout2 borderCallout3 accentCallout1 accentCallout2 accentCallout3 callout1 callout2 callout3 accentBorderCallout1 accentBorderCallout2 accentBorderCallout3",
        More = "gear6 gear9 funnel pieWedge swooshArrow leftCircularArrow leftRightCircularArrow upDownArrowCallout leftRightRibbon nonIsoscelesTrapezoid flowChartOfflineStorage cornerTabs squareTabs plaqueTabs chartPlus chartStar chartX",
        Actions = "actionButtonBackPrevious actionButtonForwardNext actionButtonBeginning actionButtonEnd actionButtonHome actionButtonInformation actionButtonReturn actionButtonMovie actionButtonDocument actionButtonSound actionButtonHelp actionButtonBlank";

    /// <summary>Everything that can be drawn onto a slide.</summary>
    internal static RibbonPopup Insert(string command) => new(
        Part(command, "shape.group.lines", Lines), Part(command, "shape.group.rectangles", Rectangles), Part(command, "shape.group.basic", "textBox " + Basic), Part(command, "shape.group.blockarrows", Arrows), Part(command, "shape.group.equation", Equation),
        Part(command, "shape.group.flowchart", Flowchart), Part(command, "shape.group.stars", Stars), Part(command, "shape.group.callouts", Callouts), Part(command, "shape.group.more", More), Part(command, "shape.group.actions", Actions)) { MaxHeight = 520 };

    /// <summary>What a shape can become, and what a picture can be cut to: no lines, no text box, no buttons.</summary>
    internal static RibbonPopup Change(string command) => new(
        Part(command, "shape.group.rectangles", Rectangles), Part(command, "shape.group.basic", Basic), Part(command, "shape.group.blockarrows", Arrows), Part(command, "shape.group.equation", Equation),
        Part(command, "shape.group.flowchart", Flowchart), Part(command, "shape.group.stars", Stars), Part(command, "shape.group.callouts", Callouts), Part(command, "shape.group.more", More)) { MaxHeight = 460 };

    /// <summary>The shape a name of the gallery stands for: the value of "slides.shape.insert".</summary>
    public static SlideShapeKind Of(string name) => name switch
    {
        "textBox" => new("rect") { IsTextBox = true },
        "line" => new("line", true), "lineArrow" => new("straightConnector1", true, Tail: true), "lineArrows" => new("straightConnector1", true, true, true),
        "elbow" => new("bentConnector3", true), "elbowArrow" => new("bentConnector3", true, Tail: true), "elbowArrows" => new("bentConnector3", true, true, true),
        "curve" => new("curvedConnector3", true), "curveArrow" => new("curvedConnector3", true, Tail: true), "curveArrows" => new("curvedConnector3", true, true, true),
        "actionButtonForwardNext" => new(name) { Jump = "next" }, "actionButtonBackPrevious" => new(name) { Jump = "previous" }, "actionButtonBeginning" or "actionButtonHome" => new(name) { Jump = "first" },
        "actionButtonEnd" => new(name) { Jump = "last" }, "actionButtonReturn" => new(name) { Jump = "viewed" },
        _ => new(name),
    };

    private static CellsPart Part(string command, string heading, string names) => new(12, 30, 30, Picks("shape", command, false, names.Split(' ')).Select(static e => e with { Icon = null, Art = "preset." + e.Value }).ToArray()) { Heading = heading };
}
