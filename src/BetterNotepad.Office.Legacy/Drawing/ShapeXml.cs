namespace BetterNotepad.Office.Legacy.Drawing;

/// <summary>The kinds of shapes of the old drawing format and their names in the new one.</summary>
internal static class ShapeXml
{
    private static readonly string[] Names =
    [
        "rect", "rect", "roundRect", "ellipse", "diamond", "triangle", "rtTriangle", "parallelogram", "trapezoid", "hexagon", "octagon", "plus", "star5", "rightArrow", "rightArrow", "homePlate",
        "cube", "wedgeRoundRectCallout", "star16", "arc", "line", "plaque", "can", "donut", "rect", "octagon", "hexagon", "can", "rect", "rect", "rect", "rect", "straightConnector1", "bentConnector2",
        "bentConnector3", "bentConnector4", "bentConnector5", "curvedConnector2", "curvedConnector3", "curvedConnector4", "curvedConnector5", "callout1", "callout2", "callout3", "accentCallout1",
        "accentCallout2", "accentCallout3", "borderCallout1", "borderCallout2", "borderCallout3", "accentBorderCallout1", "accentBorderCallout2", "accentBorderCallout3", "ribbon", "ribbon2", "chevron",
        "pentagon", "noSmoking", "star8", "star16", "star32", "wedgeRectCallout", "wedgeRoundRectCallout", "wedgeEllipseCallout", "wave", "foldedCorner", "leftArrow", "downArrow", "upArrow",
        "leftRightArrow", "upDownArrow", "irregularSeal1", "irregularSeal2", "lightningBolt", "heart", "rect", "quadArrow", "leftArrowCallout", "rightArrowCallout", "upArrowCallout", "downArrowCallout",
        "leftRightArrowCallout", "upDownArrowCallout", "quadArrowCallout", "bevel", "leftBracket", "rightBracket", "leftBrace", "rightBrace", "leftUpArrow", "bentUpArrow", "bentArrow", "star24",
        "stripedRightArrow", "notchedRightArrow", "blockArc", "smileyFace", "verticalScroll", "horizontalScroll", "circularArrow", "rect", "uturnArrow", "curvedRightArrow", "curvedLeftArrow",
        "curvedUpArrow", "curvedDownArrow", "cloudCallout", "ellipseRibbon", "ellipseRibbon2", "flowChartProcess", "flowChartDecision", "flowChartInputOutput", "flowChartPredefinedProcess",
        "flowChartInternalStorage", "flowChartDocument", "flowChartMultidocument", "flowChartTerminator", "flowChartPreparation", "flowChartManualInput", "flowChartManualOperation", "flowChartConnector",
        "flowChartPunchedCard", "flowChartPunchedTape", "flowChartSummingJunction", "flowChartOr", "flowChartCollate", "flowChartSort", "flowChartExtract", "flowChartMerge", "flowChartOfflineStorage",
        "flowChartOnlineStorage", "flowChartMagneticTape", "flowChartMagneticDisk", "flowChartMagneticDrum", "flowChartDisplay", "flowChartDelay",
    ];

    public static string Preset(int type) => type >= 0 && type < Names.Length ? Names[type] : type switch
    {
        176 => "flowChartAlternateProcess", 177 => "flowChartOffpageConnector", 183 => "sun", 184 => "moon", 185 => "bracketPair", 186 => "bracePair", 187 => "star4", 188 => "doubleWave", _ => "rect",
    };

    public static bool IsLine(int type) => type is 20 or (>= 32 and <= 40);

    /// <summary>Handles of shapes with one simple handle, whose value only changes its scale (from 21600 to 100000).</summary>
    public static string Adjust(string preset, EscherOptions options) =>
        options.Has(0x147) && preset is "roundRect" or "plaque" or "octagon" or "plus" or "bevel" or "foldedCorner" or "donut" or "sun" or "moon" or "bracketPair" or "bracePair"
            ? $"<a:avLst><a:gd name=\"adj\" fmla=\"val {(long)options.Get(0x147) * 100000 / 21600}\"/></a:avLst>" : "<a:avLst/>";

    public static string Dash(int kind) => kind switch
    {
        1 => "sysDash", 2 => "sysDot", 3 => "sysDashDot", 4 => "sysDashDotDot", 5 => "sysDot", 6 => "dash", 7 => "lgDash", 8 => "dashDot", 9 => "lgDashDot", 10 => "lgDashDotDot", _ => "solid",
    };

    /// <summary>The end of a line: arrow head, diamond, oval.</summary>
    public static string End(string element, int kind) => kind switch
    {
        1 => $"<a:{element} type=\"triangle\"/>", 2 => $"<a:{element} type=\"stealth\"/>", 3 => $"<a:{element} type=\"diamond\"/>", 4 => $"<a:{element} type=\"oval\"/>", 5 => $"<a:{element} type=\"arrow\"/>", _ => "",
    };
}
