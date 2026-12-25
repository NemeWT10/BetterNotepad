using System.Collections.Concurrent;
using System.Globalization;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>
/// The ready-made shapes of LibreOffice and those Office writes ↔ the presets of DrawingML. A name only proposes a preset: it is taken when its outline
/// is the one the file describes, else the path itself is kept.
/// </summary>
public static class OdfPresets
{
    private static readonly Dictionary<string, string> ByType = new(StringComparer.Ordinal)
    {
        ["rectangle"] = "rect", ["round-rectangle"] = "roundRect", ["ellipse"] = "ellipse", ["isosceles-triangle"] = "triangle", ["right-triangle"] = "rtTriangle", ["parallelogram"] = "parallelogram", ["trapezoid"] = "trapezoid",
        ["diamond"] = "diamond", ["pentagon"] = "pentagon", ["hexagon"] = "hexagon", ["octagon"] = "octagon", ["cross"] = "plus", ["ring"] = "donut", ["can"] = "can", ["cube"] = "cube", ["paper"] = "foldedCorner", ["forbidden"] = "noSmoking",
        ["block-arc"] = "blockArc", ["frame"] = "frame", ["quad-bevel"] = "bevel", ["smiley"] = "smileyFace", ["sun"] = "sun", ["moon"] = "moon", ["heart"] = "heart", ["lightning"] = "lightningBolt", ["cloud"] = "cloud",
        ["left-bracket"] = "leftBracket", ["right-bracket"] = "rightBracket", ["left-brace"] = "leftBrace", ["right-brace"] = "rightBrace", ["bracket-pair"] = "bracketPair", ["brace-pair"] = "bracePair",
        ["right-arrow"] = "rightArrow", ["left-arrow"] = "leftArrow", ["up-arrow"] = "upArrow", ["down-arrow"] = "downArrow", ["left-right-arrow"] = "leftRightArrow", ["up-down-arrow"] = "upDownArrow", ["quad-arrow"] = "quadArrow",
        ["notched-right-arrow"] = "notchedRightArrow", ["striped-right-arrow"] = "stripedRightArrow", ["pentagon-right"] = "homePlate", ["chevron"] = "chevron", ["right-arrow-callout"] = "rightArrowCallout",
        ["left-arrow-callout"] = "leftArrowCallout", ["up-arrow-callout"] = "upArrowCallout", ["down-arrow-callout"] = "downArrowCallout", ["left-right-arrow-callout"] = "leftRightArrowCallout", ["circular-arrow"] = "circularArrow",
        ["star4"] = "star4", ["star5"] = "star5", ["star6"] = "star6", ["star8"] = "star8", ["star10"] = "star10", ["star12"] = "star12", ["star24"] = "star24", ["bang"] = "irregularSeal1", ["vertical-scroll"] = "verticalScroll",
        ["horizontal-scroll"] = "horizontalScroll", ["doorplate"] = "plaque", ["rectangular-callout"] = "wedgeRectCallout", ["round-rectangular-callout"] = "wedgeRoundRectCallout", ["round-callout"] = "wedgeEllipseCallout",
        ["cloud-callout"] = "cloudCallout",
        ["flowchart-process"] = "flowChartProcess", ["flowchart-alternate-process"] = "flowChartAlternateProcess", ["flowchart-decision"] = "flowChartDecision", ["flowchart-data"] = "flowChartInputOutput",
        ["flowchart-predefined-process"] = "flowChartPredefinedProcess", ["flowchart-internal-storage"] = "flowChartInternalStorage", ["flowchart-document"] = "flowChartDocument", ["flowchart-multidocument"] = "flowChartMultidocument",
        ["flowchart-terminator"] = "flowChartTerminator", ["flowchart-preparation"] = "flowChartPreparation", ["flowchart-manual-input"] = "flowChartManualInput", ["flowchart-manual-operation"] = "flowChartManualOperation",
        ["flowchart-connector"] = "flowChartConnector", ["flowchart-off-page-connector"] = "flowChartOffpageConnector", ["flowchart-card"] = "flowChartPunchedCard", ["flowchart-punched-tape"] = "flowChartPunchedTape",
        ["flowchart-summing-junction"] = "flowChartSummingJunction", ["flowchart-or"] = "flowChartOr", ["flowchart-collate"] = "flowChartCollate", ["flowchart-sort"] = "flowChartSort", ["flowchart-extract"] = "flowChartExtract",
        ["flowchart-merge"] = "flowChartMerge", ["flowchart-stored-data"] = "flowChartOnlineStorage", ["flowchart-delay"] = "flowChartDelay", ["flowchart-sequential-access"] = "flowChartMagneticTape",
        ["flowchart-magnetic-disk"] = "flowChartMagneticDisk", ["flowchart-direct-access-storage"] = "flowChartMagneticDrum", ["flowchart-display"] = "flowChartDisplay",
        ["mso-spt21"] = "plaque", ["mso-spt9"] = "hexagon", ["mso-spt89"] = "leftUpArrow", ["mso-spt90"] = "bentUpArrow", ["mso-spt91"] = "bentArrow", ["mso-spt101"] = "uturnArrow", ["mso-spt182"] = "leftRightUpArrow",
        ["mso-spt102"] = "curvedRightArrow", ["mso-spt103"] = "curvedLeftArrow", ["mso-spt104"] = "curvedUpArrow", ["mso-spt105"] = "curvedDownArrow", ["mso-spt53"] = "ribbon", ["mso-spt54"] = "ribbon2", ["mso-spt107"] = "ellipseRibbon",
        ["mso-spt108"] = "ellipseRibbon2", ["mso-spt59"] = "star16", ["mso-spt60"] = "star32", ["mso-spt64"] = "wave", ["mso-spt188"] = "doubleWave", ["mso-spt71"] = "irregularSeal1", ["mso-spt72"] = "irregularSeal2",
        ["mso-spt189"] = "actionButtonBlank", ["mso-spt190"] = "actionButtonHome", ["mso-spt191"] = "actionButtonHelp", ["mso-spt192"] = "actionButtonInformation", ["mso-spt193"] = "actionButtonForwardNext", ["mso-spt194"] = "actionButtonBackPrevious",
        ["mso-spt195"] = "actionButtonEnd", ["mso-spt196"] = "actionButtonBeginning", ["mso-spt197"] = "actionButtonReturn", ["mso-spt198"] = "actionButtonDocument", ["mso-spt199"] = "actionButtonSound", ["mso-spt200"] = "actionButtonMovie",
    };

    /// <summary>Shapes looked for when a file only gives the path: Office writes its presets that way.</summary>
    private static readonly string[] Common =
    [
        "rect", "ellipse", "roundRect", "triangle", "rtTriangle", "diamond", "parallelogram", "trapezoid", "pentagon", "hexagon", "heptagon", "octagon", "decagon", "dodecagon", "plus", "donut", "can", "cube", "foldedCorner", "noSmoking", "blockArc",
        "frame", "halfFrame", "corner", "diagStripe", "bevel", "smileyFace", "sun", "moon", "heart", "lightningBolt", "cloud", "teardrop", "pie", "chord", "arc", "plaque", "round1Rect", "round2SameRect", "round2DiagRect", "snip1Rect", "snip2SameRect",
        "snip2DiagRect", "snipRoundRect", "leftBracket", "rightBracket", "leftBrace", "rightBrace", "bracketPair", "bracePair", "rightArrow", "leftArrow", "upArrow", "downArrow", "leftRightArrow", "upDownArrow", "quadArrow", "leftRightUpArrow",
        "bentArrow", "uturnArrow", "leftUpArrow", "bentUpArrow", "curvedRightArrow", "curvedLeftArrow", "curvedUpArrow", "curvedDownArrow", "notchedRightArrow", "stripedRightArrow", "homePlate", "chevron", "rightArrowCallout", "leftArrowCallout",
        "upArrowCallout", "downArrowCallout", "leftRightArrowCallout", "quadArrowCallout", "circularArrow", "mathPlus", "mathMinus", "mathMultiply", "mathDivide", "mathEqual", "mathNotEqual", "star4", "star5", "star6", "star7", "star8", "star10",
        "star12", "star16", "star24", "star32", "irregularSeal1", "irregularSeal2", "ribbon", "ribbon2", "ellipseRibbon", "ellipseRibbon2", "verticalScroll", "horizontalScroll", "wave", "doubleWave", "wedgeRectCallout", "wedgeRoundRectCallout",
        "wedgeEllipseCallout", "cloudCallout", "borderCallout1", "borderCallout2", "borderCallout3", "flowChartAlternateProcess", "flowChartInputOutput", "flowChartPredefinedProcess", "flowChartInternalStorage", "flowChartDocument",
        "flowChartMultidocument", "flowChartTerminator", "flowChartPreparation", "flowChartManualInput", "flowChartManualOperation", "flowChartOffpageConnector", "flowChartPunchedCard", "flowChartPunchedTape", "flowChartSummingJunction",
        "flowChartOr", "flowChartCollate", "flowChartSort", "flowChartExtract", "flowChartMerge", "flowChartOnlineStorage", "flowChartDelay", "flowChartMagneticTape", "flowChartMagneticDisk", "flowChartMagneticDrum", "flowChartDisplay",
        "actionButtonHome", "actionButtonHelp", "actionButtonInformation", "actionButtonForwardNext", "actionButtonBackPrevious", "actionButtonEnd", "actionButtonBeginning", "actionButtonReturn", "actionButtonDocument", "actionButtonSound",
        "actionButtonMovie", "gear6", "gear9", "funnel", "pieWedge", "swooshArrow", "leftRightRibbon", "leftCircularArrow", "leftRightCircularArrow", "nonIsoscelesTrapezoid",
    ];

    private static readonly ConcurrentDictionary<(string, int, int), string?> Found = new();

    /// <summary>a:prstGeom or a:custGeom for a draw:enhanced-geometry.</summary>
    /// <param name="text">The shape has text: a preset that puts it elsewhere is not taken.</param>
    public static string Read(XElem geometry, double width, double height, bool fills, bool strokes, bool text = false)
    {
        var type = geometry["draw:type"] ?? "";
        var modifiers = OdfGeometry.ModifiersOf(geometry);
        // LibreOffice names what came from Office files, with the numbers of Office
        if (type.StartsWith("ooxml-", StringComparison.Ordinal) && type[6..] is var office && PresetShapes.Get(office) is { } known) return Preset(office, known, modifiers);
        var key = (text ? "t" : "") + string.Join('|', geometry["draw:enhanced-path"], geometry["draw:modifiers"], type, geometry["svg:viewBox"], string.Join(';', geometry.ChildrenNamed("draw:equation").Select(e => e["draw:formula"])));
        // the same shape in the same size stands on many slides
        if (Found.TryGetValue((key, (int)width, (int)height), out var there) && there is not null) return there;
        var outline = OdfGeometry.Compute(geometry, width, height, fills, strokes);
        if (outline.Paths.Count == 0) return ByType.TryGetValue(type, out var only) ? Preset(only, PresetShapes.Get(only)!, []) : "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>";
        var made = Match(type, modifiers, outline, width, height, text) ?? OdfPaths.Custom(outline.Paths, width, height, outline.Text, outline.Glue);
        if (Found.Count < 5000) Found[(key, (int)width, (int)height)] = made;
        return made;
    }

    private static string? Match(string type, List<double> modifiers, OdfOutline outline, double width, double height, bool text)
    {
        var tolerance = Math.Max(0.3, Math.Min(width, height) * 0.012);
        if (ByType.TryGetValue(type, out var named) && Try(named, true) is { } sure) return sure;
        if (type.Length > 0 && type != "non-primitive") return null;
        var steps = outline.Paths.Sum(p => p.Steps.Count);
        if (steps > 200) return null;
        foreach (var name in Common)
            if (name != named && Try(name, false) is { } found) return found;
        return null;

        bool Near(BoxD a, BoxD b) => Math.Abs(a.Left - b.Left) + Math.Abs(a.Top - b.Top) + Math.Abs(a.Right - b.Right) + Math.Abs(a.Bottom - b.Bottom) < 4 * tolerance + 2;

        string? Try(string name, bool any)
        {
            if (PresetShapes.Get(name) is not { } g) return null;
            foreach (var values in Candidates(name, g, modifiers, width, height, any))
            {
                var preset = g.Compute(width, height, values);
                if (text && !any && !Near(preset.Text, outline.Text)) continue;
                if (OdfPaths.Same(outline.Paths, preset.Paths, tolerance)) return Xml(name, g, values);
            }
            return null;
        }
    }

    /// <summary>Numbers of the file, counted in ways different programs do, as adjust values of the preset.</summary>
    private static IEnumerable<Dictionary<string, double>> Candidates(string name, ShapeGeometry g, List<double> m, double w, double h, bool any)
    {
        var names = g.AdjustNames.ToList();
        yield return [];
        if (names.Count == 0 || m.Count == 0) yield break;
        Dictionary<string, double> Make(params double[] v) => names.Zip(v).ToDictionary(p => p.First, p => Math.Round(p.Second));
        // the numbers of Office themselves
        yield return Make([.. m]);
        double ss = Math.Min(w, h), x = m[0] / 21600, y = m.Count > 1 ? m[1] / 21600 : 0;
        switch (name)
        {
            case "rightArrow" or "notchedRightArrow" or "stripedRightArrow": yield return Make((1 - 2 * y) * 100000, (1 - x) * w / ss * 100000); break;
            case "leftArrow": yield return Make((1 - 2 * y) * 100000, x * w / ss * 100000); break;
            case "downArrow": yield return Make((1 - 2 * y) * 100000, (1 - x) * h / ss * 100000); break;
            case "upArrow": yield return Make((1 - 2 * y) * 100000, x * h / ss * 100000); break;
            case "leftRightArrow": yield return Make((1 - 2 * y) * 100000, x * w / ss * 100000); break;
            case "upDownArrow": yield return Make((1 - 2 * x) * 100000, y * h / ss * 100000); break;
            case "homePlate" or "chevron": yield return Make((1 - x) * w / ss * 100000); break;
            case "wedgeRectCallout" or "wedgeEllipseCallout" or "cloudCallout": yield return Make((x - 0.5) * 100000, (y - 0.5) * 100000); break;
            case "wedgeRoundRectCallout": yield return Make((x - 0.5) * 100000, (y - 0.5) * 100000, 16667); break;
            case "star4" or "star8" or "star16" or "star24" or "star32": yield return Make((0.5 - x) * 100000); break;
            case "can": yield return Make(x * h / ss * 200000); yield return Make(x * h / ss * 100000); break;
            case "foldedCorner": yield return Make((1 - x) * 100000); break;
            case "smileyFace": yield return Make((m[0] - 16515) / 21600 * 100000); break;
            case "moon": yield return Make(x * 100000); break;
        }
        foreach (var factor in any ? new[] { 1, w / ss, h / ss } : [])
        {
            yield return Make([.. m.Select(v => v / 21600 * 100000 * factor)]);
            yield return Make([.. m.Select(v => (1 - v / 21600) * 100000 * factor)]);
        }
    }

    private static string Preset(string name, ShapeGeometry g, List<double> modifiers)
    {
        var values = g.AdjustNames.Zip(modifiers).ToDictionary(p => p.First, p => p.Second);
        return Xml(name, g, values);
    }

    private static string Xml(string name, ShapeGeometry g, IReadOnlyDictionary<string, double> values) => values.Count == 0 ? $"<a:prstGeom prst=\"{name}\"><a:avLst/></a:prstGeom>"
        : $"<a:prstGeom prst=\"{name}\"><a:avLst>{string.Concat(g.AdjustNames.Where(values.ContainsKey).Select(n => string.Create(CultureInfo.InvariantCulture, $"<a:gd name=\"{n}\" fmla=\"val {Math.Round(values[n])}\"/>")))}</a:avLst></a:prstGeom>";
}
