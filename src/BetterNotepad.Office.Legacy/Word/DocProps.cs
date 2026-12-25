namespace BetterNotepad.Office.Legacy.Word;

/// <summary>Turns the stored changes of characters and paragraphs into the properties of the new format.</summary>
internal static class DocProps
{
    private static readonly Dictionary<int, string> Toggles = new()
    {
        [0x0835] = "b", [0x0836] = "i", [0x0837] = "strike", [0x0838] = "outline", [0x0839] = "shadow", [0x083A] = "smallCaps", [0x083B] = "caps", [0x083C] = "vanish", [0x0854] = "imprint", [0x0858] = "emboss",
        [0x085C] = "bCs", [0x085D] = "iCs",
    };

    private static readonly string[] Alignments = ["left", "center", "right", "both", "distribute", "mediumKashida", "", "highKashida", "lowKashida", "thaiDistribute"];

    public static void Characters(PropSet p, IEnumerable<Sprm> changes, DocStyles styles, Func<string, bool> styleHas)
    {
        foreach (var s in changes)
        {
            if (Toggles.TryGetValue(s.Code, out var toggle))
            {
                // 128 = as the style has it, 129 = the opposite of that
                if (s.Byte is 0 or 1) p.Flag(toggle, s.Byte == 1);
                else if (s.Byte == 0x80) p.Drop(toggle);
                else if (s.Byte == 0x81) p.Flag(toggle, !styleHas(toggle));
                continue;
            }
            switch (s.Code)
            {
                case 0x4A30:
                    if (styles.IdOf(s.U16, 2) is { } id) p.Val("rStyle", id);
                    break;
                case 0x2A53: p.Flag("dstrike", s.Byte != 0); break;
                case 0x0811: p.Flag("webHidden", s.Byte != 0); break;
                case 0x0818: p.Flag("specVanish", s.Byte != 0); break;
                case 0x0875: p.Flag("noProof", s.Byte != 0); break;
                case 0x085A: p.Flag("rtl", s.Byte != 0); break;
                case 0x0882: p.Flag("cs", s.Byte != 0); break;
                case 0x4A4F: Font(p, "ascii", styles.Font(s.U16)); break;
                case 0x4A50: Font(p, "eastAsia", styles.Font(s.U16)); break;
                case 0x4A51: Font(p, "hAnsi", styles.Font(s.U16)); break;
                case 0x4A5E: Font(p, "cs", styles.Font(s.U16)); break;
                case 0x286F when s.Byte is 1 or 2: p.Attr("rFonts", "hint", s.Byte == 1 ? "eastAsia" : "cs"); break;
                case 0x2A42: p.Val("color", DocLook.Color(s.Byte)); break;
                case 0x6870: p.Val("color", DocLook.Color(s.Value.Span)); break;
                case 0x8840: p.Val("spacing", s.I16); break;
                case 0x4852: p.Val("w", s.U16); break;
                case 0x484B: p.Val("kern", s.U16); break;
                case 0x4845: p.Val("position", s.I16); break;
                case 0x4A43: p.Val("sz", s.U16); break;
                case 0x4A61: p.Val("szCs", s.U16); break;
                case 0x2A0C: p.Val("highlight", DocLook.Highlight(s.Byte)); break;
                case 0x2A3E:
                    var color = p.Value("u", "color");
                    p.Val("u", Underline(s.Byte));
                    if (color is not null) p.Attr("u", "color", color);
                    break;
                case 0x6877: p.Attr("u", "color", DocLook.Color(s.Value.Span)); break;
                case 0x2859: p.Val("effect", s.Byte switch { 1 => "lights", 2 => "blinkBackground", 3 => "sparkle", 4 => "antsBlack", 5 => "antsRed", 6 => "shimmer", _ => "none" }); break;
                case 0x6865 or 0xCA72: Element(p, "bdr", DocLook.Border("bdr", s.Value.Span)); break;
                case 0x4866 or 0xCA71: Shading(p, s); break;
                case 0x2A48: p.Val("vertAlign", s.Byte switch { 1 => "superscript", 2 => "subscript", _ => "baseline" }); break;
                case 0x2A34: p.Val("em", s.Byte switch { 1 => "dot", 2 => "comma", 3 => "circle", 4 => "underDot", _ => "none" }); break;
                case 0x486D or 0x4873: Language(p, "val", s.U16); break;
                case 0x486E or 0x4874: Language(p, "eastAsia", s.U16); break;
                case 0x485F: Language(p, "bidi", s.U16); break;
            }
        }
        // an underline color alone would underline
        if (p.Has("u") && p.Value("u") is null) p.Drop("u");
    }

    private static void Font(PropSet p, string script, string? name)
    {
        if (name is not null) p.Attr("rFonts", script, name);
    }

    private static void Language(PropSet p, string script, int id)
    {
        if (DocLook.Language(id) is { } name) p.Attr("lang", script, name);
    }

    private static void Shading(PropSet p, Sprm s)
    {
        p.Drop("shd");
        if (DocLook.Shading(s.Value.Span) is not { } look) return;
        p.Attr("shd", "val", look.Pattern);
        p.Attr("shd", "color", look.Color);
        p.Attr("shd", "fill", look.Fill);
    }

    /// <summary>Takes over the attributes of a ready element.</summary>
    private static void Element(PropSet p, string name, string xml)
    {
        p.Drop(name);
        foreach (var part in xml.Split(' ', StringSplitOptions.RemoveEmptyEntries).Skip(1))
            if (part.Split('"') is [var attribute, var value, ..]) p.Attr(name, attribute[2..^1], value);
    }

    private static string Underline(int kul) => kul switch
    {
        1 => "single", 2 => "words", 3 => "double", 4 => "dotted", 6 => "thick", 7 => "dash", 9 => "dotDash", 10 => "dotDotDash", 11 => "wave", 20 => "dottedHeavy", 23 => "dashedHeavy", 25 => "dashDotHeavy",
        26 => "dashDotDotHeavy", 27 => "wavyHeavy", 39 => "dashLong", 43 => "wavyDouble", 55 => "dashLongHeavy", _ => "none",
    };

    public static void Paragraph(PropSet p, IEnumerable<Sprm> changes)
    {
        foreach (var s in changes)
        {
            switch (s.Code)
            {
                case 0x2403 or 0x2461: p.Val("jc", Alignments.ElementAtOrDefault(s.Byte) is { Length: > 0 } a ? a : "both"); break;
                case 0x2405: p.Flag("keepLines", s.Byte != 0); break;
                case 0x2406: p.Flag("keepNext", s.Byte != 0); break;
                case 0x2407: p.Flag("pageBreakBefore", s.Byte != 0); break;
                case 0x2431: p.Flag("widowControl", s.Byte != 0); break;
                case 0x240C: p.Flag("suppressLineNumbers", s.Byte != 0); break;
                case 0x242A: p.Flag("suppressAutoHyphens", s.Byte != 0); break;
                case 0x2433: p.Flag("kinsoku", s.Byte != 0); break;
                case 0x2434: p.Flag("wordWrap", s.Byte != 0); break;
                case 0x2435: p.Flag("overflowPunct", s.Byte != 0); break;
                case 0x2436: p.Flag("topLinePunct", s.Byte != 0); break;
                case 0x2437: p.Flag("autoSpaceDE", s.Byte != 0); break;
                case 0x2438: p.Flag("autoSpaceDN", s.Byte != 0); break;
                case 0x2441: p.Flag("bidi", s.Byte != 0); break;
                case 0x2447: p.Flag("snapToGrid", s.Byte != 0); break;
                case 0x2448: p.Flag("adjustRightInd", s.Byte != 0); break;
                case 0x246D: p.Flag("contextualSpacing", s.Byte != 0); break;
                case 0x2470: p.Flag("mirrorIndents", s.Byte != 0); break;
                case 0x2462: p.Flag("suppressOverlap", s.Byte != 0); break;
                case 0x260A: p.Child("numPr", 0, $"<w:ilvl w:val=\"{Math.Min(s.Byte, 8)}\"/>"); break;
                case 0x460B: p.Child("numPr", 1, $"<w:numId w:val=\"{(s.U16 < 0x7FF ? s.U16 : 0)}\"/>"); break;
                case 0x2640: p.Val("outlineLvl", Math.Min(s.Byte, 9)); break;
                case 0x840E or 0x845D: p.Attr("ind", "right", s.I16); break;
                case 0x840F or 0x845E: p.Attr("ind", "left", s.I16); break;
                case 0x4610 or 0x465F: p.Attr("ind", "left", Math.Max(0, int.Parse(p.Value("ind", "left") ?? "0") + s.I16)); break;
                case 0x8411 or 0x8460:
                    p.Drop("ind", "firstLine");
                    p.Drop("ind", "hanging");
                    p.Attr("ind", s.I16 < 0 ? "hanging" : "firstLine", Math.Abs(s.I16));
                    break;
                case 0x4456: p.Attr("ind", "leftChars", s.I16); break;
                case 0x4455: p.Attr("ind", "rightChars", s.I16); break;
                case 0x4457: p.Attr("ind", s.I16 < 0 ? "hangingChars" : "firstLineChars", Math.Abs(s.I16)); break;
                case 0x4458: p.Attr("spacing", "beforeLines", s.I16); break;
                case 0x4459: p.Attr("spacing", "afterLines", s.I16); break;
                case 0x6412:
                    int line = s.I16, multiple = DocFile.I16(s.Value.Span, 2);
                    if (line == 0) (line, multiple) = (240, 1);
                    p.Attr("spacing", "line", Math.Abs(line));
                    p.Attr("spacing", "lineRule", multiple != 0 ? "auto" : line < 0 ? "exact" : "atLeast");
                    break;
                case 0xA413: p.Attr("spacing", "before", s.U16); break;
                case 0xA414: p.Attr("spacing", "after", s.U16); break;
                case 0x245B: p.Attr("spacing", "beforeAutospacing", s.Byte != 0 ? 1 : 0); break;
                case 0x245C: p.Attr("spacing", "afterAutospacing", s.Byte != 0 ? 1 : 0); break;
                case 0xC60D or 0xC615: Tabs(p, s); break;
                case 0x6424 or 0xC64E: Border(p, 0, "top", s); break;
                case 0x6425 or 0xC64F: Border(p, 1, "left", s); break;
                case 0x6426 or 0xC650: Border(p, 2, "bottom", s); break;
                case 0x6427 or 0xC651: Border(p, 3, "right", s); break;
                case 0x6428 or 0xC652: Border(p, 4, "between", s); break;
                case 0x6629 or 0xC653: Border(p, 5, "bar", s); break;
                case 0x442D or 0xC64D: Shading(p, s); break;
                case 0x4439: p.Val("textAlignment", s.U16 switch { 0 => "top", 1 => "center", 2 => "baseline", 3 => "bottom", _ => "auto" }); break;
                case 0x443A: p.Val("textDirection", s.U16 switch { 1 => "tbRl", 3 => "btLr", 4 => "lrTbV", 5 => "tbRlV", _ => "lrTb" }); break;
                case 0x261B:
                    p.Attr("framePr", "vAnchor", (s.Byte >> 4 & 3) switch { 0 => "margin", 1 => "page", _ => "text" });
                    p.Attr("framePr", "hAnchor", (s.Byte >> 6 & 3) switch { 1 => "margin", 2 => "page", _ => "text" });
                    break;
                case 0x8418: Place(p, "x", s.I16, [(0, "left"), (-4, "center"), (-8, "right"), (-12, "inside"), (-16, "outside")]); break;
                case 0x8419: Place(p, "y", s.I16, [(0, "inline"), (-4, "top"), (-8, "center"), (-12, "bottom"), (-16, "inside"), (-20, "outside")]); break;
                case 0x841A: p.Attr("framePr", "w", s.U16); break;
                case 0x442B:
                    p.Attr("framePr", "h", s.U16 & 0x7FFF);
                    p.Attr("framePr", "hRule", (s.U16 & 0x8000) != 0 ? "atLeast" : "exact");
                    break;
                case 0x842F: p.Attr("framePr", "hSpace", s.U16); break;
                case 0x842E: p.Attr("framePr", "vSpace", s.U16); break;
                case 0x2423 when s.Byte is > 0 and < 6: p.Attr("framePr", "wrap", s.Byte switch { 1 => "notBeside", 2 => "around", 3 => "none", 4 => "tight", _ => "through" }); break;
                case 0x2430 when s.Byte != 0: p.Attr("framePr", "anchorLock", 1); break;
                case 0x442C when (s.U16 & 7) is 1 or 2:
                    p.Attr("framePr", "dropCap", (s.U16 & 7) == 1 ? "drop" : "margin");
                    p.Attr("framePr", "lines", s.U16 >> 3 & 31);
                    break;
            }
        }
    }

    private static void Place(PropSet p, string axis, int value, (int Code, string Name)[] names)
    {
        p.Drop("framePr", axis);
        p.Drop("framePr", axis + "Align");
        foreach (var (code, name) in names)
        {
            if (code != value) continue;
            p.Attr("framePr", axis + "Align", name);
            return;
        }
        p.Attr("framePr", axis, value > 0 ? value - 1 : value); // stored one too large, so that zero can mean "left"
    }

    private static void Border(PropSet p, int place, string side, Sprm s) => p.Child("pBdr", place, DocLook.Border(side, s.Value.Span));

    private static void Tabs(PropSet p, Sprm s)
    {
        var b = s.Value.Span;
        if (b.Length < 2) return;
        int deleted = b[0], at = 1;
        for (var i = 0; i < deleted; i++) p.Child("tabs", DocFile.I16(b, at + i * 2), $"<w:tab w:val=\"clear\" w:pos=\"{DocFile.I16(b, at + i * 2)}\"/>");
        at += deleted * (s.Code == 0xC615 ? 4 : 2);
        if (at >= b.Length) return;
        int added = b[at++];
        for (var i = 0; i < added && at + added * 2 + i < b.Length; i++)
        {
            int position = DocFile.I16(b, at + i * 2), look = b[at + added * 2 + i];
            var kind = (look & 7) switch { 1 => "center", 2 => "right", 3 => "decimal", 4 => "bar", 6 => "num", _ => "left" };
            var leader = (look >> 3 & 7) switch { 1 => " w:leader=\"dot\"", 2 => " w:leader=\"hyphen\"", 3 => " w:leader=\"underscore\"", 4 => " w:leader=\"heavy\"", 5 => " w:leader=\"middleDot\"", _ => "" };
            p.Child("tabs", position, $"<w:tab w:val=\"{kind}\"{leader} w:pos=\"{position}\"/>");
        }
    }
}
