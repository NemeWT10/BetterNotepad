using System.Collections.Immutable;
using System.Text;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Equations;

/// <summary>Turns m:oMath / m:oMathPara into the model. Never throws for odd content: what it does not know is kept as XML.</summary>
public static class OmmlReader
{
    /// <summary>An equation from its XML text (with or without namespace declarations).</summary>
    public static MathEquation Read(string omml) => Read(Parse(omml));

    public static MathEquation Read(XElem e)
    {
        if (e.Name == "m:oMathPara")
        {
            var lines = ImmutableArray.CreateBuilder<MathRow>();
            StringBuilder? extra = null;
            foreach (var c in e.Children)
            {
                if (c.Name == "m:oMath") lines.Add(Row(c));
                else if (c.Name != "m:oMathParaPr") MathXml.Write(extra ??= new StringBuilder(), c);
            }
            // every line but the last ends with a break of its own
            for (var i = 0; i < lines.Count - 1; i++)
                if (lines[i].CharAt(lines[i].Length - 1) == '\n') lines[i] = lines[i].Replace(lines[i].Length - 1, lines[i].Length);
            return new MathEquation(lines.ToImmutable())
            {
                Display = true,
                Justification = Justification(e.Path("m:oMathParaPr", "m:jc")?["m:val"]),
                Extra = extra?.ToString(),
            };
        }
        return new MathEquation(Row(e));
    }

    /// <summary>The document's settings for equations (m:mathPr); null gives Word's defaults.</summary>
    public static MathSettings ReadSettings(XElem? mathPr)
    {
        if (mathPr is null) return MathSettings.Default;
        var d = MathSettings.Default;
        return new MathSettings
        {
            Font = mathPr.Child("m:mathFont")?["m:val"] is { Length: > 0 } f ? f : d.Font,
            Justification = Justification(mathPr.Child("m:defJc")?["m:val"]) ?? d.Justification,
            WrapIndent = mathPr.Child("m:wrapIndent")?.Int("m:val") / 20.0 ?? d.WrapIndent,
            WrapRight = On(mathPr, "m:wrapRight") ?? false,
            BreakAfterOperator = mathPr.Child("m:brkBin")?["m:val"] == "after",
            RepeatOperator = mathPr.Child("m:brkBin")?["m:val"] == "repeat",
            RepeatedMinus = mathPr.Child("m:brkBinSub")?["m:val"] ?? d.RepeatedMinus,
            SmallFractions = On(mathPr, "m:smallFrac") ?? false,
            IntegralLimitsUnderOver = mathPr.Child("m:intLim")?["m:val"] == "undOvr",
            NaryLimitsUnderOver = mathPr.Child("m:naryLim")?["m:val"] is not "subSup",
            LeftMargin = mathPr.Child("m:lMargin")?.Int("m:val") / 20.0 ?? 0,
            RightMargin = mathPr.Child("m:rMargin")?.Int("m:val") / 20.0 ?? 0,
        };
    }

    internal static XElem Parse(string omml)
    {
        var at = omml.IndexOf('<');
        // a slice of a document part carries no declarations of its own
        var root = XmlParser.Parse($"<x xmlns:m=\"{Namespaces.M}\" xmlns:w=\"{Namespaces.W}\" xmlns:w14=\"{Namespaces.UriOf("w14")}\" xmlns:r=\"{Namespaces.R}\" xmlns:mc=\"{Namespaces.Mc}\" xmlns:a=\"{Namespaces.A}\">" + SkipDeclaration(omml, Math.Max(0, at)) + "</x>");
        return root.Children.Count > 0 ? root.Children[0] : root;
    }

    private static string SkipDeclaration(string s, int at)
    {
        if (!s.AsSpan(at).StartsWith("<?xml")) return s;
        var end = s.IndexOf("?>", at, StringComparison.Ordinal);
        return end < 0 ? s : s[(end + 2)..];
    }

    private static MathJustification? Justification(string? v) => v switch
    {
        "left" => MathJustification.Left,
        "right" => MathJustification.Right,
        "center" => MathJustification.Center,
        "centerGroup" => MathJustification.CenterGroup,
        _ => null,
    };

    private static bool? On(XElem pr, string child) => pr.Child(child) is { } c ? XElem.ParseBool(c["m:val"]) ?? true : null;

    // ───────────── rows ─────────────

    internal static MathRow Row(XElem? e)
    {
        if (e is null || e.Children.Count == 0) return MathRow.Empty;
        var items = ImmutableArray.CreateBuilder<MathNode>(e.Children.Count);
        int? size = null;
        string? ctrl = null;
        foreach (var c in e.Children)
        {
            switch (c.Name)
            {
                case "m:argPr": size = c.Child("m:argSz")?.Int("m:val"); break;
                case "m:ctrlPr": ctrl = MathXml.Of(c); break;
                default:
                    if (Node(c) is { } n) items.Add(n);
                    break;
            }
        }
        if (items.Count == 0 && size is null && ctrl is null) return MathRow.Empty;
        return new MathRow(items.ToImmutable()) { ArgSize = size, Ctrl = ctrl };
    }

    private static MathNode? Node(XElem e)
    {
        switch (e.Name)
        {
            case "m:r": return Run(e);
            case "m:f":
            {
                var pr = e.Child("m:fPr");
                return Common(new MathFraction(Row(e.Child("m:num")), Row(e.Child("m:den")), Val(pr, "m:type") switch
                {
                    "skw" => FractionKind.Skewed,
                    "lin" => FractionKind.Linear,
                    "noBar" => FractionKind.NoBar,
                    _ => FractionKind.Bar,
                }), pr, "m:type");
            }
            case "m:sSub": return Common(MathScript.Sub(Row(e.Child("m:e")), Row(e.Child("m:sub"))), e.Child("m:sSubPr"));
            case "m:sSup": return Common(MathScript.Sup(Row(e.Child("m:e")), Row(e.Child("m:sup"))), e.Child("m:sSupPr"));
            case "m:sSubSup":
            {
                var pr = e.Child("m:sSubSupPr");
                return Common(MathScript.SubSup(Row(e.Child("m:e")), Row(e.Child("m:sub")), Row(e.Child("m:sup"))) with { AlignScripts = Flag(pr, "m:alnScr") }, pr, "m:alnScr");
            }
            case "m:sPre": return Common(MathScript.Pre(Row(e.Child("m:sub")), Row(e.Child("m:sup")), Row(e.Child("m:e"))), e.Child("m:sPrePr"));
            case "m:rad":
            {
                var pr = e.Child("m:radPr");
                return Common(new MathRadical(Row(e.Child("m:deg")), Row(e.Child("m:e"))) { HideDegree = Flag(pr, "m:degHide") }, pr, "m:degHide");
            }
            case "m:nary":
            {
                var pr = e.Child("m:naryPr");
                return Common(new MathNary(pr?.Child("m:chr") is { } chr ? chr["m:val"] ?? "" : "∫", Row(e.Child("m:sub")), Row(e.Child("m:sup")), Row(e.Child("m:e")))
                {
                    LimitsUnderOver = Val(pr, "m:limLoc") switch { "undOvr" => true, "subSup" => false, _ => null },
                    Grow = Flag(pr, "m:grow"),
                    HideSub = Flag(pr, "m:subHide"),
                    HideSup = Flag(pr, "m:supHide"),
                }, pr, "m:chr", "m:limLoc", "m:grow", "m:subHide", "m:supHide");
            }
            case "m:d":
            {
                var pr = e.Child("m:dPr");
                var parts = e.ChildrenNamed("m:e").Select(Row).ToImmutableArray();
                return Common(new MathDelimiter(Bracket(pr, "m:begChr", "("), Bracket(pr, "m:endChr", ")"), parts.Length == 0 ? [MathRow.Empty] : parts)
                {
                    Separator = Bracket(pr, "m:sepChr", "|"),
                    Grow = On(pr, "m:grow", true),
                    MatchShape = Val(pr, "m:shp") == "match",
                }, pr, "m:begChr", "m:endChr", "m:sepChr", "m:grow", "m:shp");
            }
            case "m:func": return Common(new MathFunction(Row(e.Child("m:fName")), Row(e.Child("m:e"))), e.Child("m:funcPr"));
            case "m:limLow": return Common(new MathLimit(Row(e.Child("m:e")), Row(e.Child("m:lim")), false), e.Child("m:limLowPr"));
            case "m:limUpp": return Common(new MathLimit(Row(e.Child("m:e")), Row(e.Child("m:lim")), true), e.Child("m:limUppPr"));
            case "m:acc":
            {
                var pr = e.Child("m:accPr");
                return Common(new MathAccent(pr?.Child("m:chr") is { } chr ? chr["m:val"] ?? "" : "\u0302", Row(e.Child("m:e"))), pr, "m:chr");
            }
            case "m:bar":
            {
                var pr = e.Child("m:barPr");
                return Common(new MathBar(Row(e.Child("m:e")), Val(pr, "m:pos") == "top"), pr, "m:pos");
            }
            case "m:groupChr":
            {
                var pr = e.Child("m:groupChrPr");
                var top = Val(pr, "m:pos") == "top";
                return Common(new MathGroupCharacter(pr?.Child("m:chr") is { } chr ? chr["m:val"] ?? "" : "⏟", Row(e.Child("m:e")), top) { JustifyTop = Val(pr, "m:vertJc") is not "bot" }, pr, "m:chr", "m:pos", "m:vertJc");
            }
            case "m:box":
            {
                var pr = e.Child("m:boxPr");
                return Common(new MathBox(Row(e.Child("m:e")))
                {
                    OperatorEmulator = Flag(pr, "m:opEmu"),
                    NoBreak = Flag(pr, "m:noBreak"),
                    Differential = Flag(pr, "m:diff"),
                    Break = pr?.Child("m:brk") is not null,
                    BreakAlign = pr?.Child("m:brk")?.Int("m:alnAt"),
                    Align = Flag(pr, "m:aln"),
                }, pr, "m:opEmu", "m:noBreak", "m:diff", "m:brk", "m:aln");
            }
            case "m:borderBox":
            {
                var pr = e.Child("m:borderBoxPr");
                return Common(new MathBorderBox(Row(e.Child("m:e")))
                {
                    HideTop = Flag(pr, "m:hideTop"), HideBottom = Flag(pr, "m:hideBot"), HideLeft = Flag(pr, "m:hideLeft"), HideRight = Flag(pr, "m:hideRight"),
                    StrikeHorizontal = Flag(pr, "m:strikeH"), StrikeVertical = Flag(pr, "m:strikeV"), StrikeRising = Flag(pr, "m:strikeBLTR"), StrikeFalling = Flag(pr, "m:strikeTLBR"),
                }, pr, "m:hideTop", "m:hideBot", "m:hideLeft", "m:hideRight", "m:strikeH", "m:strikeV", "m:strikeBLTR", "m:strikeTLBR");
            }
            case "m:phant":
            {
                var pr = e.Child("m:phantPr");
                return Common(new MathPhantom(Row(e.Child("m:e")))
                {
                    Show = On(pr, "m:show", true), ZeroWidth = Flag(pr, "m:zeroWid"), ZeroAscent = Flag(pr, "m:zeroAsc"), ZeroDescent = Flag(pr, "m:zeroDesc"), Transparent = Flag(pr, "m:transp"),
                }, pr, "m:show", "m:zeroWid", "m:zeroAsc", "m:zeroDesc", "m:transp");
            }
            case "m:m": return Matrix(e);
            case "m:eqArr":
            {
                var pr = e.Child("m:eqArrPr");
                var lines = e.ChildrenNamed("m:e").Select(Row).ToImmutableArray();
                return Common(new MathArray(lines.Length == 0 ? [MathRow.Empty] : lines)
                {
                    Vertical = Vertical(pr), MaxDistribution = Flag(pr, "m:maxDist"), ObjectDistribution = Flag(pr, "m:objDist"), RowRule = Int(pr, "m:rSpRule"), RowSpacing = Int(pr, "m:rSp"),
                }, pr, "m:baseJc", "m:maxDist", "m:objDist", "m:rSpRule", "m:rSp");
            }
            case "w:proofErr" or "w:lastRenderedPageBreak": return null;
            // content that belongs to the equation although something is wrapped around it
            case "w:ins" or "w:moveTo" or "w:smartTag" or "w:customXml" or "w:hyperlink" or "w:sdt" or "w:sdtContent" or "m:oMath":
                return new MathRaw(MathXml.Of(e), Row(e.Name == "w:sdt" ? e.Child("w:sdtContent") : e));
            default: return new MathRaw(MathXml.Of(e), null);
        }
    }

    private static MathMatrix Matrix(XElem e)
    {
        var pr = e.Child("m:mPr");
        var rows = e.ChildrenNamed("m:mr").Select(r => r.ChildrenNamed("m:e").Select(Row).ToList()).ToList();
        var columns = Math.Max(1, rows.Count == 0 ? 1 : rows.Max(r => r.Count));
        var cells = ImmutableArray.CreateBuilder<MathRow>();
        foreach (var r in rows)
            for (var i = 0; i < columns; i++) cells.Add(i < r.Count ? r[i] : MathRow.Empty);
        if (cells.Count == 0) cells.Add(MathRow.Empty);
        var align = ImmutableArray.CreateBuilder<MathAlign>();
        foreach (var mc in pr?.Child("m:mcs")?.ChildrenNamed("m:mc") ?? [])
        {
            var a = mc.Path("m:mcPr", "m:mcJc")?["m:val"] switch { "left" => MathAlign.Left, "right" => MathAlign.Right, _ => MathAlign.Center };
            for (var n = Math.Clamp(mc.Path("m:mcPr", "m:count")?.Int("m:val") ?? 1, 1, 256); n > 0 && align.Count < columns; n--) align.Add(a);
        }
        return Common(new MathMatrix(columns, cells.ToImmutable())
        {
            ColumnAlign = align.ToImmutable(), Vertical = Vertical(pr), HidePlaceholders = Flag(pr, "m:plcHide"), RowRule = Int(pr, "m:rSpRule"), RowSpacing = Int(pr, "m:rSp"),
            GapRule = Int(pr, "m:cGpRule"), Gap = Int(pr, "m:cGp"), MinColumnWidth = Int(pr, "m:cSp"),
        }, pr, "m:baseJc", "m:plcHide", "m:rSpRule", "m:cGpRule", "m:rSp", "m:cSp", "m:cGp", "m:mcs");
    }

    /// <summary>What every structure has: control properties, and children of the property element that nobody asked for.</summary>
    private static T Common<T>(T node, XElem? pr, params ReadOnlySpan<string> known) where T : MathStructure
    {
        if (pr is null || pr.Children.Count == 0) return node;
        string? ctrl = null;
        StringBuilder? extra = null;
        foreach (var c in pr.Children)
        {
            if (c.Name == "m:ctrlPr") ctrl = MathXml.Of(c);
            else if (!known.Contains(c.Name)) MathXml.Write(extra ??= new StringBuilder(), c);
        }
        return ctrl is null && extra is null ? node : node with { Ctrl = ctrl, Extra = extra?.ToString() };
    }

    private static string? Val(XElem? pr, string child) => pr?.Child(child)?["m:val"];

    private static int? Int(XElem? pr, string child) => pr?.Child(child)?.Int("m:val");

    private static bool Flag(XElem? pr, string child) => On(pr, child, false);

    private static bool On(XElem? pr, string child, bool missing) => pr is null ? missing : On(pr, child) ?? missing;

    /// <summary>A missing element is the default bracket, one without a value is no bracket.</summary>
    private static string Bracket(XElem? pr, string child, string standard) => pr?.Child(child) is { } c ? c["m:val"] ?? "" : standard;

    private static MathVertical Vertical(XElem? pr) => Val(pr, "m:baseJc") switch { "top" => MathVertical.Top, "bot" or "bottom" => MathVertical.Bottom, _ => MathVertical.Center };

    // ───────────── runs ─────────────

    private static MathNode? Run(XElem e)
    {
        StringBuilder? more = null;
        string? text = null;
        var unknown = false;
        var style = MathRunStyle.Default;
        var props = MathTextProps.None;
        foreach (var c in e.Children)
        {
            string? part = null;
            switch (c.Name)
            {
                case "m:rPr": style = Style(c); break;
                case "w:rPr": props = Props(c); break;
                // in presentations; size and color are the same in the whole equation and come from whoever draws it
                case "a:rPr": props = new MathTextProps { Raw = MathXml.Of(c) }; break;
                case "m:t" or "w:t": part = c["xml:space"] == "preserve" || e.Child("a:rPr") is not null ? c.Text : c.Text.Trim(' ', '\t', '\r', '\n'); break;
                case "w:br" or "w:cr": part = "\n"; break;
                case "w:tab": part = "\t"; break;
                case "w:noBreakHyphen": part = "\u2011"; break;
                case "w:lastRenderedPageBreak": break;
                default: unknown = true; break;
            }
            if (part is null) continue;
            if (text is null) text = part;
            else (more ??= new StringBuilder(text)).Append(part);
        }
        text = more?.ToString() ?? text ?? "";
        var run = new MathRun(text, style, props);
        if (unknown) return new MathRaw(MathXml.Of(e), text.Length == 0 ? null : new MathRow(run));
        return text.Length == 0 ? null : run;
    }

    private static MathRunStyle Style(XElem e)
    {
        if (e.Children.Count == 0) return MathRunStyle.Default;
        var s = MathRunStyle.Default;
        StringBuilder? extra = null;
        foreach (var c in e.Children)
        {
            var v = c["m:val"];
            switch (c.Name)
            {
                case "m:lit": s = s with { Literal = XElem.ParseBool(v) ?? true }; break;
                case "m:nor": s = s with { Normal = XElem.ParseBool(v) ?? true }; break;
                case "m:scr":
                    s = s with
                    {
                        Alphabet = v switch
                        {
                            "script" => MathAlphabet.Script, "fraktur" => MathAlphabet.Fraktur, "double-struck" => MathAlphabet.DoubleStruck, "sans-serif" => MathAlphabet.SansSerif,
                            "monospace" => MathAlphabet.Monospace, _ => MathAlphabet.Roman,
                        },
                    };
                    break;
                case "m:sty": s = s with { Face = v switch { "p" => MathFace.Plain, "b" => MathFace.Bold, "bi" => MathFace.BoldItalic, _ => MathFace.Italic } }; break;
                case "m:brk": s = s with { Break = true, BreakAlign = c.Int("m:alnAt") }; break;
                case "m:aln": s = s with { Align = XElem.ParseBool(v) ?? true }; break;
                default: MathXml.Write(extra ??= new StringBuilder(), c); break;
            }
        }
        return extra is null ? s : s with { Extra = extra.ToString() };
    }

    internal static MathTextProps Props(XElem e)
    {
        string? color = null, highlight = null, font = null;
        double? size = null;
        bool bold = false, italic = false, underline = false, strike = false;
        foreach (var c in e.Children)
        {
            switch (c.Name)
            {
                case "w:sz": size = c.Int("w:val") / 2.0; break;
                case "w:color": color = c["w:val"] is { Length: 6 } hex && hex != "auto" ? hex.ToUpperInvariant() : null; break;
                case "w:highlight": highlight = c["w:val"] is "none" ? null : c["w:val"]; break;
                case "w:shd": highlight ??= c["w:fill"] is { Length: 6 } fill ? fill.ToUpperInvariant() : null; break;
                case "w:rFonts": font = c["w:ascii"] ?? c["w:hAnsi"]; break;
                case "w:b": bold = XElem.ParseBool(c["w:val"]) ?? true; break;
                case "w:i": italic = XElem.ParseBool(c["w:val"]) ?? true; break;
                case "w:u": underline = c["w:val"] is not "none"; break;
                case "w:strike" or "w:dstrike": strike = XElem.ParseBool(c["w:val"]) ?? true; break;
            }
        }
        var raw = MathXml.Of(e);
        return raw == MathTextProps.Default.Raw ? MathTextProps.Default : new MathTextProps { Raw = raw, Size = size, Color = color, Highlight = highlight, Font = font, Bold = bold, Italic = italic, Underline = underline, Strike = strike };
    }

    /// <summary>The text properties inside an m:ctrlPr.</summary>
    public static MathTextProps? CtrlProps(string? ctrl)
    {
        if (ctrl is null) return null;
        if (Cache.Count > 500) Cache.Clear();
        return Cache.GetOrAdd(ctrl, static c => Parse(c) is var e && e.Child("w:rPr") is { } rPr ? Props(rPr) : e.Child("a:rPr") is { } drawn ? new MathTextProps { Raw = MathXml.Of(drawn) } : MathTextProps.None);
    }

    private static readonly System.Collections.Concurrent.ConcurrentDictionary<string, MathTextProps> Cache = new(StringComparer.Ordinal);
}

/// <summary>Elements back to XML text, with the canonical prefixes.</summary>
internal static class MathXml
{
    public static string Of(XElem e)
    {
        var sb = new StringBuilder();
        Write(sb, e);
        return sb.ToString();
    }

    public static void Write(StringBuilder sb, XElem e)
    {
        if (e.Name.StartsWith('?')) return; // a namespace nobody can name again
        sb.Append('<').Append(e.Name);
        foreach (var a in e.Attrs)
            if (!a.Name.StartsWith('?')) sb.Append(' ').Append(a.Name).Append("=\"").Append(XmlText.Attr(a.Value)).Append('"');
        if (e.Children.Count == 0 && e.Text.Length == 0)
        {
            sb.Append("/>");
            return;
        }
        sb.Append('>');
        // the reader keeps no order between text and elements; parts with both do not occur in documents
        if (e.Text.Length > 0 && (e.Children.Count == 0 || !string.IsNullOrWhiteSpace(e.Text))) sb.Append(XmlText.Content(e.Text));
        foreach (var c in e.Children) Write(sb, c);
        sb.Append("</").Append(e.Name).Append('>');
    }
}
