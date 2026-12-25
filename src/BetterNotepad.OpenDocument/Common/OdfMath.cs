using System.Globalization;
using System.Text;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>Equations: MathML, which OpenDocument stores as an object of its own, ↔ the m:oMath of Office.</summary>
public static class OdfMath
{
    private const string Font = "<w:rPr><w:rFonts w:ascii=\"Cambria Math\" w:hAnsi=\"Cambria Math\"/></w:rPr>";
    private const int MaxDepth = 120;

    private const string Openers = "([{⟨⌊⌈⟦", Closers = ")]}⟩⌋⌉⟧";

    /// <summary>What MathML draws over a letter as an operator and Office as a combining mark.</summary>
    private static readonly (string Operator, string Mark)[] Accents =
    [
        ("→", "\u20D7"), ("^", "\u0302"), ("~", "\u0303"), ("-", "\u0305"), (".", "\u0307"), ("..", "\u0308"), ("...", "\u20DB"), ("ˇ", "\u030C"), ("´", "\u0301"), ("`", "\u0300"), ("˘", "\u0306"), ("˚", "\u030A"), ("←", "\u20D6"), ("↔", "\u20E1"),
        ("ˆ", "\u0302"), ("˜", "\u0303"), ("¯", "\u0305"), ("‾", "\u0305"), ("˙", "\u0307"), ("¨", "\u0308"), ("⃗", "\u20D7"), ("\u0302", "\u0302"), ("\u0303", "\u0303"), ("\u0305", "\u0305"), ("\u0307", "\u0307"), ("\u0308", "\u0308"),
    ];

    private static bool IsNary(string s) => s.Length > 0 && s[0] is '∑' or '∏' or '∐' or '∫' or '∬' or '∭' or '∮' or '∯' or '∰' or '∱' or '∲' or '∳' or '⋃' or '⋂' or '⋁' or '⋀' or '⨀' or '⨁' or '⨂' or '⨃' or '⨄' or '⨅' or '⨆';

    // ───────────── MathML → m:oMath ─────────────

    /// <summary>An m:oMath for math:math, without a namespace declaration.</summary>
    /// <param name="wordRuns">Runs carry their font as Word has it; PowerPoint wants a:rPr, which the caller adds.</param>
    public static string ToOffice(XElem math, bool wordRuns = true)
    {
        var to = new Reader(wordRuns);
        return $"<m:oMath>{to.Row(math.Name == "math:math" ? math.Children : [math], 0)}</m:oMath>";
    }

    private readonly record struct Look(string? Sty, string? Scr, bool Text, string? Color);

    /// <summary>Text of one look that may still grow, or finished XML.</summary>
    private readonly record struct Piece(string Content, Look Look, bool Neutral, bool IsRun);

    private sealed class Reader(bool word)
    {
        public string Row(IReadOnlyList<XElem> list, int depth)
        {
            var pieces = new List<Piece>();
            Add(list, 0, list.Count, pieces, depth);
            return Join(pieces);
        }

        private string Of(XElem? e, int depth) => e is null ? "" : Row([e], depth);

        private string Join(List<Piece> pieces)
        {
            var sb = new StringBuilder();
            for (var i = 0; i < pieces.Count; i++)
            {
                if (!pieces[i].IsRun)
                {
                    sb.Append(pieces[i].Content);
                    continue;
                }
                // digits and signs look the same whatever the letters around them are
                var text = new StringBuilder(pieces[i].Content);
                var (look, neutral) = (pieces[i].Look, pieces[i].Neutral);
                for (; i + 1 < pieces.Count && pieces[i + 1] is { IsRun: true } next && (next.Look == look || (neutral || next.Neutral) && !look.Text && !next.Look.Text && look.Color == next.Look.Color); i++)
                {
                    text.Append(next.Content);
                    if (neutral && !next.Neutral) (look, neutral) = (next.Look, false);
                }
                sb.Append("<m:r>");
                if (look.Text) sb.Append("<m:rPr><m:nor/></m:rPr>");
                else if (look.Sty is not null || look.Scr is not null) sb.Append("<m:rPr>").Append(look.Scr is null ? "" : $"<m:scr m:val=\"{look.Scr}\"/>").Append(look.Sty is null ? "" : $"<m:sty m:val=\"{look.Sty}\"/>").Append("</m:rPr>");
                if (word) sb.Append(look.Color is null ? Font : Font.Replace("</w:rPr>", $"<w:color w:val=\"{look.Color}\"/></w:rPr>"));
                sb.Append("<m:t xml:space=\"preserve\">").Append(XmlText.Content(text.ToString())).Append("</m:t></m:r>");
            }
            return sb.ToString();
        }

        private string? _color;

        private void Add(IReadOnlyList<XElem> list, int from, int to, List<Piece> pieces, int depth)
        {
            if (depth > MaxDepth) throw new InvalidDataException("An equation is nested too deep.");
            for (var i = from; i < to; i++)
            {
                var e = list[i];
                // a function and what it is applied to
                if (i + 2 < to && Sign(list[i + 1]) == "\u2061")
                {
                    pieces.Add(Xml($"<m:func><m:fName>{Of(e, depth + 1)}</m:fName><m:e>{Of(list[i + 2], depth + 1)}</m:e></m:func>"));
                    i += 2;
                    continue;
                }
                if (Nary(e) is { } sign)
                {
                    var next = i + 1 < to && Sign(list[i + 1]) is null ? list[++i] : null;
                    pieces.Add(Xml(NaryXml(e, sign, next, depth)));
                    continue;
                }
                if (Sign(e) is { Length: 1 } open && Openers.IndexOf(open[0]) is >= 0 and var kind)
                {
                    var close = Closing(list, i, to, kind);
                    if (close > 0)
                    {
                        pieces.Add(Xml(Fence(open, Sign(list[close])!, list, i + 1, close, depth)));
                        i = close;
                        continue;
                    }
                    // one brace in front of cases
                    if (i == from && to - from >= 2 && (e["form"] == "prefix" || list[^1].Name == "math:mtable"))
                    {
                        var last = Sign(list[to - 1]) == "" ? to - 1 : to;
                        pieces.Add(Xml(Fence(open, "", list, i + 1, last, depth)));
                        return;
                    }
                }
                if (Sign(e) is "|" or "‖" or "∣" or "∥" && i == from && to - from > 2 && Sign(list[to - 1]) == Sign(e))
                {
                    pieces.Add(Xml(Fence(Sign(e)!, Sign(e)!, list, i + 1, to - 1, depth)));
                    return;
                }
                One(e, pieces, depth + 1);
            }
        }

        private static int Closing(IReadOnlyList<XElem> list, int open, int to, int kind)
        {
            var level = 0;
            for (var i = open; i < to; i++)
            {
                if (Sign(list[i]) is not { Length: 1 } s) continue;
                if (s[0] == Openers[kind]) level++;
                else if (s[0] == Closers[kind] && --level == 0) return i;
            }
            return -1;
        }

        private string Fence(string open, string close, IReadOnlyList<XElem> list, int from, int to, int depth)
        {
            var inside = new List<Piece>();
            Add(list, from, to, inside, depth + 1);
            var chars = open == "(" && close == ")" ? "" : $"<m:dPr><m:begChr m:val=\"{XmlText.Attr(open)}\"/><m:endChr m:val=\"{XmlText.Attr(close)}\"/></m:dPr>";
            return $"<m:d>{chars}<m:e>{Join(inside)}</m:e></m:d>";
        }

        private static Piece Xml(string s) => new(s, default, false, false);

        /// <summary>The text of an operator, null for anything else.</summary>
        private static string? Sign(XElem e) => e.Name == "math:mo" ? e.Text.Trim() : e.Name is "math:mrow" or "math:mstyle" && e.Children.Count == 1 ? Sign(e.Children[0]) : null;

        private static string? Nary(XElem e) => e.Name is "math:munderover" or "math:msubsup" or "math:munder" or "math:mover" or "math:msub" or "math:msup" && e.Children.Count > 1 && Sign(e.Children[0]) is { } s && IsNary(s) ? s : null;

        private string NaryXml(XElem e, string sign, XElem? next, int depth)
        {
            var c = e.Children;
            XElem? below = e.Name is "math:munderover" or "math:msubsup" or "math:munder" or "math:msub" ? c[1] : null;
            XElem? above = e.Name is "math:munderover" or "math:msubsup" ? c.ElementAtOrDefault(2) : e.Name is "math:mover" or "math:msup" ? c[1] : null;
            var under = e.Name is "math:munderover" or "math:munder" or "math:mover";
            return $"<m:nary><m:naryPr><m:chr m:val=\"{XmlText.Attr(sign)}\"/><m:limLoc m:val=\"{(under ? "undOvr" : "subSup")}\"/>{(below is null ? "<m:subHide m:val=\"1\"/>" : "")}{(above is null ? "<m:supHide m:val=\"1\"/>" : "")}</m:naryPr>"
                + $"<m:sub>{Of(below, depth + 1)}</m:sub><m:sup>{Of(above, depth + 1)}</m:sup><m:e>{Of(next, depth + 1)}</m:e></m:nary>";
        }

        private void One(XElem e, List<Piece> to, int depth)
        {
            if (depth > MaxDepth) throw new InvalidDataException("An equation is nested too deep.");
            var c = e.Children;
            string At(int i) => Of(c.ElementAtOrDefault(i), depth);
            switch (e.Name)
            {
                case "math:mi": Letters(to, e.Text.Trim(), Variant(e, e.Text.Trim().Length > 1 && !char.IsSurrogate(e.Text.Trim()[0])), false); break;
                case "math:mn": Letters(to, e.Text.Trim(), Variant(e, false), e["mathvariant"] is null); break;
                case "math:mo":
                    var sign = e.Text.Trim();
                    if (sign is not ("" or "\u2061" or "\u2062" or "\u2063" or "\u2064")) Letters(to, sign, Variant(e, false), e["mathvariant"] is null);
                    break;
                case "math:mtext": Letters(to, e.Text.Trim('\r', '\n'), new Look(null, null, true, _color), false); break;
                case "math:ms": Letters(to, "\"" + e.Text + "\"", new Look(null, null, true, _color), false); break;
                case "math:mspace":
                    if (e["width"] is { } width && !width.StartsWith('0') && !width.StartsWith('-')) Letters(to, "\u2003", new Look(null, null, false, _color), true);
                    break;
                case "math:mstyle" or "math:mrow" or "math:mpadded" or "math:merror" or "math:math":
                {
                    var before = _color;
                    _color = OdfUnits.Hex(e["mathcolor"]) ?? _color;
                    Add(c, 0, c.Count, to, depth);
                    _color = before;
                    break;
                }
                case "math:semantics" or "math:maction":
                    if (c.Count > 0) One(c[0], to, depth + 1);
                    break;
                case "math:mfrac":
                {
                    var type = e["linethickness"] is "0" or "0pt" or "0cm" or "0px" or "0em" ? "noBar" : e["bevelled"] == "true" ? "skw" : null;
                    to.Add(Xml($"<m:f>{(type is null ? "" : $"<m:fPr><m:type m:val=\"{type}\"/></m:fPr>")}<m:num>{At(0)}</m:num><m:den>{At(1)}</m:den></m:f>"));
                    break;
                }
                case "math:msqrt": to.Add(Xml($"<m:rad><m:radPr><m:degHide m:val=\"1\"/></m:radPr><m:deg/><m:e>{Row(c, depth)}</m:e></m:rad>")); break;
                case "math:mroot": to.Add(Xml($"<m:rad><m:deg>{At(1)}</m:deg><m:e>{At(0)}</m:e></m:rad>")); break;
                case "math:msub": to.Add(Xml($"<m:sSub><m:e>{At(0)}</m:e><m:sub>{At(1)}</m:sub></m:sSub>")); break;
                case "math:msup": to.Add(Xml($"<m:sSup><m:e>{At(0)}</m:e><m:sup>{At(1)}</m:sup></m:sSup>")); break;
                case "math:msubsup": to.Add(Xml($"<m:sSubSup><m:e>{At(0)}</m:e><m:sub>{At(1)}</m:sub><m:sup>{At(2)}</m:sup></m:sSubSup>")); break;
                case "math:munder" or "math:mover": to.Add(Xml(Limit(e, depth))); break;
                case "math:munderover": to.Add(Xml($"<m:limUpp><m:e><m:limLow><m:e>{At(0)}</m:e><m:lim>{At(1)}</m:lim></m:limLow></m:e><m:lim>{At(2)}</m:lim></m:limUpp>")); break;
                case "math:mmultiscripts": to.Add(Xml(Scripts(c, depth))); break;
                case "math:mfenced":
                {
                    string open = e["open"] ?? "(", close = e["close"] ?? ")", between = (e["separators"] ?? ",").Trim();
                    var inside = new List<Piece>();
                    for (var i = 0; i < c.Count; i++)
                    {
                        if (i > 0 && between.Length > 0) Letters(inside, between[Math.Min(i - 1, between.Length - 1)].ToString(), new Look(null, null, false, _color), true);
                        One(c[i], inside, depth + 1);
                    }
                    to.Add(Xml($"<m:d><m:dPr><m:begChr m:val=\"{XmlText.Attr(open)}\"/><m:endChr m:val=\"{XmlText.Attr(close)}\"/></m:dPr><m:e>{Join(inside)}</m:e></m:d>"));
                    break;
                }
                case "math:mtable": to.Add(Xml(Table(e, depth))); break;
                case "math:menclose":
                {
                    var how = (e["notation"] ?? "longdiv").Split(' ', StringSplitOptions.RemoveEmptyEntries);
                    if (how.Contains("radical")) goto case "math:msqrt";
                    var box = how.Contains("box") || how.Contains("roundedbox") || how.Contains("circle");
                    string Hide(string side, string name) => box || how.Contains(side) ? "" : $"<m:{name} m:val=\"1\"/>";
                    string Strike(string which, string name) => how.Contains(which) ? $"<m:{name} m:val=\"1\"/>" : "";
                    to.Add(Xml($"<m:borderBox><m:borderBoxPr>{Hide("top", "hideTop")}{Hide("bottom", "hideBot")}{Hide("left", "hideLeft")}{Hide("right", "hideRight")}{Strike("horizontalstrike", "strikeH")}{Strike("verticalstrike", "strikeV")}"
                        + $"{Strike("updiagonalstrike", "strikeBLTR")}{Strike("downdiagonalstrike", "strikeTLBR")}</m:borderBoxPr><m:e>{Row(c, depth)}</m:e></m:borderBox>"));
                    break;
                }
                case "math:mphantom": to.Add(Xml($"<m:phant><m:phantPr><m:show m:val=\"0\"/></m:phantPr><m:e>{Row(c, depth)}</m:e></m:phant>")); break;
                case "math:annotation" or "math:annotation-xml" or "math:none" or "math:mprescripts" or "math:maligngroup" or "math:malignmark": break;
                default:
                    if (c.Count > 0) Add(c, 0, c.Count, to, depth);
                    else if (e.Text.Trim().Length > 0) Letters(to, e.Text.Trim(), new Look(null, null, true, _color), false);
                    break;
            }
        }

        private static void Letters(List<Piece> to, string text, Look look, bool neutral)
        {
            if (text.Length > 0) to.Add(new Piece(text, look, neutral, true));
        }

        private Look Variant(XElem e, bool word) => e["mathvariant"] switch
        {
            "normal" => new("p", null, false, _color), "bold" => new("b", null, false, _color), "italic" => new(null, null, false, _color), "bold-italic" => new("bi", null, false, _color),
            "double-struck" => new("p", "double-struck", false, _color), "script" => new("p", "script", false, _color), "bold-script" => new("b", "script", false, _color), "fraktur" => new("p", "fraktur", false, _color),
            "bold-fraktur" => new("b", "fraktur", false, _color), "sans-serif" => new("p", "sans-serif", false, _color), "bold-sans-serif" => new("b", "sans-serif", false, _color), "sans-serif-italic" => new(null, "sans-serif", false, _color),
            "sans-serif-bold-italic" => new("bi", "sans-serif", false, _color), "monospace" => new("p", "monospace", false, _color), _ => new(word ? "p" : null, null, false, _color),
        };

        private string Limit(XElem e, int depth)
        {
            var over = e.Name == "math:mover";
            string inside = Of(e.Children.ElementAtOrDefault(0), depth), limit = Of(e.Children.ElementAtOrDefault(1), depth);
            if (e.Children.ElementAtOrDefault(1) is { } mark && Sign(mark) is { Length: > 0 } s)
            {
                if (s is "⏞" or "⏟" or "⏜" or "⏝") return $"<m:groupChr><m:groupChrPr><m:chr m:val=\"{s}\"/><m:pos m:val=\"{(over ? "top" : "bot")}\"/>{(over ? "<m:vertJc m:val=\"bot\"/>" : "")}</m:groupChrPr><m:e>{inside}</m:e></m:groupChr>";
                if (s is "¯" or "‾" or "_" or "\u0332" or "−" && (!over || mark.Bool("stretchy") == true)) return $"<m:bar><m:barPr><m:pos m:val=\"{(over ? "top" : "bot")}\"/></m:barPr><m:e>{inside}</m:e></m:bar>";
                if (over && Array.Find(Accents, a => a.Operator == s).Mark is { } known && (e.Bool("accent") != false)) return $"<m:acc><m:accPr><m:chr m:val=\"{known}\"/></m:accPr><m:e>{inside}</m:e></m:acc>";
            }
            return over ? $"<m:limUpp><m:e>{inside}</m:e><m:lim>{limit}</m:lim></m:limUpp>" : $"<m:limLow><m:e>{inside}</m:e><m:lim>{limit}</m:lim></m:limLow>";
        }

        private string Scripts(IReadOnlyList<XElem> c, int depth)
        {
            var before = c.ToList().FindIndex(x => x.Name == "math:mprescripts");
            var after = (before < 0 ? c : [.. c.Take(before)]).Skip(1).Select(x => Of(x, depth)).ToList();
            var front = before < 0 ? [] : c.Skip(before + 1).Select(x => Of(x, depth)).ToList();
            var xml = Of(c.ElementAtOrDefault(0), depth);
            for (var i = 0; i < after.Count; i += 2) xml = $"<m:sSubSup><m:e>{xml}</m:e><m:sub>{after[i]}</m:sub><m:sup>{after.ElementAtOrDefault(i + 1)}</m:sup></m:sSubSup>";
            for (var i = 0; i < front.Count; i += 2) xml = $"<m:sPre><m:sub>{front[i]}</m:sub><m:sup>{front.ElementAtOrDefault(i + 1)}</m:sup><m:e>{xml}</m:e></m:sPre>";
            return xml;
        }

        private string Table(XElem e, int depth)
        {
            var rows = e.Children.Where(r => r.Name is "math:mtr" or "math:mlabeledtr").Select(r => r.Children.Where(d => d.Name == "math:mtd").ToList()).ToList();
            // equations one below another, set at their marks
            if (e["columnspacing"] is "0em" or "0" or "0pt")
                return $"<m:eqArr>{string.Concat(rows.Select(r => $"<m:e>{string.Join("<m:r><m:t>&amp;</m:t></m:r>", r.Select(d => Row(d.Children, depth)))}</m:e>"))}</m:eqArr>";
            var columns = Math.Clamp(rows.Count == 0 ? 1 : rows.Max(r => r.Count), 1, 64);
            var align = (e["columnalign"] ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries);
            var first = rows.FirstOrDefault() ?? [];
            var sb = new StringBuilder("<m:m><m:mPr><m:mcs>");
            for (var i = 0; i < columns; i++)
            {
                var a = first.ElementAtOrDefault(i)?["columnalign"] ?? (align.Length == 0 ? "center" : align[Math.Min(i, align.Length - 1)]);
                sb.Append($"<m:mc><m:mcPr><m:count m:val=\"1\"/><m:mcJc m:val=\"{(a is "left" or "right" ? a : "center")}\"/></m:mcPr></m:mc>");
            }
            sb.Append("</m:mcs></m:mPr>");
            foreach (var r in rows)
            {
                sb.Append("<m:mr>");
                for (var i = 0; i < columns; i++) sb.Append("<m:e>").Append(i < r.Count ? Row(r[i].Children, depth) : "").Append("</m:e>");
                sb.Append("</m:mr>");
            }
            return sb.Append("</m:m>").ToString();
        }
    }

    // ───────────── m:oMath → MathML ─────────────

    /// <summary>content.xml of a formula object for an m:oMath.</summary>
    public static string ToMathMl(XElem omath, bool display) => $"<math xmlns=\"{Namespaces.OpenDocument["math"]}\"{(display ? " display=\"block\"" : "")}>{Inside(omath, 0)}</math>";

    private static string Inside(XElem? e, int depth)
    {
        if (e is null) return "";
        if (depth > MaxDepth) throw new InvalidDataException("An equation is nested too deep.");
        var sb = new StringBuilder();
        foreach (var c in e.Children) sb.Append(Element(c, depth + 1));
        return sb.ToString();
    }

    /// <summary>One element, as MathML wants it for the parts of a fraction, a script…</summary>
    private static string One(XElem? e, int depth)
    {
        var inside = Inside(e, depth);
        return $"<mrow>{inside}</mrow>";
    }

    private static string Mo(string s, string more = "") => $"<mo{more}>{XmlText.Content(s)}</mo>";

    private static bool On(XElem? pr, string name) => pr?.Child(name) is { } c && (XElem.ParseBool(c["m:val"]) ?? true);

    private static string Element(XElem e, int depth)
    {
        string E(string name) => One(e.Child(name), depth);
        switch (e.Name)
        {
            case "m:r": return Run(e);
            case "m:f":
            {
                var type = e.Path("m:fPr", "m:type")?["m:val"];
                if (type == "lin") return $"<mrow>{E("m:num")}<mo>/</mo>{E("m:den")}</mrow>";
                return $"<mfrac{(type == "noBar" ? " linethickness=\"0\"" : type == "skw" ? " bevelled=\"true\"" : "")}>{E("m:num")}{E("m:den")}</mfrac>";
            }
            case "m:rad": return On(e.Child("m:radPr"), "m:degHide") || (e.Child("m:deg")?.Children.Count ?? 0) == 0 ? $"<msqrt>{Inside(e.Child("m:e"), depth)}</msqrt>" : $"<mroot>{E("m:e")}{E("m:deg")}</mroot>";
            case "m:sSub": return $"<msub>{E("m:e")}{E("m:sub")}</msub>";
            case "m:sSup": return $"<msup>{E("m:e")}{E("m:sup")}</msup>";
            case "m:sSubSup": return $"<msubsup>{E("m:e")}{E("m:sub")}{E("m:sup")}</msubsup>";
            case "m:sPre": return $"<mmultiscripts>{E("m:e")}<mprescripts/>{E("m:sub")}{E("m:sup")}</mmultiscripts>";
            case "m:nary":
            {
                var pr = e.Child("m:naryPr");
                var sign = pr?.Child("m:chr") is { } chr ? chr["m:val"] ?? "" : "∫";
                var under = (pr?.Child("m:limLoc")?["m:val"] ?? (sign is ['∫' or '∬' or '∭' or '∮' or '∯' or '∰', ..] ? "subSup" : "undOvr")) == "undOvr";
                bool sub = !On(pr, "m:subHide") && e.Child("m:sub") is { Children.Count: > 0 }, sup = !On(pr, "m:supHide") && e.Child("m:sup") is { Children.Count: > 0 };
                var mo = Mo(sign, " stretchy=\"false\"");
                var with = (sub, sup, under) switch
                {
                    (true, true, true) => $"<munderover>{mo}{E("m:sub")}{E("m:sup")}</munderover>", (true, true, false) => $"<msubsup>{mo}{E("m:sub")}{E("m:sup")}</msubsup>",
                    (true, false, true) => $"<munder>{mo}{E("m:sub")}</munder>", (true, false, false) => $"<msub>{mo}{E("m:sub")}</msub>",
                    (false, true, true) => $"<mover>{mo}{E("m:sup")}</mover>", (false, true, false) => $"<msup>{mo}{E("m:sup")}</msup>", _ => mo,
                };
                return $"<mrow>{with}{E("m:e")}</mrow>";
            }
            case "m:d":
            {
                var pr = e.Child("m:dPr");
                string Char(string name, string usual) => pr?.Child(name) is { } c ? c["m:val"] ?? "" : usual;
                string open = Char("m:begChr", "("), close = Char("m:endChr", ")"), between = Char("m:sepChr", "|");
                var parts = string.Join(between.Length == 0 ? "" : Mo(between), e.ChildrenNamed("m:e").Select(x => One(x, depth)));
                return $"<mrow>{(open.Length == 0 ? "" : Mo(open, " fence=\"true\" form=\"prefix\" stretchy=\"true\""))}{parts}{(close.Length == 0 && open.Length == 0 ? "" : Mo(close, " fence=\"true\" form=\"postfix\" stretchy=\"true\""))}</mrow>";
            }
            case "m:func": return $"<mrow>{E("m:fName")}<mo>\u2061</mo>{E("m:e")}</mrow>";
            case "m:limLow": return $"<munder>{E("m:e")}{E("m:lim")}</munder>";
            case "m:limUpp": return $"<mover accent=\"false\">{E("m:e")}{E("m:lim")}</mover>";
            case "m:acc":
            {
                var mark = e.Path("m:accPr", "m:chr") is { } chr ? chr["m:val"] ?? "" : "\u0302";
                return $"<mover accent=\"true\">{E("m:e")}{Mo(Array.Find(Accents, a => a.Mark == mark).Operator ?? mark)}</mover>";
            }
            case "m:bar":
            {
                var top = e.Path("m:barPr", "m:pos")?["m:val"] == "top";
                return top ? $"<mover>{E("m:e")}{Mo("¯", " stretchy=\"true\"")}</mover>" : $"<munder>{E("m:e")}{Mo("_", " stretchy=\"true\"")}</munder>";
            }
            case "m:groupChr":
            {
                var pr = e.Child("m:groupChrPr");
                var sign = Mo(pr?.Child("m:chr") is { } chr ? chr["m:val"] ?? "" : "⏟", " stretchy=\"true\"");
                return pr?.Child("m:pos")?["m:val"] == "top" ? $"<mover>{E("m:e")}{sign}</mover>" : $"<munder>{E("m:e")}{sign}</munder>";
            }
            case "m:borderBox":
            {
                var pr = e.Child("m:borderBoxPr");
                var how = new List<string>();
                foreach (var (hide, side) in new[] { ("m:hideTop", "top"), ("m:hideBot", "bottom"), ("m:hideLeft", "left"), ("m:hideRight", "right") })
                    if (!On(pr, hide)) how.Add(side);
                if (how.Count == 4) how = ["box"];
                foreach (var (strike, name) in new[] { ("m:strikeH", "horizontalstrike"), ("m:strikeV", "verticalstrike"), ("m:strikeBLTR", "updiagonalstrike"), ("m:strikeTLBR", "downdiagonalstrike") })
                    if (On(pr, strike)) how.Add(name);
                return $"<menclose notation=\"{string.Join(' ', how)}\">{Inside(e.Child("m:e"), depth)}</menclose>";
            }
            case "m:phant": return e.Path("m:phantPr", "m:show") is { } show && XElem.ParseBool(show["m:val"]) == false ? $"<mphantom>{Inside(e.Child("m:e"), depth)}</mphantom>" : E("m:e");
            case "m:m":
            {
                var align = new List<string>();
                foreach (var mc in e.Path("m:mPr", "m:mcs")?.ChildrenNamed("m:mc") ?? [])
                    for (var i = Math.Clamp(mc.Path("m:mcPr", "m:count")?.Int("m:val") ?? 1, 1, 64); i > 0; i--) align.Add(mc.Path("m:mcPr", "m:mcJc")?["m:val"] is ("left" or "right") and var a ? a : "center");
                return $"<mtable{(align.Exists(a => a != "center") ? $" columnalign=\"{string.Join(' ', align)}\"" : "")}>{string.Concat(e.ChildrenNamed("m:mr").Select(r => $"<mtr>{string.Concat(r.ChildrenNamed("m:e").Select(x => $"<mtd>{Inside(x, depth)}</mtd>"))}</mtr>"))}</mtable>";
            }
            case "m:eqArr":
            {
                // the marks & part a line into columns that are right and left by turns
                var rows = e.ChildrenNamed("m:e").Select(x => Inside(x, depth).Split("<mo>&amp;</mo>")).ToList();
                var sb = new StringBuilder("<mtable columnspacing=\"0em\">");
                foreach (var r in rows)
                {
                    sb.Append("<mtr>");
                    for (var i = 0; i < r.Length; i++) sb.Append($"<mtd columnalign=\"{(r.Length > 1 && i % 2 == 0 ? "right" : "left")}\">{(Balanced(r[i]) ? r[i] : "")}</mtd>");
                    sb.Append("</mtr>");
                }
                return sb.Append("</mtable>").ToString();
            }
            case "m:oMath" or "m:box": return $"<mrow>{Inside(e.Child("m:e") ?? e, depth)}</mrow>";
            // properties, revisions, breaks; what is deleted does not show
            case "w:ins": return Inside(e, depth);
            default: return "";
        }
    }

    /// <summary>A mark inside of a fraction does not part the line it is in.</summary>
    private static bool Balanced(string xml)
    {
        var level = 0;
        for (var i = xml.IndexOf('<'); i >= 0; i = xml.IndexOf('<', i + 1))
        {
            if (xml[i + 1] == '/') level--;
            else if (xml[xml.IndexOf('>', i) - 1] != '/') level++;
            if (level < 0) return false;
        }
        return level == 0;
    }

    private static string Run(XElem r)
    {
        var pr = r.Child("m:rPr");
        var text = string.Concat(r.ChildrenNamed("m:t").Select(t => t.Text));
        if (text.Length == 0) return "";
        var color = OdfUnits.Hex("#" + r.Path("w:rPr", "w:color")?["w:val"]) ?? OdfUnits.Hex("#" + r.Path("a:rPr", "a:solidFill", "a:srgbClr")?["val"]);
        var sb = new StringBuilder();
        if (color is not null and not "000000") sb.Append($"<mstyle mathcolor=\"#{color.ToLowerInvariant()}\">");
        if (On(pr, "m:nor")) sb.Append("<mtext>").Append(XmlText.Content(text)).Append("</mtext>");
        else Tokens(sb, text, pr?.Child("m:sty")?["m:val"], pr?.Child("m:scr")?["m:val"]);
        if (color is not null and not "000000") sb.Append("</mstyle>");
        return sb.ToString();
    }

    private static void Tokens(StringBuilder sb, string text, string? sty, string? scr)
    {
        var upright = sty == "p";
        var variant = (scr, sty) switch
        {
            ("double-struck", _) => "double-struck", ("script", "b" or "bi") => "bold-script", ("script", _) => "script", ("fraktur", "b" or "bi") => "bold-fraktur", ("fraktur", _) => "fraktur",
            ("sans-serif", "b") => "bold-sans-serif", ("sans-serif", "bi") => "sans-serif-bold-italic", ("sans-serif", "p") => "sans-serif", ("sans-serif", _) => "sans-serif-italic", ("monospace", _) => "monospace", (_, "b") => "bold", (_, "bi") => "bold-italic", _ => null,
        };
        var attribute = variant is null ? "" : $" mathvariant=\"{variant}\"";
        for (var i = 0; i < text.Length;)
        {
            var from = i;
            if (char.IsAsciiDigit(text[i]))
            {
                while (i < text.Length && (char.IsAsciiDigit(text[i]) || text[i] is '.' or ',' && i + 1 < text.Length && char.IsAsciiDigit(text[i + 1]))) i++;
                sb.Append($"<mn{attribute}>{text[from..i]}</mn>");
            }
            else if (char.IsLetter(text, i))
            {
                var one = char.IsSurrogatePair(text, i) ? 2 : 1;
                i += one;
                // a word in upright letters is the name of a function
                if (upright && one == 1) while (i < text.Length && char.IsLetter(text[i]) && !char.IsSurrogate(text[i])) i++;
                sb.Append($"<mi{(upright && variant is null && i - from == one ? " mathvariant=\"normal\"" : attribute)}>{XmlText.Content(text[from..i])}</mi>");
            }
            else if (char.IsWhiteSpace(text[i]))
            {
                while (i < text.Length && char.IsWhiteSpace(text[i])) i++;
                sb.Append("<mtext>").Append(text[from..i]).Append("</mtext>");
            }
            else
            {
                i += char.IsSurrogatePair(text, i) ? 2 : 1;
                sb.Append($"<mo{attribute}>{XmlText.Content(text[from..i])}</mo>");
            }
        }
    }

    // ───────────── size ─────────────

    /// <summary>
    /// About how large an equation is, in parts of the size of its letters: programs calculate it anew, but a file has to say something.
    /// </summary>
    public static (double Width, double Above, double Below) Measure(XElem omath)
    {
        double width = 0, above = 0.8, below = 0.25;
        foreach (var c in omath.Children)
        {
            var (w, a, b) = Part(c, 0);
            width += w;
            above = Math.Max(above, a);
            below = Math.Max(below, b);
        }
        return (Math.Max(0.5, width), above, below);

        static (double, double, double) Part(XElem e, int depth)
        {
            (double W, double A, double B) Of(string name, double scale = 1)
            {
                double w = 0, a = 0.7, b = 0.2;
                if (depth < 40)
                    foreach (var c in e.Child(name)?.Children ?? [])
                    {
                        var (cw, ca, cb) = Part(c, depth + 1);
                        w += cw;
                        a = Math.Max(a, ca);
                        b = Math.Max(b, cb);
                    }
                return (w * scale, a * scale, b * scale);
            }
            switch (e.Name)
            {
                case "m:r": return (string.Concat(e.ChildrenNamed("m:t").Select(t => t.Text)).Sum(c => c is '=' or '+' or '−' or '<' or '>' or '≤' or '≥' or '→' ? 1.1 : c is '(' or ')' or ',' or '.' ? 0.35 : 0.52), 0.75, 0.2);
                case "m:f":
                {
                    var (n, d) = (Of("m:num", 0.95), Of("m:den", 0.95));
                    return (Math.Max(n.W, d.W) + 0.2, 0.35 + n.A + n.B, d.A + d.B);
                }
                case "m:sSub" or "m:sSup" or "m:sSubSup" or "m:sPre":
                {
                    var (x, u, l) = (Of("m:e"), Of("m:sup", 0.7), Of("m:sub", 0.7));
                    return (x.W + Math.Max(u.W, l.W), u.W > 0 ? x.A + 0.3 : x.A, l.W > 0 ? x.B + 0.25 : x.B);
                }
                case "m:nary":
                {
                    var (x, u, l) = (Of("m:e"), Of("m:sup", 0.7), Of("m:sub", 0.7));
                    return (x.W + 0.4 + Math.Max(0.9, Math.Max(u.W, l.W)), Math.Max(x.A, 1.1 + u.A), Math.Max(x.B, 0.6 + l.A + l.B));
                }
                case "m:rad": return Of("m:e") is var r ? (r.W + 0.9, r.A + 0.2, r.B) : default;
                case "m:m" or "m:eqArr":
                {
                    var rows = e.Name == "m:m" ? e.ChildrenNamed("m:mr").ToList() : e.ChildrenNamed("m:e").ToList();
                    var wide = rows.Count == 0 ? 1 : rows.Max(x => x.Descendants().Where(t => t.Name == "m:t").Sum(t => t.Text.Length * 0.55) + (e.Name == "m:m" ? x.Children.Count : 0));
                    return (wide, rows.Count * 0.65 + 0.2, rows.Count * 0.65);
                }
                default:
                {
                    double w = e.Name == "m:d" ? 0.8 : 0, a = 0.75, b = 0.2;
                    if (depth < 40)
                        foreach (var c in e.Children)
                        {
                            var (cw, ca, cb) = Part(c, depth + 1);
                            w += cw;
                            a = Math.Max(a, ca);
                            b = Math.Max(b, cb);
                        }
                    return e.Name.EndsWith("Pr", StringComparison.Ordinal) ? default : (w, a, b);
                }
            }
        }
    }
}
