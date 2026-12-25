using System.Text;
using BetterNotepad.Office.Rtf;

namespace BetterNotepad.Office.Legacy.Rtf;

/// <summary>Paragraph formatting: control words into numbers, numbers into the difference from a style as the inside of w:pPr.</summary>
internal sealed class RtfParas(RtfTables tables, RtfStore store)
{
    private string _tabKind = "left";
    private string? _tabLeader;

    /// <summary>False: not a word of paragraphs.</summary>
    public bool Word(RtfState s, RtfScanner t)
    {
        int n = t.Number, on = t.On ? 1 : 0;
        switch (t.Word)
        {
            case "pard": s.Pard(); return true;
            case "s": s.Set(Pa.Style, n + 1); return true;
            case "ql": s.Set(Pa.Align, 0); return true;
            case "qc": s.Set(Pa.Align, 1); return true;
            case "qr": s.Set(Pa.Align, 2); return true;
            case "qj": s.Set(Pa.Align, 3); return true;
            case "qd" or "qt" or "qk": s.Set(Pa.Align, 4); return true;
            // the newer words count from the side a line begins at; they come behind the older ones
            case "li" or "lin": s.Set(Pa.Left, n); return true;
            case "ri" or "rin": s.Set(Pa.Right, n); return true;
            case "fi": s.Set(Pa.First, n); return true;
            case "culi": s.Set(Pa.CharLeft, n); return true;
            case "curi": s.Set(Pa.CharRight, n); return true;
            case "cufi": s.Set(Pa.CharFirst, n); return true;
            case "sb": s.Set(Pa.Before, Math.Clamp(n, 0, 31680)); return true;
            case "sa": s.Set(Pa.After, Math.Clamp(n, 0, 31680)); return true;
            case "lisb": s.Set(Pa.LinesBefore, n); return true;
            case "lisa": s.Set(Pa.LinesAfter, n); return true;
            case "sbauto": s.Set(Pa.AutoBefore, on); return true;
            case "saauto": s.Set(Pa.AutoAfter, on); return true;
            case "sl": s.Set(Pa.Line, n == 1000 ? 0 : n); return true;
            case "slmult": s.Set(Pa.LineMultiple, on); return true;
            case "keep": s.Set(Pa.KeepLines, on); return true;
            case "keepn": s.Set(Pa.KeepNext, on); return true;
            case "pagebb": s.Set(Pa.PageBefore, on); return true;
            case "widctlpar": s.Set(Pa.Widow, t.On ? 1 : 2); return true;
            case "nowidctlpar": s.Set(Pa.Widow, 2); return true;
            case "hyphpar": s.Set(Pa.NoHyphens, 1 - on); return true;
            case "contextualspace": s.Set(Pa.Contextual, on); return true;
            case "noline": s.Set(Pa.NoLineNumbers, on); return true;
            case "outlinelevel": s.Set(Pa.Outline, n is >= 0 and < 9 ? n + 1 : 0); return true;
            case "rtlpar": s.Set(Pa.Rtl, 1); return true;
            case "ltrpar": s.Set(Pa.Rtl, 0); return true;
            case "indmirror": s.Set(Pa.Mirror, on); return true;
            case "nosnaplinegrid": s.Set(Pa.NoGrid, on); return true;
            case "faauto": s.Set(Pa.LetterAlign, 0); return true;
            case "fahang": s.Set(Pa.LetterAlign, 1); return true;
            case "facenter": s.Set(Pa.LetterAlign, 2); return true;
            case "faroman": s.Set(Pa.LetterAlign, 3); return true;
            case "favar" or "fafixed": s.Set(Pa.LetterAlign, 4); return true;
            // lists
            case "ls": s.Set(Pa.List, n); return true;
            case "ilvl": s.Set(Pa.Level, Math.Clamp(n, 0, 8)); return true;
            // tables
            case "intbl":
                s.Set(Pa.InTable, 1);
                return true;
            case "itap":
                s.Set(Pa.Depth, Math.Clamp(n, 0, 40));
                if (n > 0) s.Set(Pa.InTable, 1);
                return true;
            case "yts": s.Set(Pa.TableStyle, n + 1); return true;
            // tab stops
            case "tqr": _tabKind = "right"; return true;
            case "tqc": _tabKind = "center"; return true;
            case "tqdec": _tabKind = "decimal"; return true;
            case "tldot": _tabLeader = "dot"; return true;
            case "tlmdot": _tabLeader = "middleDot"; return true;
            case "tlhyph": _tabLeader = "hyphen"; return true;
            case "tlul": _tabLeader = "underscore"; return true;
            case "tlth": _tabLeader = "heavy"; return true;
            case "tleq": _tabLeader = "hyphen"; return true;
            case "tx" or "tb":
                var tabs = store.Get<RtfTabs>(s.P[(int)Pa.Tabs])?.Stops ?? [];
                if (tabs.Length < 100) s.Set(Pa.Tabs, store.Add(RtfTabs.Of(tabs.Where(x => x.Position != n).Append(new RtfTab(n, t.Word == "tb" ? "bar" : _tabKind, _tabLeader)))));
                (_tabKind, _tabLeader) = ("left", null);
                return true;
            // borders
            case "brdrt": s.StartBorder(RtfBorderPlace.Paragraph, (int)Pa.BorderTop); return true;
            case "brdrl": s.StartBorder(RtfBorderPlace.Paragraph, (int)Pa.BorderLeft); return true;
            case "brdrb": s.StartBorder(RtfBorderPlace.Paragraph, (int)Pa.BorderBottom); return true;
            case "brdrr": s.StartBorder(RtfBorderPlace.Paragraph, (int)Pa.BorderRight); return true;
            case "brdrbtw": s.StartBorder(RtfBorderPlace.Paragraph, (int)Pa.BorderBetween); return true;
            case "brdrbar": s.StartBorder(RtfBorderPlace.Paragraph, (int)Pa.BorderBar); return true;
            case "box": s.StartBorder(RtfBorderPlace.Paragraph, 0); return true; // all four
            // background
            case "cbpat": Shade(s, x => x with { Back = n }); return true;
            case "cfpat": Shade(s, x => x with { Front = n }); return true;
            case "shading": Shade(s, x => x with { Percent = n }); return true;
        }
        if (RtfTables.Pattern(t.Word, "bg") is { } pattern)
        {
            Shade(s, x => x with { Pattern = pattern });
            return true;
        }
        return Frame(s, t, n);
    }

    private void Shade(RtfState s, Func<RtfShade, RtfShade> change) => s.Set(Pa.Shade, store.Add(change(store.Value<RtfShade>(s.P[(int)Pa.Shade]))));

    /// <summary>Text frames and dropped capitals.</summary>
    private bool Frame(RtfState s, RtfScanner t, int n)
    {
        var f = store.Value<RtfFrame>(s.P[(int)Pa.Frame]);
        RtfFrame? now = t.Word switch
        {
            "absw" => f with { Width = n }, "absh" => f with { Height = n },
            "phmrg" => f with { HorizontalFrom = "margin" }, "phpg" => f with { HorizontalFrom = "page" }, "phcol" => f with { HorizontalFrom = "text" },
            "pvmrg" => f with { VerticalFrom = "margin" }, "pvpg" => f with { VerticalFrom = "page" }, "pvpara" => f with { VerticalFrom = "text" },
            "posx" or "posnegx" => f with { X = n, AlignX = null }, "posy" or "posnegy" => f with { Y = n, AlignY = null },
            "posxl" => f with { AlignX = "left" }, "posxc" => f with { AlignX = "center" }, "posxr" => f with { AlignX = "right" }, "posxi" => f with { AlignX = "inside" }, "posxo" => f with { AlignX = "outside" },
            "posyt" => f with { AlignY = "top" }, "posyc" => f with { AlignY = "center" }, "posyb" => f with { AlignY = "bottom" }, "posyil" => f with { AlignY = "inline" }, "posyin" => f with { AlignY = "inside" }, "posyout" => f with { AlignY = "outside" },
            "dxfrtext" => f with { GapX = n, GapY = n }, "dfrmtxtx" => f with { GapX = n }, "dfrmtxty" => f with { GapY = n },
            "nowrap" => f with { Wrap = "notBeside" }, "overlay" => f with { Wrap = "none" }, "wraparound" => f with { Wrap = "around" }, "wraptight" => f with { Wrap = "tight" }, "wrapthrough" => f with { Wrap = "through" },
            "wrapdefault" => f with { Wrap = f.Wrap }, "abslock" => f with { Locked = t.On },
            "dropcapli" => f with { DropLines = n }, "dropcapt" => f with { DropKind = n }, _ => null,
        };
        if (now is not { } frame) return false;
        // words that say nothing new ("\wrapdefault", "\nowrap" in front of the rest) make no frame of a paragraph
        s.Set(Pa.Frame, frame == default ? 0 : store.Add(frame));
        return true;
    }

    private static bool IsFrame(RtfFrame f) => f.Width != 0 || f.Height != 0 || f.HorizontalFrom is not null || f.VerticalFrom is not null || f.AlignX is not null || f.AlignY is not null || f.X is not null || f.Y is not null || f.DropLines > 0;

    // ───────────── writing ─────────────

    /// <param name="under">The formatting of the style.</param>
    /// <param name="number">w:numPr, when the paragraph is in a list its style does not put it into.</param>
    public string Xml(int[] p, int[] under, string? style = null, string number = "")
    {
        var sb = new StringBuilder();
        int V(Pa x) => p[(int)x];
        bool Differs(Pa x) => p[(int)x] != under[(int)x];
        void Flag(Pa x, string name)
        {
            if (Differs(x)) sb.Append("<w:").Append(name).Append(V(x) != 0 ? "/>" : " w:val=\"0\"/>");
        }
        if (style is not null) sb.Append("<w:pStyle w:val=\"").Append(style).Append("\"/>");
        Flag(Pa.KeepNext, "keepNext");
        Flag(Pa.KeepLines, "keepLines");
        Flag(Pa.PageBefore, "pageBreakBefore");
        if (Differs(Pa.Frame) && store.Value<RtfFrame>(V(Pa.Frame)) is var frame && IsFrame(frame)) sb.Append(FrameXml(frame));
        if (Differs(Pa.Widow) && V(Pa.Widow) != 0) sb.Append(V(Pa.Widow) == 1 ? "<w:widowControl/>" : "<w:widowControl w:val=\"0\"/>");
        sb.Append(number);
        Flag(Pa.NoLineNumbers, "suppressLineNumbers");
        Borders(sb, p, under);
        if (Differs(Pa.Shade)) sb.Append(tables.ShadeXml(store.Value<RtfShade>(V(Pa.Shade))));
        if (Differs(Pa.Tabs)) Tabs(sb, store.Get<RtfTabs>(V(Pa.Tabs)), store.Get<RtfTabs>(under[(int)Pa.Tabs]));
        Flag(Pa.NoHyphens, "suppressAutoHyphens");
        Flag(Pa.Rtl, "bidi");
        if (Differs(Pa.NoGrid)) sb.Append(V(Pa.NoGrid) != 0 ? "<w:snapToGrid w:val=\"0\"/>" : "<w:snapToGrid/>");
        Spacing(sb, p, under);
        Indents(sb, p, under);
        Flag(Pa.Contextual, "contextualSpacing");
        Flag(Pa.Mirror, "mirrorIndents");
        if (Differs(Pa.Align)) sb.Append("<w:jc w:val=\"").Append(V(Pa.Align) switch { 1 => "center", 2 => "right", 3 => "both", 4 => "distribute", _ => "left" }).Append("\"/>");
        if (Differs(Pa.LetterAlign)) sb.Append("<w:textAlignment w:val=\"").Append(V(Pa.LetterAlign) switch { 1 => "top", 2 => "center", 3 => "baseline", 4 => "bottom", _ => "auto" }).Append("\"/>");
        if (Differs(Pa.Outline)) sb.Append("<w:outlineLvl w:val=\"").Append(V(Pa.Outline) == 0 ? 9 : V(Pa.Outline) - 1).Append("\"/>");
        return sb.ToString();
    }

    private void Borders(StringBuilder sb, int[] p, int[] under)
    {
        var start = sb.Length;
        foreach (var (side, name) in (ReadOnlySpan<(Pa, string)>)[(Pa.BorderTop, "top"), (Pa.BorderLeft, "left"), (Pa.BorderBottom, "bottom"), (Pa.BorderRight, "right"), (Pa.BorderBetween, "between"), (Pa.BorderBar, "bar")])
        {
            if (p[(int)side] == under[(int)side]) continue;
            sb.Append(p[(int)side] == 0 ? $"<w:{name} w:val=\"nil\"/>" : tables.BorderXml(name, store.Value<RtfBorder>(p[(int)side])));
        }
        if (sb.Length == start) return;
        sb.Insert(start, "<w:pBdr>").Append("</w:pBdr>");
    }

    private static void Tabs(StringBuilder sb, RtfTabs? now, RtfTabs? under)
    {
        sb.Append("<w:tabs>");
        foreach (var gone in (under?.Stops ?? []).Where(x => now?.Stops.Any(y => y.Position == x.Position) != true)) sb.Append($"<w:tab w:val=\"clear\" w:pos=\"{gone.Position}\"/>");
        foreach (var x in (now?.Stops ?? []).Where(x => under?.Stops.Contains(x) != true)) sb.Append($"<w:tab w:val=\"{x.Kind}\"{(x.Leader is null ? "" : $" w:leader=\"{x.Leader}\"")} w:pos=\"{x.Position}\"/>");
        sb.Append("</w:tabs>");
    }

    private static void Spacing(StringBuilder sb, int[] p, int[] under)
    {
        var start = sb.Length;
        void Attribute(Pa x, string name)
        {
            if (p[(int)x] != under[(int)x]) sb.Append(" w:").Append(name).Append("=\"").Append(p[(int)x]).Append('"');
        }
        Attribute(Pa.Before, "before");
        Attribute(Pa.LinesBefore, "beforeLines");
        Attribute(Pa.AutoBefore, "beforeAutospacing");
        Attribute(Pa.After, "after");
        Attribute(Pa.LinesAfter, "afterLines");
        Attribute(Pa.AutoAfter, "afterAutospacing");
        int line = p[(int)Pa.Line], multiple = p[(int)Pa.LineMultiple];
        if (line != under[(int)Pa.Line] || line != 0 && multiple != under[(int)Pa.LineMultiple])
        {
            // negative = exactly; without \slmult1 at least
            if (line == 0) sb.Append(" w:line=\"240\" w:lineRule=\"auto\"");
            else sb.Append(" w:line=\"").Append(Math.Abs(line)).Append("\" w:lineRule=\"").Append(line < 0 ? "exact" : multiple != 0 ? "auto" : "atLeast").Append('"');
        }
        if (sb.Length == start) return;
        sb.Insert(start, "<w:spacing").Append("/>");
    }

    private static void Indents(StringBuilder sb, int[] p, int[] under)
    {
        var start = sb.Length;
        void Attribute(Pa x, string name)
        {
            if (p[(int)x] != under[(int)x]) sb.Append(" w:").Append(name).Append("=\"").Append(p[(int)x]).Append('"');
        }
        Attribute(Pa.Left, "left");
        Attribute(Pa.CharLeft, "leftChars");
        Attribute(Pa.Right, "right");
        Attribute(Pa.CharRight, "rightChars");
        int first = p[(int)Pa.First], chars = p[(int)Pa.CharFirst];
        if (first != under[(int)Pa.First]) sb.Append(first < 0 ? $" w:hanging=\"{-first}\"" : $" w:firstLine=\"{first}\"");
        if (chars != under[(int)Pa.CharFirst]) sb.Append(chars < 0 ? $" w:hangingChars=\"{-chars}\"" : $" w:firstLineChars=\"{chars}\"");
        if (sb.Length == start) return;
        sb.Insert(start, "<w:ind").Append("/>");
    }

    private static string FrameXml(RtfFrame f)
    {
        var sb = new StringBuilder("<w:framePr");
        void Attribute(string name, object? value)
        {
            if (value is not null) sb.Append(" w:").Append(name).Append("=\"").Append(value).Append('"');
        }
        if (f.DropLines > 0)
        {
            Attribute("dropCap", f.DropKind == 2 ? "margin" : "drop");
            Attribute("lines", Math.Clamp(f.DropLines, 1, 10));
        }
        if (f.Width > 0) Attribute("w", f.Width);
        if (f.Height != 0)
        {
            Attribute("h", Math.Abs(f.Height));
            Attribute("hRule", f.Height < 0 ? "exact" : "atLeast");
        }
        if (f.GapX > 0) Attribute("hSpace", f.GapX);
        if (f.GapY > 0) Attribute("vSpace", f.GapY);
        Attribute("wrap", f.Wrap ?? "around");
        Attribute("vAnchor", f.VerticalFrom ?? (f.DropLines > 0 ? "text" : "margin"));
        Attribute("hAnchor", f.HorizontalFrom ?? "text");
        Attribute("xAlign", f.AlignX);
        Attribute("yAlign", f.AlignY);
        if (f.AlignX is null) Attribute("x", f.X);
        if (f.AlignY is null) Attribute("y", f.Y);
        if (f.Locked) Attribute("anchorLock", 1);
        return sb.Append("/>").ToString();
    }
}
