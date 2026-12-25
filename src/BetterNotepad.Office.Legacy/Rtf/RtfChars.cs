using System.Text;
using BetterNotepad.Office.Legacy.Word;
using BetterNotepad.Office.Rtf;

namespace BetterNotepad.Office.Legacy.Rtf;

/// <summary>Character formatting: control words into numbers, numbers into the difference from a style as w:rPr.</summary>
internal sealed class RtfChars(RtfTables tables, RtfStore store)
{
    public static readonly string[] Underlines =
        ["none", "single", "words", "double", "dotted", "dash", "dotDash", "dotDotDash", "thick", "wave", "dottedHeavy", "dashedHeavy", "dashDotHeavy", "dashDotDotHeavy", "wavyHeavy", "dashLong", "wavyDouble", "dashLongHeavy"];

    private static readonly string[] Emphases = ["none", "dot", "comma", "circle", "underDot"];

    private static readonly string[] Effects = ["none", "lights", "blinkBackground", "sparkle", "antsBlack", "antsRed", "shimmer"];

    /// <summary>The script the font that follows is meant for (\loch, \hich, \dbch, \rtlch…).</summary>
    public enum Scope { None, Low, High, Asia, Complex }

    /// <summary>False: not a word of characters.</summary>
    public bool Word(RtfState s, RtfScanner t)
    {
        int n = t.Number, on = t.On ? 1 : 0;
        switch (t.Word)
        {
            case "plain": s.Plain(); return true;
            case "loch": s.Scope = Scope.Low; return true;
            case "hich": s.Scope = Scope.High; return true;
            case "dbch": s.Scope = Scope.Asia; return true;
            case "rtlch": s.Scope = Scope.Complex; return true;
            case "ltrch":
                s.Scope = Scope.None;
                s.Set(Ch.Rtl, 0);
                return true;
            case "fcs": s.Set(Ch.Rtl, n); return true;
            case "f":
                // the font of what follows; which letters it is for is said before it
                s.Set(s.Scope switch { Scope.High => Ch.FontHigh, Scope.Asia => Ch.FontAsia, Scope.Complex => Ch.FontCs, _ => Ch.Font }, n + 1);
                if (s.Scope == Scope.None) s.Set(Ch.FontHigh, 0);
                s.TextFont = n;
                return true;
            case "af":
                s.Set(s.Scope switch { Scope.Low => Ch.Font, Scope.High => Ch.FontHigh, Scope.Asia => Ch.FontAsia, _ => Ch.FontCs }, n + 1);
                return true;
            case "b": s.Set(Ch.Bold, on); return true;
            case "ab": s.Set(Ch.BoldCs, on); return true;
            case "i": s.Set(Ch.Italic, on); return true;
            case "ai": s.Set(Ch.ItalicCs, on); return true;
            case "fs": s.Set(Ch.Size, n is > 0 and <= 3276 ? n : 24); return true;
            case "afs": s.Set(Ch.SizeCs, n is > 0 and <= 3276 ? n : 24); return true;
            case "caps": s.Set(Ch.Caps, on); return true;
            case "scaps": s.Set(Ch.SmallCaps, on); return true;
            case "strike": s.Set(Ch.Strike, on); return true;
            case "striked": s.Set(Ch.DoubleStrike, on); return true;
            case "outl": s.Set(Ch.Outline, on); return true;
            case "shad": s.Set(Ch.Shadow, on); return true;
            case "embo": s.Set(Ch.Emboss, on); return true;
            case "impr": s.Set(Ch.Imprint, on); return true;
            case "noproof": s.Set(Ch.NoProof, on); return true;
            case "v": s.Set(Ch.Hidden, on); return true;
            case "webhidden": s.Set(Ch.WebHidden, on); return true;
            case "cf": s.Set(Ch.Color, n); return true;
            case "expndtw": s.Set(Ch.Spacing, n); return true;
            case "expnd": s.Set(Ch.Spacing, n * 5); return true;
            case "charscalex": s.Set(Ch.Scale, n is > 0 and <= 600 and not 100 ? n : 0); return true;
            case "kerning": s.Set(Ch.Kern, Math.Clamp(n, 0, 3276)); return true;
            case "up": s.Set(Ch.Position, t.HasNumber ? n : 6); return true;
            case "dn": s.Set(Ch.Position, -(t.HasNumber ? n : 6)); return true;
            case "super": s.Set(Ch.Vertical, on); return true;
            case "sub": s.Set(Ch.Vertical, on * 2); return true;
            case "nosupersub": s.Set(Ch.Vertical, 0); return true;
            case "highlight": s.Set(Ch.Highlight, n); return true;
            case "ulc": s.Set(Ch.UnderlineColor, n); return true;
            case "cs": s.Set(Ch.Style, n + 1); return true;
            case "lang": s.Set(Ch.Language, n); return true;
            case "langnp": s.Set(Ch.Language, n); return true;
            case "langfe" or "langfenp": s.Set(Ch.LanguageAsia, n); return true;
            case "alang": s.Set(Ch.LanguageCs, n); return true;
            case "accnone": s.Set(Ch.Emphasis, 0); return true;
            case "accdot": s.Set(Ch.Emphasis, on); return true;
            case "acccomma": s.Set(Ch.Emphasis, on * 2); return true;
            case "acccircle": s.Set(Ch.Emphasis, on * 3); return true;
            case "accunderdot": s.Set(Ch.Emphasis, on * 4); return true;
            case "animtext": s.Set(Ch.Effect, Math.Clamp(n, 0, 6)); return true;
            case "chbrdr": s.StartBorder(RtfBorderPlace.Character); return true;
            case "chcbpat": Shade(s, x => x with { Back = n }); return true;
            case "chcfpat": Shade(s, x => x with { Front = n }); return true;
            case "chshdng": Shade(s, x => x with { Percent = n }); return true;
            case "cb": Shade(s, x => x with { Back = n }); return true;
            case "revised": s.Set(Ch.Inserted, on); return true;
            case "revauth": s.Set(Ch.InsertedBy, n + 1); return true;
            case "revdttm": s.Set(Ch.InsertedAt, n); return true;
            case "deleted": s.Set(Ch.Deleted, on); return true;
            case "revauthdel": s.Set(Ch.DeletedBy, n + 1); return true;
            case "revdttmdel": s.Set(Ch.DeletedAt, n); return true;
            case "ulnone": s.Set(Ch.Underline, 0); return true;
        }
        var line = t.Word switch
        {
            "ul" => 1, "ulw" => 2, "uldb" => 3, "uld" => 4, "uldash" => 5, "uldashd" => 6, "uldashdd" => 7, "ulth" => 8, "ulwave" => 9, "ulthd" => 10, "ulthdash" => 11, "ulthdashd" => 12, "ulthdashdd" => 13,
            "ulhwave" => 14, "ulldash" => 15, "ululdbwave" => 16, "ulthldash" => 17, _ => 0,
        };
        if (line > 0)
        {
            s.Set(Ch.Underline, on * line);
            return true;
        }
        if (RtfTables.Pattern(t.Word, "chbg") is { } pattern)
        {
            Shade(s, x => x with { Pattern = pattern });
            return true;
        }
        return false;
    }

    private void Shade(RtfState s, Func<RtfShade, RtfShade> change) => s.Set(Ch.Shade, store.Add(change(store.Value<RtfShade>(s.C[(int)Ch.Shade]))));

    // ───────────── writing ─────────────

    /// <summary>What differs from the formatting underneath, in the order the format asks for. Revisions are not part of it.</summary>
    public string Xml(int[] c, int[] under, string? style = null)
    {
        var sb = new StringBuilder();
        bool Differs(Ch p) => c[(int)p] != under[(int)p];
        int V(Ch p) => c[(int)p];
        void Flag(Ch p, string name)
        {
            if (Differs(p)) sb.Append("<w:").Append(name).Append(V(p) != 0 ? "/>" : " w:val=\"0\"/>");
        }
        void Number(Ch p, string name, int otherwise = 0)
        {
            if (Differs(p)) sb.Append("<w:").Append(name).Append(" w:val=\"").Append(V(p) == 0 ? otherwise : V(p)).Append("\"/>");
        }
        if (style is not null) sb.Append("<w:rStyle w:val=\"").Append(style).Append("\"/>");
        Fonts(sb, c, under);
        Flag(Ch.Bold, "b");
        Flag(Ch.BoldCs, "bCs");
        Flag(Ch.Italic, "i");
        Flag(Ch.ItalicCs, "iCs");
        Flag(Ch.Caps, "caps");
        Flag(Ch.SmallCaps, "smallCaps");
        Flag(Ch.Strike, "strike");
        Flag(Ch.DoubleStrike, "dstrike");
        Flag(Ch.Outline, "outline");
        Flag(Ch.Shadow, "shadow");
        Flag(Ch.Emboss, "emboss");
        Flag(Ch.Imprint, "imprint");
        Flag(Ch.NoProof, "noProof");
        Flag(Ch.Hidden, "vanish");
        Flag(Ch.WebHidden, "webHidden");
        if (Differs(Ch.Color)) sb.Append(tables.ColorXml("color", V(Ch.Color)));
        Number(Ch.Spacing, "spacing");
        Number(Ch.Scale, "w", 100);
        Number(Ch.Kern, "kern");
        Number(Ch.Position, "position");
        Number(Ch.Size, "sz", 24);
        Number(Ch.SizeCs, "szCs", 24);
        if (Differs(Ch.Highlight)) sb.Append("<w:highlight w:val=\"").Append(tables.Highlight(V(Ch.Highlight))).Append("\"/>");
        if (Differs(Ch.Underline) || Differs(Ch.UnderlineColor))
            sb.Append("<w:u w:val=\"").Append(Underlines[V(Ch.Underline)]).Append('"').Append(V(Ch.UnderlineColor) > 0 && tables.Rgb(V(Ch.UnderlineColor)) is { } line ? $" w:color=\"{line}\"" : "").Append("/>");
        if (Differs(Ch.Effect)) sb.Append("<w:effect w:val=\"").Append(Effects[V(Ch.Effect)]).Append("\"/>");
        if (Differs(Ch.Border)) sb.Append(V(Ch.Border) == 0 ? "<w:bdr w:val=\"nil\"/>" : tables.BorderXml("bdr", store.Value<RtfBorder>(V(Ch.Border))));
        // the highlight pen leaves a \cb beside it in some programs: one background is enough
        if (Differs(Ch.Shade)) sb.Append(tables.ShadeXml(store.Value<RtfShade>(V(Ch.Shade))));
        if (Differs(Ch.Vertical)) sb.Append("<w:vertAlign w:val=\"").Append(V(Ch.Vertical) switch { 1 => "superscript", 2 => "subscript", _ => "baseline" }).Append("\"/>");
        Flag(Ch.Rtl, "rtl");
        if (Differs(Ch.Emphasis)) sb.Append("<w:em w:val=\"").Append(Emphases[V(Ch.Emphasis)]).Append("\"/>");
        Languages(sb, c, under);
        return sb.ToString();
    }

    private void Fonts(StringBuilder sb, int[] c, int[] under)
    {
        var start = sb.Length;
        void Font(Ch p, string script, int number)
        {
            if (tables.FontName(number) is { } name) sb.Append(" w:").Append(script).Append("=\"").Append(DocLook.Attr(name)).Append('"');
        }
        int main = c[(int)Ch.Font], before = under[(int)Ch.Font], high = c[(int)Ch.FontHigh], highBefore = under[(int)Ch.FontHigh];
        if (main != before) Font(Ch.Font, "ascii", main);
        if ((high == 0 ? main : high) != (highBefore == 0 ? before : highBefore)) Font(Ch.FontHigh, "hAnsi", high == 0 ? main : high);
        if (c[(int)Ch.FontAsia] != under[(int)Ch.FontAsia] && c[(int)Ch.FontAsia] > 0) Font(Ch.FontAsia, "eastAsia", c[(int)Ch.FontAsia]);
        // programs that do not tell scripts apart mean one font for all of them
        var complex = c[(int)Ch.FontCs] == 0 ? main : c[(int)Ch.FontCs];
        if (complex != (under[(int)Ch.FontCs] == 0 ? before : under[(int)Ch.FontCs])) Font(Ch.FontCs, "cs", complex);
        if (sb.Length == start) return;
        sb.Insert(start, "<w:rFonts").Append("/>");
    }

    private static void Languages(StringBuilder sb, int[] c, int[] under)
    {
        var start = sb.Length;
        foreach (var (p, name) in (ReadOnlySpan<(Ch, string)>)[(Ch.Language, "val"), (Ch.LanguageAsia, "eastAsia"), (Ch.LanguageCs, "bidi")])
            if (c[(int)p] != under[(int)p] && c[(int)p] != 0)
            {
                // 1024 = "do not check"
                if (DocLook.Language(c[(int)p]) is { } language) sb.Append(" w:").Append(name).Append("=\"").Append(language).Append('"');
            }
        if (sb.Length == start) return;
        sb.Insert(start, "<w:lang").Append("/>");
    }
}
