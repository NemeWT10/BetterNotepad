using System.Collections.Immutable;
using System.Globalization;
using System.Text;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Equations;

/// <summary>Writes the model as OMML the way Word does: property elements in schema order, defaults left out.</summary>
public static class OmmlWriter
{
    /// <param name="equation">The equation.</param>
    /// <param name="declareNamespaces">Declare the namespaces on the root: needed when the text stands alone or goes into a part whose prefixes are not known.</param>
    public static string Write(MathEquation equation, bool declareNamespaces = false)
    {
        var sb = new StringBuilder();
        if (equation.Display)
        {
            sb.Append("<m:oMathPara>");
            if (equation.Justification is { } jc) sb.Append("<m:oMathParaPr><m:jc m:val=\"").Append(jc switch { MathJustification.Left => "left", MathJustification.Right => "right", MathJustification.Center => "center", _ => "centerGroup" }).Append("\"/></m:oMathParaPr>");
            sb.Append(equation.Extra);
            for (var i = 0; i < equation.Lines.Length; i++)
            {
                sb.Append("<m:oMath>");
                Row(sb, equation.Lines[i]);
                if (i < equation.Lines.Length - 1) sb.Append("<m:r><m:rPr><m:sty m:val=\"p\"/></m:rPr>").Append(MathTextProps.Default.Raw).Append("<w:br/></m:r>");
                sb.Append("</m:oMath>");
            }
            sb.Append("</m:oMathPara>");
        }
        else
        {
            sb.Append("<m:oMath>");
            foreach (var line in equation.Lines) Row(sb, line);
            sb.Append("</m:oMath>");
        }
        return declareNamespaces ? Declare(sb.ToString()) : sb.ToString();
    }

    /// <summary>The nodes of a row alone, inside an m:oMath.</summary>
    public static string Write(MathRow row, bool declareNamespaces = false) => Write(new MathEquation(row), declareNamespaces);

    /// <summary>Adds xmlns attributes for every known prefix used in the text to its root element.</summary>
    private static string Declare(string xml)
    {
        var used = new SortedSet<string>(StringComparer.Ordinal) { "m", "w" };
        for (var i = 1; i < xml.Length - 1; i++)
        {
            if (xml[i] != ':') continue;
            var s = i;
            while (s > 0 && (char.IsAsciiLetterOrDigit(xml[s - 1]) || xml[s - 1] is '-' or '_')) s--;
            if (s < i && s > 0 && xml[s - 1] is '<' or ' ') used.Add(xml[s..i]);
        }
        var sb = new StringBuilder(xml, xml.Length + 200);
        var at = xml.IndexOf('>');
        foreach (var p in used)
        {
            if (p == "xml" || Namespaces.UriOf(p) is not { } uri) continue;
            var d = $" xmlns:{p}=\"{uri}\"";
            sb.Insert(at, d);
            at += d.Length;
        }
        return sb.ToString();
    }

    private static void Row(StringBuilder sb, MathRow row)
    {
        if (row.ArgSize is { } size) sb.Append("<m:argPr><m:argSz m:val=\"").Append(size.ToString(CultureInfo.InvariantCulture)).Append("\"/></m:argPr>");
        foreach (var n in row.Items) Node(sb, n);
        sb.Append(row.Ctrl);
    }

    private static void Arg(StringBuilder sb, string name, MathRow row)
    {
        if (row.Items.Length == 0 && row.ArgSize is null && row.Ctrl is null)
        {
            sb.Append("<m:").Append(name).Append("/>");
            return;
        }
        sb.Append("<m:").Append(name).Append('>');
        Row(sb, row);
        sb.Append("</m:").Append(name).Append('>');
    }

    private static void Val(StringBuilder sb, string name, string value) => sb.Append("<m:").Append(name).Append(" m:val=\"").Append(XmlText.Attr(value)).Append("\"/>");

    private static void Flag(StringBuilder sb, string name, bool value)
    {
        if (value) Val(sb, name, "1");
    }

    private static void Int(StringBuilder sb, string name, int? value)
    {
        if (value is { } v) Val(sb, name, v.ToString(CultureInfo.InvariantCulture));
    }

    /// <summary>The property element of a structure, left out when there is nothing in it.</summary>
    private static void Pr(StringBuilder sb, string name, MathStructure s, Action<StringBuilder>? own = null)
    {
        var start = sb.Length;
        sb.Append("<m:").Append(name).Append('>');
        var content = sb.Length;
        own?.Invoke(sb);
        sb.Append(s.Extra).Append(s.Ctrl);
        if (sb.Length == content) sb.Length = start;
        else sb.Append("</m:").Append(name).Append('>');
    }

    private static void Node(StringBuilder sb, MathNode node)
    {
        switch (node)
        {
            case MathRun r: Run(sb, r); break;
            case MathRaw raw: sb.Append(raw.Xml); break;
            case MathFraction f:
                sb.Append("<m:f>");
                Pr(sb, "fPr", f, b =>
                {
                    if (f.Kind != FractionKind.Bar) Val(b, "type", f.Kind switch { FractionKind.Skewed => "skw", FractionKind.Linear => "lin", _ => "noBar" });
                });
                Arg(sb, "num", f.Numerator);
                Arg(sb, "den", f.Denominator);
                sb.Append("</m:f>");
                break;
            case MathScript { Kind: ScriptKind.Sub } s:
                sb.Append("<m:sSub>");
                Pr(sb, "sSubPr", s);
                Arg(sb, "e", s.Slots[0]);
                Arg(sb, "sub", s.Slots[1]);
                sb.Append("</m:sSub>");
                break;
            case MathScript { Kind: ScriptKind.Sup } s:
                sb.Append("<m:sSup>");
                Pr(sb, "sSupPr", s);
                Arg(sb, "e", s.Slots[0]);
                Arg(sb, "sup", s.Slots[1]);
                sb.Append("</m:sSup>");
                break;
            case MathScript { Kind: ScriptKind.SubSup } s:
                sb.Append("<m:sSubSup>");
                Pr(sb, "sSubSupPr", s, b => Flag(b, "alnScr", s.AlignScripts));
                Arg(sb, "e", s.Slots[0]);
                Arg(sb, "sub", s.Slots[1]);
                Arg(sb, "sup", s.Slots[2]);
                sb.Append("</m:sSubSup>");
                break;
            case MathScript s:
                sb.Append("<m:sPre>");
                Pr(sb, "sPrePr", s);
                Arg(sb, "sub", s.Slots[0]);
                Arg(sb, "sup", s.Slots[1]);
                Arg(sb, "e", s.Slots[2]);
                sb.Append("</m:sPre>");
                break;
            case MathRadical r:
                sb.Append("<m:rad>");
                Pr(sb, "radPr", r, b => Flag(b, "degHide", r.HideDegree));
                Arg(sb, "deg", r.Degree);
                Arg(sb, "e", r.Content);
                sb.Append("</m:rad>");
                break;
            case MathNary n:
                sb.Append("<m:nary>");
                Pr(sb, "naryPr", n, b =>
                {
                    if (n.Symbol != "∫") Val(b, "chr", n.Symbol);
                    if (n.LimitsUnderOver is { } lim) Val(b, "limLoc", lim ? "undOvr" : "subSup");
                    Flag(b, "grow", n.Grow);
                    Flag(b, "subHide", n.HideSub);
                    Flag(b, "supHide", n.HideSup);
                });
                Arg(sb, "sub", n.Lower);
                Arg(sb, "sup", n.Upper);
                Arg(sb, "e", n.Operand);
                sb.Append("</m:nary>");
                break;
            case MathDelimiter d:
                sb.Append("<m:d>");
                Pr(sb, "dPr", d, b =>
                {
                    if (d.Begin != "(") Val(b, "begChr", d.Begin);
                    if (d.Separator != "|") Val(b, "sepChr", d.Separator);
                    if (d.End != ")") Val(b, "endChr", d.End);
                    if (!d.Grow) Val(b, "grow", "0");
                    if (d.MatchShape) Val(b, "shp", "match");
                });
                foreach (var e in d.Slots) Arg(sb, "e", e);
                sb.Append("</m:d>");
                break;
            case MathFunction f:
                sb.Append("<m:func>");
                Pr(sb, "funcPr", f);
                Arg(sb, "fName", f.Name);
                Arg(sb, "e", f.Argument);
                sb.Append("</m:func>");
                break;
            case MathLimit l:
                sb.Append(l.Upper ? "<m:limUpp>" : "<m:limLow>");
                Pr(sb, l.Upper ? "limUppPr" : "limLowPr", l);
                Arg(sb, "e", l.Base);
                Arg(sb, "lim", l.Limit);
                sb.Append(l.Upper ? "</m:limUpp>" : "</m:limLow>");
                break;
            case MathAccent a:
                sb.Append("<m:acc>");
                Pr(sb, "accPr", a, b =>
                {
                    if (a.Mark != "\u0302") Val(b, "chr", a.Mark);
                });
                Arg(sb, "e", a.Slots[0]);
                sb.Append("</m:acc>");
                break;
            case MathBar b:
                sb.Append("<m:bar>");
                Pr(sb, "barPr", b, x =>
                {
                    if (b.Top) Val(x, "pos", "top");
                });
                Arg(sb, "e", b.Slots[0]);
                sb.Append("</m:bar>");
                break;
            case MathGroupCharacter g:
                sb.Append("<m:groupChr>");
                Pr(sb, "groupChrPr", g, b =>
                {
                    if (g.Mark != "⏟") Val(b, "chr", g.Mark);
                    if (g.Top) Val(b, "pos", "top");
                    if (!g.JustifyTop) Val(b, "vertJc", "bot");
                    else if (g.Top) Val(b, "vertJc", "top");
                });
                Arg(sb, "e", g.Slots[0]);
                sb.Append("</m:groupChr>");
                break;
            case MathBox x:
                sb.Append("<m:box>");
                Pr(sb, "boxPr", x, b =>
                {
                    Flag(b, "opEmu", x.OperatorEmulator);
                    if (x.NoBreak) Val(b, "noBreak", "1");
                    Flag(b, "diff", x.Differential);
                    if (x.Break) Break(b, x.BreakAlign);
                    Flag(b, "aln", x.Align);
                });
                Arg(sb, "e", x.Slots[0]);
                sb.Append("</m:box>");
                break;
            case MathBorderBox x:
                sb.Append("<m:borderBox>");
                Pr(sb, "borderBoxPr", x, b =>
                {
                    Flag(b, "hideTop", x.HideTop);
                    Flag(b, "hideBot", x.HideBottom);
                    Flag(b, "hideLeft", x.HideLeft);
                    Flag(b, "hideRight", x.HideRight);
                    Flag(b, "strikeH", x.StrikeHorizontal);
                    Flag(b, "strikeV", x.StrikeVertical);
                    Flag(b, "strikeBLTR", x.StrikeRising);
                    Flag(b, "strikeTLBR", x.StrikeFalling);
                });
                Arg(sb, "e", x.Slots[0]);
                sb.Append("</m:borderBox>");
                break;
            case MathPhantom p:
                sb.Append("<m:phant>");
                Pr(sb, "phantPr", p, b =>
                {
                    if (!p.Show) Val(b, "show", "0");
                    Flag(b, "zeroWid", p.ZeroWidth);
                    Flag(b, "zeroAsc", p.ZeroAscent);
                    Flag(b, "zeroDesc", p.ZeroDescent);
                    Flag(b, "transp", p.Transparent);
                });
                Arg(sb, "e", p.Slots[0]);
                sb.Append("</m:phant>");
                break;
            case MathMatrix m: Matrix(sb, m); break;
            case MathArray a:
                sb.Append("<m:eqArr>");
                Pr(sb, "eqArrPr", a, b =>
                {
                    Vertical(b, a.Vertical);
                    Flag(b, "maxDist", a.MaxDistribution);
                    Flag(b, "objDist", a.ObjectDistribution);
                    Int(b, "rSpRule", a.RowRule);
                    Int(b, "rSp", a.RowSpacing);
                });
                foreach (var e in a.Slots) Arg(sb, "e", e);
                sb.Append("</m:eqArr>");
                break;
        }
    }

    private static void Vertical(StringBuilder sb, MathVertical v)
    {
        if (v != MathVertical.Center) Val(sb, "baseJc", v == MathVertical.Top ? "top" : "bot");
    }

    private static void Break(StringBuilder sb, int? align)
    {
        if (align is { } a) sb.Append("<m:brk m:alnAt=\"").Append(a.ToString(CultureInfo.InvariantCulture)).Append("\"/>");
        else sb.Append("<m:brk/>");
    }

    private static void Matrix(StringBuilder sb, MathMatrix m)
    {
        sb.Append("<m:m>");
        Pr(sb, "mPr", m, b =>
        {
            Vertical(b, m.Vertical);
            Flag(b, "plcHide", m.HidePlaceholders);
            Int(b, "rSpRule", m.RowRule);
            Int(b, "cGpRule", m.GapRule);
            Int(b, "rSp", m.RowSpacing);
            Int(b, "cSp", m.MinColumnWidth);
            Int(b, "cGp", m.Gap);
            b.Append("<m:mcs>");
            for (var c = 0; c < m.Columns;)
            {
                var n = 1;
                while (c + n < m.Columns && m.AlignOf(c + n) == m.AlignOf(c)) n++;
                b.Append("<m:mc><m:mcPr>");
                Int(b, "count", n);
                Val(b, "mcJc", m.AlignOf(c) switch { MathAlign.Left => "left", MathAlign.Right => "right", _ => "center" });
                b.Append("</m:mcPr></m:mc>");
                c += n;
            }
            b.Append("</m:mcs>");
        });
        for (var r = 0; r < m.Rows; r++)
        {
            sb.Append("<m:mr>");
            for (var c = 0; c < m.Columns; c++) Arg(sb, "e", r * m.Columns + c < m.Slots.Length ? m.Cell(r, c) : MathRow.Empty);
            sb.Append("</m:mr>");
        }
        sb.Append("</m:m>");
    }

    private static void Run(StringBuilder sb, MathRun r)
    {
        if (r.Text.Length == 0) return;
        sb.Append("<m:r>");
        var s = r.Style;
        if (s != MathRunStyle.Default)
        {
            sb.Append("<m:rPr>");
            Flag(sb, "lit", s.Literal);
            if (s.Normal) Flag(sb, "nor", true);
            else
            {
                if (s.Alphabet != MathAlphabet.Roman)
                {
                    Val(sb, "scr", s.Alphabet switch
                    {
                        MathAlphabet.Script => "script", MathAlphabet.Fraktur => "fraktur", MathAlphabet.DoubleStruck => "double-struck", MathAlphabet.SansSerif => "sans-serif", _ => "monospace",
                    });
                }
                if (s.Face != MathFace.Italic) Val(sb, "sty", s.Face switch { MathFace.Plain => "p", MathFace.Bold => "b", _ => "bi" });
            }
            if (s.Break) Break(sb, s.BreakAlign);
            Flag(sb, "aln", s.Align);
            sb.Append(s.Extra).Append("</m:rPr>");
        }
        sb.Append(r.Props.Raw);
        var text = r.Text;
        for (var i = 0; i < text.Length;)
        {
            var end = text.AsSpan(i).IndexOfAny('\n', '\t');
            end = end < 0 ? text.Length : i + end;
            if (end > i)
            {
                var part = text[i..end];
                sb.Append(char.IsWhiteSpace(part[0]) || char.IsWhiteSpace(part[^1]) ? "<m:t xml:space=\"preserve\">" : "<m:t>").Append(XmlText.Content(part)).Append("</m:t>");
            }
            if (end < text.Length) sb.Append(text[end] == '\n' ? "<w:br/>" : "<w:tab/>");
            i = end + 1;
        }
        sb.Append("</m:r>");
    }

    /// <summary>The control properties Word gives a new structure, taking size and color from the text around.</summary>
    public static string CtrlFor(MathTextProps props)
    {
        var raw = props.Raw ?? MathTextProps.Default.Raw!;
        if (raw.EndsWith("/>", StringComparison.Ordinal)) raw = "<w:rPr></w:rPr>";
        if (!props.Italic)
        {
            // w:i comes right after the fonts and w:b in the schema
            var at = raw.IndexOf('>') + 1;
            foreach (var before in new[] { "<w:rStyle", "<w:rFonts", "<w:b ", "<w:b/", "<w:bCs" })
            {
                var i = raw.IndexOf(before, StringComparison.Ordinal);
                if (i >= 0) at = Math.Max(at, raw.IndexOf('>', i) + 1);
            }
            raw = raw.Insert(at, "<w:i/>");
        }
        return "<m:ctrlPr>" + raw + "</m:ctrlPr>";
    }
}
