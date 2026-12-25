using System.Text;

namespace BetterNotepad.Office.Equations;

/// <summary>Writes equations in the linear format (UnicodeMath): what is copied as text, and what <see cref="LinearParser"/> builds up again.</summary>
public static class LinearWriter
{
    public static string Write(MathEquation e) => string.Join("\n", e.Lines.Select(l => Write(l)));

    public static string Write(MathRow row) => Write(row.Items.AsSpan());

    private static string Write(ReadOnlySpan<MathNode> nodes)
    {
        var sb = new StringBuilder();
        var built = false;
        foreach (var n in nodes)
        {
            var s = n switch { MathRun r => Run(r), MathStructure m => Structure(m), MathRaw { Shown: { } shown } => Write(shown), _ => "" };
            if (s.Length == 0) continue;
            // a space ends the operand of what comes before
            if (built && (s[0] == ' ' || NeedsSpace(sb, s))) sb.Append(' ');
            sb.Append(s);
            built = n is MathStructure;
        }
        return sb.ToString();
    }

    private static bool NeedsSpace(StringBuilder before, string next)
    {
        if (before[^1] == ' ') return false;
        var c = char.ConvertToUtf32(next, 0);
        return MathSymbols.IsOperand(c) || MathSymbols.IsBuildSymbol(c) || MathSymbols.IsNary(c) || c is '^' or '_' or '/' or '"' or '\'' || c < 0x10000 && MathSymbols.Closing((char)c) != '\0' || c is '|' or '‖' || MathLetters.IsCombining(c);
    }

    private static string Run(MathRun r)
    {
        if (r.Style.Normal) return "\"" + r.Text.Replace("\"", "") + "\"";
        if (r.Style == MathRunStyle.Default || r.Style.Face == MathFace.Plain && r.Style.Alphabet == MathAlphabet.Roman)
            return r.Style.Literal ? string.Concat(r.Text.Select(c => char.IsLetterOrDigit(c) ? c.ToString() : "\\" + c)) : r.Text;
        var sb = new StringBuilder();
        foreach (var rune in r.Text.EnumerateRunes()) sb.Append(char.ConvertFromUtf32(MathLetters.Map(rune.Value, r.Style)));
        return sb.ToString();
    }

    /// <summary>A row as an operand: brackets around it unless it is one word or number.</summary>
    private static string Operand(MathRow row, bool always = false)
    {
        var s = Write(row);
        if (always || s.Length == 0) return "(" + s + ")";
        if (row.Items is [MathDelimiter { Slots.Length: 1 } d]) return d is { Begin: "(", End: ")" } ? "(" + s + ")" : s;
        if (row.Items is [MathScript { Kind: not ScriptKind.Pre } sc] && Simple(sc.Base)) return "(" + s + ")";
        return Simple(row) ? s : "(" + s + ")";
    }

    private static bool Simple(MathRow row)
    {
        if (row.Items is not [MathRun { Style.Literal: false } r]) return false;
        if (r.Style.Normal) return true;
        foreach (var rune in r.Text.EnumerateRunes())
            if (!MathSymbols.IsOperand(rune.Value) || MathLetters.IsCombining(rune.Value)) return false;
        return !MathSymbols.IsFunction(r.Text);
    }

    /// <summary>The base of a script: a single letter or a number needs no brackets.</summary>
    private static string Base(MathRow row)
    {
        if (row.IsEmpty) return "〖〗";
        var single = row.Items is [MathRun r] && (r.Length == 1 || r.Length == 2 && char.IsHighSurrogate(r.Text[0]) || r.Text.All(char.IsAsciiDigit) || r.Style.Normal || r.Style.Face == MathFace.Plain && r.Text.All(char.IsAsciiLetter));
        if (single && Simple(row)) return Write(row);
        if (row.Items is [MathDelimiter] or [MathGroupCharacter]) return Write(row);
        return "〖" + Write(row) + "〗";
    }

    private static string Structure(MathStructure s)
    {
        switch (s)
        {
            case MathFraction f:
                return Operand(f.Numerator) + f.Kind switch { FractionKind.Bar => "/", FractionKind.NoBar => "¦", FractionKind.Skewed => "⁄", _ => "∕" } + Operand(f.Denominator);
            case MathScript { Kind: ScriptKind.Pre } p: return "〖〗_" + Operand(p.Slots[0]) + "^" + Operand(p.Slots[1]) + " " + Write(p.Slots[2]);
            case MathScript p:
                return Base(p.Base) + (p.Subscript is { } sub ? "_" + Operand(sub) : "") + (p.Superscript is { } sup ? "^" + Operand(sup) : "");
            case MathRadical r: return r.HideDegree ? "√" + Operand(r.Content) : "√(" + Write(r.Degree) + "&" + Write(r.Content) + ")";
            case MathNary n:
            {
                var under = n.LimitsUnderOver ?? !MathSymbols.IsIntegral(n.Symbol.Length > 0 ? char.ConvertToUtf32(n.Symbol, 0) : 0);
                var integral = n.Symbol.Length > 0 && MathSymbols.IsIntegral(char.ConvertToUtf32(n.Symbol, 0));
                var (lo, hi) = under && integral ? ("┬", "┴") : ("_", "^");
                return n.Symbol + (n.HideSub ? "" : lo + Operand(n.Lower)) + (n.HideSup ? "" : hi + Operand(n.Upper)) + "▒" + (Simple(n.Operand) ? Write(n.Operand) : "〖" + Write(n.Operand) + "〗");
            }
            case MathDelimiter d:
            {
                string open = d.Begin.Length == 0 ? "├" : d.Begin, close = d.End.Length == 0 ? "┤" : d.End;
                if (d.Begin.Length == 0 && d.End.Length == 0) (open, close) = ("〖", "〗");
                else if (d.Begin.Length > 0 && MathSymbols.Closing(d.Begin[0]) == '\0' && !(d.Begin == d.End && d.Begin is "|" or "‖")) open = "├" + d.Begin;
                if (d.End.Length > 0 && !MathSymbols.IsClosing(d.End[0]) && !(d.Begin == d.End && d.Begin is "|" or "‖")) close = "┤" + d.End;
                return open + string.Join("│", d.Slots.Select(Write)) + close;
            }
            case MathFunction f: return Write(f.Name) + "\u2061" + (Simple(f.Argument) || f.Argument.Items is [MathDelimiter] ? Write(f.Argument) : "〖" + Write(f.Argument) + "〗");
            case MathLimit l:
                if (l.Base.Items is [MathGroupCharacter brace] && brace.Top == l.Upper) return Structure(brace) + (l.Upper ? "^" : "_") + Operand(l.Limit);
                return Base(l.Base) + (l.Upper ? "┴" : "┬") + Operand(l.Limit);
            case MathAccent a: return (Simple(a.Slots[0]) && a.Slots[0].Length == 1 ? Write(a.Slots[0]) : "(" + Write(a.Slots[0]) + ")") + a.Mark;
            case MathBar b: return (b.Top ? "¯" : "▁") + Operand(b.Slots[0], true);
            case MathGroupCharacter g:
                return g.Mark.Length > 0 && g.Mark[0] is '⏞' or '⏟' or '⏜' or '⏝' or '⏠' or '⏡' or '⎴' or '⎵' ? g.Mark + Operand(g.Slots[0], true) : g.Mark + (g.JustifyTop ? "┬" : "┴") + Operand(g.Slots[0]);
            case MathBox b: return "□" + Operand(b.Slots[0], true);
            case MathBorderBox b: return "▭" + Operand(b.Slots[0], true);
            case MathPhantom p:
                return p switch
                {
                    { Show: false, ZeroWidth: true } => "⇳", { Show: false, ZeroAscent: true } => "⬄", { Show: false } => "⟡", { ZeroAscent: true, ZeroDescent: true } => "⬍", { ZeroAscent: true } => "⬆",
                    { ZeroDescent: true } => "⬇", { ZeroWidth: true } => "⬌", _ => "□",
                } + Operand(p.Slots[0], true);
            case MathMatrix m:
                return "■(" + string.Join("@", Enumerable.Range(0, m.Rows).Select(r => string.Join("&", Enumerable.Range(0, m.Columns).Select(c => Write(m.Cell(r, c)))))) + ")";
            case MathArray a: return "█(" + string.Join("@", a.Slots.Select(Write)) + ")";
            default: return "";
        }
    }
}
