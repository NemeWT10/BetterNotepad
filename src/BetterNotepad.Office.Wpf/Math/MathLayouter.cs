using System.Collections.Immutable;
using System.Text;
using System.Windows.Media;
using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Wpf.Fonts;

namespace BetterNotepad.Office.Wpf.Equations;

/// <summary>
/// Lays equations out with the rules of the OpenType MATH table, the way Word does: sizes and shifts come from the font's
/// constants, brackets, roots and operators from its bigger glyph forms.
/// </summary>
internal sealed class MathLayouter(MathFont font, MathSettings settings, double size, Color color)
{
    // the widths of spaces between classes, in em
    private const double Thin = 3.0 / 18, Medium = 4.0 / 18, Thick = 5.0 / 18;

    private int _depth;

    /// <summary>Word sets scripts of scripts a little smaller than the font asks for.</summary>
    private double Em(MathStyle s) => size * s.Level switch { <= 1 => 1, 2 => font.ScriptScale, _ => font.ScriptScriptScale - 0.02 };

    // ───────────── rows ─────────────

    public RowBox Row(MathRow row, MathStyle style, bool inArray = false, bool placeholder = true)
    {
        if (row.ArgSize is { } steps) style = style.Shift(steps);
        var em = Em(style);
        var box = new RowBox { Row = row, Style = style, TextAscent = LineAscent * em, TextDescent = LineDescent * em };
        if (row.IsEmpty)
        {
            if (placeholder)
            {
                var p = new PlaceholderBox(font, em, color);
                box.Placeholder = p;
                box.Width = p.Width;
                box.Ascent = p.Ascent;
                box.Descent = p.Descent;
                box.Stops = [p.Width / 2];
            }
            return box;
        }
        if (++_depth > 200) return box; // nested beyond anything readable
        Collect(box.Atoms, row, style, inArray);
        _depth--;
        Space(box.Atoms, style);
        Place(box);
        return box;
    }

    /// <summary>Ascent and descent of a line of text next to the equation (Cambria's line metrics), in em.</summary>
    public const double LineAscent = 0.95, LineDescent = 0.222;

    private void Collect(List<Atom> atoms, MathRow row, MathStyle style, bool inArray)
    {
        var at = 0;
        foreach (var node in row.Items)
        {
            switch (node)
            {
                case MathRun r: Characters(atoms, r, at, style, inArray); break;
                case MathStructure s:
                {
                    var box = Structure(s, style);
                    var highlight = OmmlReader.CtrlProps(s.Ctrl)?.Highlight;
                    atoms.Add(new Atom
                    {
                        Box = box, Left = box.Left, Right = box.Right, Start = at, Length = 1, Slanted = false, Highlight = highlight,
                        BreakBefore = s is MathBox { Break: true }, AlignAt = s is MathBox { Align: true },
                    });
                    break;
                }
                case MathRaw { Shown: { IsEmpty: false } shown }:
                    atoms.Add(new Atom { Box = Row(shown, style), Left = MathClass.Ordinary, Right = MathClass.Ordinary, Start = at, Length = 1 });
                    break;
                default: atoms.Add(new Atom { Box = new GroupBox(), Start = at, Length = node.Length, IsMark = true }); break;
            }
            at += node.Length;
        }
    }

    private void Characters(List<Atom> atoms, MathRun run, int at, MathStyle style, bool inArray)
    {
        var em = Em(style) * (run.Props.Size is { } own ? own / size : 1);
        var ink = MathPainter.Hex(run.Props.Color) ?? color;
        var text = run.Text;
        MathFont? plain = null;
        if (run.Style.Normal)
        {
            var family = run.Props.Font;
            if (!string.IsNullOrEmpty(family) && family != "Cambria Math" || run.Props.Bold || run.Props.Italic) plain = MathFont.Of(FontLibrary.Get(family is null or "Cambria Math" ? "Cambria" : family, run.Props.Bold, run.Props.Italic));
        }
        for (var i = 0; i < text.Length;)
        {
            var c = char.IsHighSurrogate(text[i]) && i + 1 < text.Length ? char.ConvertToUtf32(text[i], text[i + 1]) : text[i];
            var n = c > 0xFFFF ? 2 : 1;
            var atom = new Atom { Box = null!, Start = at + i, Length = n, CodePoint = c, Highlight = run.Props.Highlight, IsText = run.Style.Normal, BreakBefore = i == 0 && run.Style.Break, AlignAt = i == 0 && run.Style.Align };
            i += n;
            if (inArray && c is '&' or '#' && !run.Style.Literal && !run.Style.Normal)
            {
                atom.Box = new GroupBox();
                atom.IsMark = true;
                atoms.Add(atom);
                continue;
            }
            if (c is '\n' or 0x200B or >= 0x2061 and <= 0x2064 or >= 0xFE00 and <= 0xFE0F)
            {
                atom.Box = new GroupBox();
                atom.IsMark = c != '\n';
                atom.IsSpace = true;
                atom.BreakAfter = c == '\n';
                atoms.Add(atom);
                continue;
            }
            var kind = run.Style.Normal ? MathClass.Ordinary : MathSymbols.ClassOf(c);
            if (kind == MathClass.Mark && atoms.Count > 0 && atoms[^1] is { IsMark: false, IsSpace: false } under && under.Start + under.Length == atom.Start)
            {
                under.Box = Accented(under.Box, c, style, em, ink, false);
                under.Length += n;
                under.Slanted = false;
                continue;
            }
            var (f, g, code) = GlyphFor(c, run.Style, style, plain);
            var box = new GlyphBox(f, g, em, ink) { Code = code };
            if (kind == MathClass.Space)
            {
                atom.Box = new GroupBox { Width = SpaceWidth(c, box.Width, em) };
                atom.IsSpace = true;
            }
            else atom.Box = kind == MathClass.Operator && !run.Style.Normal ? Operator(box, style, em, null, MathSymbols.IsIntegral(c)) : box;
            atom.Left = atom.Right = kind switch
            {
                MathClass.Fence or MathClass.Mark => MathClass.Ordinary,
                // 3,14 and 3.14
                MathClass.Punctuation when c is ',' or '.' && IsDigit(text, i - n - 1) && IsDigit(text, i) => MathClass.Ordinary,
                _ => kind,
            };
            // a factorial and a differential stand a little apart from their neighbours
            if (c == '!' && !run.Style.Normal) atom.Right = MathClass.Inner;
            atom.Slanted = box.Italic > 0;
            if (c is 0x2145 or 0x2146)
            {
                atom.Left = MathClass.Inner;
                atom.Slanted = false;
                box.Width += box.Italic;
            }
            atoms.Add(atom);
        }
    }

    private static bool IsDigit(string s, int at) => at >= 0 && at < s.Length && char.IsAsciiDigit(s[at]);

    private static double SpaceWidth(int c, double glyph, double em) => c switch
    {
        0x2002 => em / 2, 0x2003 => em, 0x2004 => em / 3, 0x2005 => em / 4, 0x2006 => em / 6, 0x2009 => em * Thin, 0x200A => em / 18, 0x205F => em * Medium, 0x202F => em * Thin, '\t' => em * 2,
        _ => glyph,
    };

    /// <summary>The font and glyph of a character of the document: its math letter, the form for small sizes, a fallback font.</summary>
    /// <summary>The glyph for a character and the code it stands for (letters of equations have codes of their own).</summary>
    private (MathFont Font, ushort Glyph, int Code) GlyphFor(int c, MathRunStyle runStyle, MathStyle style, MathFont? plain)
    {
        if (plain is not null)
        {
            var face = FontLibrary.For(plain.Face, c);
            return (ReferenceEquals(face, plain.Face) ? plain : MathFont.Of(face), face.GlyphOf(c), c);
        }
        if (!runStyle.Normal) c = c switch
        {
            '-' => 0x2212, '*' => 0x2217, '\'' => 0x2032,
            // ⅅ ⅆ ⅇ ⅈ ⅉ look like the letters they mean
            0x2145 => 0x1D437, >= 0x2146 and <= 0x2147 => 0x1D451 + c - 0x2146, >= 0x2148 and <= 0x2149 => 0x1D456 + c - 0x2148,
            _ => MathLetters.Map(c, runStyle),
        };
        var g = font.Face.GlyphOf(c);
        if (g != 0 || c < 0x20) return (font, runStyle.Normal ? g : font.ForScript(g, style.ScriptLevel), c);
        var other = FontLibrary.For(font.Face, c);
        return (MathFont.Of(other), other.GlyphOf(c), c);
    }

    /// <summary>Settles which signs are signs ("−x") and which operators ("a − x"), then the space in front of every atom.</summary>
    private void Space(List<Atom> atoms, MathStyle style)
    {
        for (var i = 0; i < atoms.Count; i++)
        {
            var a = atoms[i];
            if (a.Left != MathClass.Binary) continue;
            Atom? before = Neighbour(atoms, i, -1), after = Neighbour(atoms, i, 1);
            if (before is null || before.Right is MathClass.Binary or MathClass.Operator or MathClass.Relation or MathClass.Open or MathClass.Punctuation || after is null
                || after.Left is MathClass.Relation or MathClass.Close or MathClass.Punctuation) a.Left = a.Right = MathClass.Ordinary;
        }
        var em = Em(style);
        Atom? last = null;
        foreach (var a in atoms)
        {
            // a typed space adds to the space between the classes around it
            if (a.IsMark || a.IsSpace)
            {
                // "a, b": the gap after a comma is there already
                if (a.CodePoint == ' ' && last is { Right: MathClass.Punctuation } && !a.IsText)
                {
                    var second = settings.IsPresentation && atoms.IndexOf(a) is > 0 and var at && atoms[at - 1] is { IsSpace: true, CodePoint: ' ' };
                    a.Box = new GroupBox { Width = second ? (2 - Thin) * em : 0 };
                }
                continue;
            }
            if (last is not null) a.Before = Between(last, a, style) * em;
            last = a;
        }
    }

    private static Atom? Neighbour(List<Atom> atoms, int i, int step)
    {
        for (i += step; i >= 0 && i < atoms.Count; i += step)
            if (atoms[i] is { IsMark: false, IsSpace: false } a) return a;
        return null;
    }

    private static double Between(Atom left, Atom right, MathStyle style)
    {
        MathClass l = left.Right, r = right.Left;
        // small sizes keep only the space around operators and functions
        var tight = style.Level >= 2;
        // "+=" is one sign
        if (r == MathClass.Relation && l == MathClass.Ordinary && MathSymbols.ClassOf(left.CodePoint) == MathClass.Binary) return 0;
        if (l == MathClass.Punctuation && r == MathClass.Relation) return tight ? 0 : Thin;
        if (l == MathClass.Relation || r == MathClass.Relation) return tight || l == r || l == MathClass.Open || r is MathClass.Close or MathClass.Punctuation ? 0 : Thick;
        var dots = left.CodePoint is 0x2026 or 0x22EF;
        if (l == MathClass.Binary || r == MathClass.Binary) return tight ? 0 : dots ? Thick : Medium;
        if (l == MathClass.Punctuation) return tight || right.IsText ? 0 : Thin;
        if (l == MathClass.Operator && r is not (MathClass.Open or MathClass.Close or MathClass.Punctuation)) return Thin;
        if (r == MathClass.Operator && l is not (MathClass.Open or MathClass.Punctuation)) return Thin;
        if (tight) return 0;
        if (l == MathClass.Inner && r is not MathClass.Close || r == MathClass.Inner && l is not MathClass.Open) return Thin;
        return 0;
    }

    /// <summary>Puts the atoms after each other on one line and notes where the caret goes.</summary>
    private static void Place(RowBox row)
    {
        double x = 0;
        row.Stops = new double[row.Row.Length + 1];
        row.StopLines = new int[row.Row.Length + 1];
        row.Ascent = row.Descent = double.NegativeInfinity;
        for (var i = 0; i < row.Atoms.Count; i++)
        {
            var a = row.Atoms[i];
            row.Stops[a.Start] = x;
            x += a.Before;
            a.X = x;
            x += a.Box.Width;
            // before other letters, digits and text it does not matter that it leans
            if (a.Slanted && !(i + 1 < row.Atoms.Count && row.Atoms[i + 1] is { Slanted: true } or { IsText: true } or { Left: MathClass.Ordinary, Box: GlyphBox, CodePoint: not '|' })) x += a.Box.Italic;
            for (var k = 1; k < a.Length; k++) row.Stops[a.Start + k] = x;
            if (a.IsMark || a.IsSpace) continue;
            row.Ascent = Math.Max(row.Ascent, a.Box.Ascent);
            row.Descent = Math.Max(row.Descent, a.Box.Descent);
        }
        if (double.IsInfinity(row.Ascent)) row.Ascent = row.Descent = 0;
        row.Stops[^1] = x;
        row.Width = x;
        row.Italic = row.Atoms.Count > 0 && row.Atoms[^1] is { Slanted: true } last ? last.Box.Italic : 0;
        row.Lines = [new RowLine(0, 0, x, row.Ascent, row.Descent)];
    }

    // ───────────── structures ─────────────

    private StructureBox Structure(MathStructure s, MathStyle style)
    {
        var box = new StructureBox(s);
        var ink = MathPainter.Hex(OmmlReader.CtrlProps(s.Ctrl)?.Color) ?? color;
        var em = Em(style);
        switch (s)
        {
            case MathFraction f:
                Fraction(box, f, style, em, ink);
                box.Left = box.Right = MathClass.Inner;
                break;
            case MathScript { Kind: ScriptKind.Pre } p: PreScript(box, p, style, em); break;
            case MathScript p: Script(box, p, style, em); break;
            case MathRadical r: Radical(box, r, style, em, ink); break;
            case MathNary n: Nary(box, n, style, em, ink); break;
            case MathDelimiter d: Delimiter(box, d, style, em, ink); break;
            case MathFunction f: Function(box, f, style, em); break;
            case MathLimit l: Limit(box, l, style, em); break;
            case MathAccent a: Accent(box, a, style, em, ink); break;
            case MathBar b: Bar(box, b, style, em, ink); break;
            case MathGroupCharacter g: GroupCharacter(box, g, style, em, ink); break;
            case MathBox b:
            {
                var e = Row(b.Slots[0], style);
                box.Slot(0, e, 0, 0);
                if (b.OperatorEmulator) (box.Left, box.Right) = Emulated(e);
                else (box.Left, box.Right) = Edges(e);
                break;
            }
            case MathBorderBox b: BorderBox(box, b, style, em, ink); break;
            case MathPhantom p: Phantom(box, p, style); break;
            case MathMatrix m: Matrix(box, m, style, em); break;
            case MathArray a: Array(box, a, style, em); break;
        }
        return box;
    }

    /// <summary>The classes at the edges of a row: what stands around it is spaced as if the row stood there itself.</summary>
    private static (MathClass Left, MathClass Right) Edges(RowBox row)
    {
        Atom? first = Neighbour(row.Atoms, -1, 1), last = Neighbour(row.Atoms, row.Atoms.Count, -1);
        return (first?.Left ?? MathClass.Ordinary, last?.Right ?? MathClass.Ordinary);
    }

    /// <summary>A box that stands for an operator: the class of the sign in it; an arrow with text on it is spaced like a plus.</summary>
    private static (MathClass, MathClass) Emulated(RowBox row)
    {
        foreach (var a in row.Atoms)
            if (a.Box is not StructureBox && a.CodePoint > 0 && MathSymbols.ClassOf(a.CodePoint) is (MathClass.Relation or MathClass.Binary) and var c) return (c, c);
        return (MathClass.Binary, MathClass.Binary);
    }

    private void Fraction(StructureBox box, MathFraction f, MathStyle style, double em, Color ink)
    {
        double axis = font.AxisHeight * em, rule = font.FractionRuleThickness * em;
        if (f.Kind is FractionKind.Linear or FractionKind.Skewed)
        {
            RowBox a = Row(f.Numerator, style), b = Row(f.Denominator, style);
            var slash = Plain('⁄', em, ink, style);
            var middle = axis - (slash.Ascent - slash.Descent) / 2;
            if (f.Kind == FractionKind.Linear)
            {
                box.Slot(0, a, 0, 0);
                box.Add(slash, a.Width, middle);
                box.Slot(1, b, a.Width + slash.Width, 0);
                return;
            }
            double gap = font.SkewedFractionHorizontalGap * em, half = font.SkewedFractionVerticalGap * em / 2, up = axis + half + a.Descent, down = b.Ascent - axis + half;
            box.Slot(0, a, 0, up);
            box.Slot(1, b, a.Width + gap, -down);
            box.Add(slash, a.Width + (gap - slash.Width) / 2, (up + a.Ascent - down - b.Descent) / 2 - (slash.Ascent - slash.Descent) / 2 - 0.03 * em);
            return;
        }
        var big = style.IsDisplay && !settings.SmallFractions;
        var inner = big || !style.IsDisplay ? style : MathStyle.Text;
        RowBox num = Row(f.Numerator, inner.Numerator), den = Row(f.Denominator, inner.Denominator);
        double upShift, downShift;
        if (f.Kind == FractionKind.NoBar)
        {
            upShift = (big ? font.StackTopDisplayStyleShiftUp : font.StackTopShiftUp) * em;
            downShift = (big ? font.StackBottomDisplayStyleShiftDown : font.StackBottomShiftDown) * em;
            var missing = (big ? font.StackDisplayStyleGapMin : font.StackGapMin) * em - (upShift - num.Descent - (den.Ascent - downShift));
            if (missing > 0)
            {
                upShift += missing / 2;
                downShift += missing / 2;
            }
        }
        else
        {
            upShift = Math.Max((big ? font.FractionNumeratorDisplayStyleShiftUp : font.FractionNumeratorShiftUp) * em, num.Descent + (big ? font.FractionNumDisplayStyleGapMin : font.FractionNumeratorGapMin) * em + axis + rule / 2);
            downShift = Math.Max((big ? font.FractionDenominatorDisplayStyleShiftDown : font.FractionDenominatorShiftDown) * em, den.Ascent + (big ? font.FractionDenomDisplayStyleGapMin : font.FractionDenominatorGapMin) * em - axis + rule / 2);
        }
        // a bar over or under nothing but another fraction is longer than that one's
        var pad = LoneFraction(num) || LoneFraction(den) ? 0.1 * size : 0;
        var width = Math.Max(num.Width, den.Width) + 2 * pad;
        box.Slot(0, num, (width - num.Width) / 2, upShift);
        box.Slot(1, den, (width - den.Width) / 2, -downShift);
        if (f.Kind == FractionKind.Bar) box.Add(new RuleBox(width, rule, ink), 0, axis - rule / 2);
        box.Width = width;
    }

    private static bool LoneFraction(RowBox row) => row.Atoms.Count == 1 && row.Atoms[0].Box is StructureBox { Node: MathFraction { Kind: FractionKind.Bar } };

    /// <summary>The one glyph a row consists of, when it is a single letter or sign.</summary>
    private static GlyphBox? Single(RowBox row) => row.Atoms.Count == 1 ? row.Atoms[0].Box as GlyphBox : null;

    private void Script(StructureBox box, MathScript s, MathStyle style, double em)
    {
        var b = Row(s.Base, style);
        var sub = s.Subscript is { } lower ? Row(lower, style.Sub) : null;
        var sup = s.Superscript is { } upper ? Row(upper, style.Sup) : null;
        // scripts stick to the last letter of their base
        var single = Leaf(b, false);
        var (up, down) = ScriptShifts(b, sub, sup, IsFlat(b, em), style, em);
        double after = font.SpaceAfterScript * em, italic = b.Italic > 0 || b.Atoms.Count == 0 || b.Atoms[^1].Box is not StructureBox { Node: MathAccent or MathBar } hat ? b.Italic : hat.Slots[0].Row?.Italic ?? 0, bare = b.Width - italic;
        box.Slot(0, b, 0, 0);
        var width = b.Width;
        if (sub is not null)
        {
            double x = bare + (s.AlignScripts ? italic : 0), k = single is null ? 0 : CutIn(single, sub, MathFont.Corner.BottomRight, -down);
            box.Slot(1, sub, x + k, -down);
            width = Math.Max(width, x + k + sub.Width + after);
        }
        if (sup is not null)
        {
            double x = bare + italic, k = single is null ? 0 : CutIn(single, sup, MathFont.Corner.TopRight, up);
            box.Slot(s.Kind == ScriptKind.SubSup ? 2 : 1, sup, x + k, up);
            width = Math.Max(width, x + k + sup.Width + after);
        }
        box.Width = width;
        (box.Left, box.Right) = Edges(b);
        if (box.Right is MathClass.Open or MathClass.Punctuation) box.Right = MathClass.Ordinary;
    }

    /// <summary>The letter at the edge of a row, also when it carries scripts itself; null when something else stands there.</summary>
    private static GlyphBox? Leaf(RowBox row, bool first) => row.Atoms.Count == 0 ? null : (first ? row.Atoms[0] : row.Atoms[^1]).Box switch
    {
        GlyphBox g => g,
        StructureBox { Node: MathScript { Kind: not ScriptKind.Pre } } s when first => s.Slots[0].Row is { } b ? Leaf(b, true) : null,
        StructureBox { Node: MathAccent or MathBar } s => s.Slots[0].Row is { } b ? Leaf(b, first) : null,
        StructureBox { Node: MathFunction } s => s.Slots[first ? 0 : 1].Row is { } b ? Leaf(b, first) : null,
        _ => null,
    };

    /// <summary>A line of text, brackets included: scripts have their usual height. Scripts of anything built or taller go by its box.</summary>
    private static bool IsFlat(LayoutBox b, double em)
    {
        if (b.Ascent > LineAscent * em || b.Descent > 0.3 * em) return false;
        return b is not RowBox r || r.Atoms.All(a => a.Box is not StructureBox { Node: not (MathDelimiter or MathFunction or MathAccent or MathBox) });
    }

    private (double Up, double Down) ScriptShifts(LayoutBox b, LayoutBox? sub, LayoutBox? sup, bool letter, MathStyle style, double em)
    {
        double up = 0, down = 0;
        if (sup is not null)
        {
            up = Math.Max((style.Cramped ? font.SuperscriptShiftUpCramped : font.SuperscriptShiftUp) * em, sup.Descent + font.SuperscriptBottomMin * em);
            if (!letter) up = Math.Max(up, b.Ascent - font.SuperscriptBaselineDropMax * em);
        }
        if (sub is not null)
        {
            down = Math.Max(font.SubscriptShiftDown * em, sub.Ascent - font.SubscriptTopMax * em);
            if (!letter) down = Math.Max(down, b.Descent + font.SubscriptBaselineDropMin * em);
        }
        if (sub is not null && sup is not null)
        {
            var missing = font.SubSuperscriptGapMin * em - (up - sup.Descent - (sub.Ascent - down));
            if (missing > 0)
            {
                up += missing / 2;
                down += missing / 2;
            }
            // with a subscript under it, what hangs from the superscript is lifted above its usual line
            up = Math.Max(up, font.SuperscriptShiftUp * em + sup.Descent);
        }
        return (up, down);
    }

    /// <summary>Scripts move into the free corner of letters such as Γ, V or f.</summary>
    private double CutIn(GlyphBox letter, RowBox script, MathFont.Corner corner, double shift)
    {
        if (!ReferenceEquals(letter.Font, font)) return 0;
        var first = Leaf(script, true);
        if (first is not null && !ReferenceEquals(first.Font, font)) first = null;
        double a = letter.Size, b = first?.Size ?? 1;
        var top = corner == MathFont.Corner.TopRight;
        var facing = top ? MathFont.Corner.BottomLeft : MathFont.Corner.TopLeft;
        // the two heights where they come closest: the edge of the script, and the edge of the letter
        double h1 = top ? shift - script.Descent : shift + script.Ascent, h2 = top ? letter.Ascent : -letter.Descent;
        double At(double h) => font.CutIn(letter.Glyph, corner, h / a) * a + (first is null ? 0 : font.CutIn(first.Glyph, facing, (h - shift) / b) * b);
        return Math.Max(At(h1), At(h2));
    }

    private void PreScript(StructureBox box, MathScript s, MathStyle style, double em)
    {
        RowBox sub = Row(s.Slots[0], style.Sub), sup = Row(s.Slots[1], style.Sup), b = Row(s.Slots[2], style);
        var (up, down) = ScriptShifts(b, sub, sup, IsFlat(b, em), style, em);
        double width = font.SpaceAfterScript * em + Math.Max(sub.Width, sup.Width);
        box.Slot(0, sub, width - sub.Width, -down);
        box.Slot(1, sup, width - sup.Width, up);
        box.Slot(2, b, width, 0);
    }

    private void Radical(StructureBox box, MathRadical r, MathStyle style, double em, Color ink)
    {
        var content = Row(r.Content, style.Cramp);
        double rule = font.RadicalRuleThickness * em, gap = (style.IsDisplay ? font.RadicalDisplayStyleVerticalGap : font.RadicalVerticalGap) * em;
        // the sign hangs in the middle of what is left over, but never far below its place in a line of text
        double low = 0.07 * em, raise = 0;
        LayoutBox sign = Plain('√', em, ink, style);
        foreach (var candidate in Sizes(sign, em, ink))
        {
            sign = candidate;
            var middle = (font.RadicalVerticalGap * em + sign.Height - rule - content.Height) / 2;
            raise = Math.Max(content.Ascent + Math.Max(gap, middle) + rule - sign.Ascent, -low);
            if (sign.Ascent + raise >= content.Ascent + gap + rule - 0.01 && sign.Descent - raise >= content.Descent - 0.01) break;
        }
        if (sign.Height < content.Height + gap + rule - 0.02)
        {
            sign = Tall('√', content.Height + gap + rule, em, ink, style);
            raise = content.Ascent + gap + rule - sign.Ascent;
        }
        double x = 0, top = sign.Ascent + raise;
        if (!r.HideDegree)
        {
            var degree = Row(r.Degree, new MathStyle(3));
            double before = font.RadicalKernBeforeDegree * em, after = font.RadicalKernAfterDegree * em;
            x = Math.Max(0, before + degree.Width + after);
            box.Slot(0, degree, x - after - degree.Width, raise - sign.Descent + font.RadicalDegreeBottomRaise * sign.Height + degree.Descent);
        }
        box.Add(sign, x, raise);
        var left = x + sign.Width;
        box.Slot(1, content, left, 0);
        box.Add(new RuleBox(content.Width, rule, ink), left, top - rule);
        box.Width = left + content.Width;
        box.Ascent = Math.Max(box.Ascent, top + font.RadicalExtraAscender * em);
    }

    /// <summary>A sign and its bigger forms.</summary>
    private IEnumerable<LayoutBox> Sizes(LayoutBox plain, double em, Color ink)
    {
        yield return plain;
        if (plain is not GlyphBox g || !ReferenceEquals(g.Font, font) || font.Vertical(g.Glyph) is not { } s) yield break;
        foreach (var (bigger, _) in s.Variants)
            if (bigger != g.Glyph) yield return new GlyphBox(font, bigger, em, ink) { Code = g.Code };
    }

    /// <summary>A big operator in the size its style asks for, centered on the axis.</summary>
    private GroupBox Operator(GlyphBox glyph, MathStyle style, double em, double? grow, bool tallIntegral)
    {
        LayoutBox best = glyph;
        if (ReferenceEquals(glyph.Font, font))
        {
            // integrals are half as tall again as sums
            var height = style.IsDisplay ? font.DisplayOperatorMinHeight * em * (tallIntegral ? 1.5 : 1) : 0;
            if (grow is { } g) height = Math.Max(height, g);
            if (height > 0) best = Named(Stretch(glyph.Glyph, height, em, glyph.Color, true), glyph.Code);
        }
        var box = new GroupBox { Italic = best.Italic };
        box.Add(best, 0, font.AxisHeight * em - (best.Ascent - best.Descent) / 2);
        return box;
    }

    private void Nary(StructureBox box, MathNary n, MathStyle style, double em, Color ink)
    {
        box.Left = MathClass.Operator;
        var operand = Row(n.Operand, style);
        LayoutBox op;
        var symbol = n.Symbol.Length == 0 ? 0 : char.ConvertToUtf32(n.Symbol, 0);
        if (symbol == 0) op = new GroupBox();
        else
        {
            var (f, g, code) = GlyphFor(symbol, MathRunStyle.Upright, style.IsDisplay ? style : MathStyle.Text, null);
            op = Operator(new GlyphBox(f, g, em, ink) { Code = code }, style, em, n.Grow ? Covering(2 * Math.Max(operand.Ascent - font.AxisHeight * em, operand.Descent + font.AxisHeight * em), em) : null, MathSymbols.IsIntegral(symbol));
        }
        RowBox? sub = n.HideSub ? null : Row(n.Lower, style.Sub), sup = n.HideSup ? null : Row(n.Upper, style.Sup);
        var stacked = (n.LimitsUnderOver ?? (MathSymbols.IsIntegral(symbol) ? settings.IntegralLimitsUnderOver : settings.NaryLimitsUnderOver)) && style.IsDisplay;
        double thin = Edges(operand).Left == MathClass.Open ? 0 : Thin * em, start;
        if (stacked)
        {
            var lean = op.Italic / 2;
            // a limit that is wider than the sign and leans to the left would begin outside the box
            double middle = Math.Max(op.Width / 2, Math.Max((sub?.Width ?? 0) / 2 + lean, (sup?.Width ?? 0) / 2 - lean));
            double width = middle + Math.Max(op.Width / 2, Math.Max((sub?.Width ?? 0) / 2 - lean, (sup?.Width ?? 0) / 2 + lean));
            box.Add(op, middle - op.Width / 2, 0);
            if (sup is not null) box.Slot(1, sup, middle - sup.Width / 2 + lean, op.Ascent + RiseOf(sup, em));
            if (sub is not null) box.Slot(0, sub, middle - sub.Width / 2 - lean, -(op.Descent + Math.Max(font.LowerLimitBaselineDropMin * em, font.LowerLimitGapMin * em + sub.Ascent)));
            start = width + thin;
        }
        else
        {
            var (up, down) = ScriptShifts(op, sub, sup, !style.IsDisplay && !n.Grow && !MathSymbols.IsIntegral(symbol), style, em);
            box.Add(op, 0, 0);
            start = op.Width + (sub is null && sup is null ? thin : 0);
            // the operand keeps its distance from a limit next to it, and only stays clear of one above or below it
            if (sub is not null)
            {
                box.Slot(0, sub, op.Width - op.Italic, -down);
                start = Math.Max(start, op.Width - op.Italic + sub.Width + (!style.IsDisplay || operand.Descent > down - sub.Ascent ? thin : 0));
            }
            if (sup is not null)
            {
                box.Slot(1, sup, op.Width, up);
                start = Math.Max(start, op.Width + sup.Width + (!style.IsDisplay || operand.Ascent > up - sup.Descent ? thin : 0));
            }
        }
        box.Slot(2, operand, start, 0);
        box.Right = Edges(operand).Right;
    }

    /// <summary>Brackets may be a little shorter than what they hold.</summary>
    private static double Covering(double height, double em) => Math.Max(0.82 * height, height - 0.4 * em);

    private void Delimiter(StructureBox box, MathDelimiter d, MathStyle style, double em, Color ink)
    {
        var parts = d.Slots.Select(s => Row(s, style)).ToArray();
        double axis = font.AxisHeight * em, ascent = parts.Max(p => p.Ascent), descent = parts.Max(p => p.Descent);
        double Shift(LayoutBox b) => (d.MatchShape ? (ascent - descent) / 2 : axis) - (b.Ascent - b.Descent) / 2;
        if (settings.IsPresentation && parts is [{ Atoms: [{ Box: StructureBox { Node: MathArray } }] }])
        {
            // from the top of the first line to the bottom of the last one, not only what is seen of them
            var slots = ((StructureBox)parts[0].Atoms[0].Box).Slots;
            ascent = Math.Max(ascent, slots[0].Y + LineAscent * em);
            descent = Math.Max(descent, LineDescent * em - slots[^1].Y);
        }
        var height = d.MatchShape ? ascent + descent : 2 * Math.Max(ascent - axis, descent + axis);
        LayoutBox? Bracket(string s)
        {
            if (s.Length == 0) return null;
            var c = char.ConvertToUtf32(s, 0);
            if (c is 0x3016 or 0x3017 or ' ') return null;
            var plain = Plain(c, em, ink, style);
            if (!d.Grow) return plain;
            var tall = Tall(c, Covering(height, em), em, ink, style);
            if (tall.Height > 1.25 * em) box.Grown = true;
            return tall;
        }
        double x = 0;
        if (Bracket(d.Begin) is { } left)
        {
            box.Add(left, 0, Shift(left));
            x = left.Width;
        }
        for (var i = 0; i < parts.Length; i++)
        {
            if (i > 0 && Bracket(d.Separator) is { } bar)
            {
                box.Add(bar, x, Shift(bar));
                x += bar.Width;
            }
            box.Slot(i, parts[i], x, 0);
            x += parts[i].Width;
        }
        // (a, b, …)
        if (style.Level < 2 && parts[^1].Atoms is [.., { CodePoint: 0x2026 or 0x22EF }]) x += Thin * em;
        if (Bracket(d.End) is { } right)
        {
            box.Add(right, x, Shift(right));
            x += right.Width;
        }
        box.Width = x;
        box.Left = box.Grown ? MathClass.Inner : d.Begin.Length == 0 ? MathClass.Ordinary : MathClass.Open;
        box.Right = box.Grown ? MathClass.Inner : d.End.Length == 0 ? MathClass.Ordinary : MathClass.Close;
    }

    private void Function(StructureBox box, MathFunction f, MathStyle style, double em)
    {
        RowBox name = Row(f.Name, style), arg = Row(f.Argument, style);
        box.Slot(0, name, 0, 0);
        var (left, right) = Edges(arg);
        box.Slot(1, arg, name.Width + (left == MathClass.Open ? 0 : Thin * em), 0);
        box.Left = MathClass.Operator;
        box.Right = right;
    }

    /// <summary>How far above its operator the baseline of an upper limit is; what hangs deep (a fraction) is lifted by all it hangs.</summary>
    private double RiseOf(RowBox limit, double em) => font.UpperLimitBaselineRiseMin * em + (limit.Descent > 0.1 * em ? limit.Descent : 0);

    private void Limit(StructureBox box, MathLimit l, MathStyle style, double em)
    {
        var b = Row(l.Base, style);
        (box.Left, box.Right) = Edges(b);
        var limit = Row(l.Limit, l.Upper ? style.Sup : style.Sub);
        var width = Math.Max(b.Width, limit.Width);
        box.Slot(0, b, (width - b.Width) / 2, 0);
        var y = l.Upper ? b.Ascent + RiseOf(limit, em)
            : -(b.Descent + Math.Max(font.LowerLimitBaselineDropMin * em, font.LowerLimitGapMin * em + limit.Ascent));
        // a limit over a slanted letter leans with it
        box.Slot(1, limit, Math.Max(0, (width - limit.Width) / 2 + (l.Upper ? b.Italic : -b.Italic) / 2), y);
        box.Width = Math.Max(box.Width, width);
    }

    private void Accent(StructureBox box, MathAccent a, MathStyle style, double em, Color ink)
    {
        var content = Row(a.Slots[0], style.Cramp);
        var mark = a.Mark.Length == 0 ? 0 : char.ConvertToUtf32(a.Mark, 0);
        // the accent replaces the dot of i and j
        if (Single(content) is { } letter && mark != 0 && ReferenceEquals(letter.Font, font) && font.Dotless(letter.Glyph) is var dotless && dotless != letter.Glyph)
        {
            var bare = new GlyphBox(font, dotless, letter.Size, letter.Color) { Code = letter.Code };
            content.Atoms[0].Box = bare;
            Place(content);
        }
        var placed = Accented(content, mark, style, em, ink, true);
        var dx = placed.Items[0].X;
        box.Slot(0, content, dx, 0);
        foreach (var (b, x, y) in placed.Items.Skip(1)) box.Add(b, x, y);
        box.Width = placed.Width;
    }

    /// <summary>A mark over (or under) a box, in the first item the box itself.</summary>
    private GroupBox Accented(LayoutBox content, int mark, MathStyle style, double em, Color ink, bool wide)
    {
        var group = new GroupBox();
        group.Add(content, 0, 0);
        if (mark == 0) return group;
        var (f, g, code) = GlyphFor(mark, MathRunStyle.Upright, style, null);
        if (g == 0) return group;
        double bare = content.Width - (content is RowBox ? content.Italic : 0), room = bare;
        GlyphBox? letter = content as GlyphBox ?? (content is RowBox r ? Single(r) : null);
        double at = letter is not null && letter.Font.HasMath && letter.Font.HasAccentPoint(letter.Glyph) ? letter.Font.AccentAt(letter.Glyph) * letter.Size : (bare + (letter is null ? content.Italic : 0)) / 2;
        // over a slanted letter only as wide as it stays centered on its top
        if (letter is not null) room = 2 * Math.Min(at, bare - at);
        LayoutBox accent = new GlyphBox(f, g, em, ink) { Code = code };
        if (wide && ReferenceEquals(f, font) && !(letter is not null && mark is 0x0305 or 0x20D7 or 0x20D6 or 0x20E1)) accent = Named(Widest(g, room, em, ink), code);
        var widened = accent is GlyphBox chosen && chosen.Glyph != g;
        if (accent is GlyphBox high && content.Ascent > font.FlattenedAccentBaseHeight * em && f.Flat(high.Glyph) is var flat && flat != high.Glyph) accent = new GlyphBox(f, flat, em, ink);
        double middle = accent is GlyphBox ag ? ag.Font.HasAccentPoint(ag.Glyph) && !widened ? ag.Font.AccentAt(ag.Glyph) * em : InkMiddle(ag) : accent.Width / 2;
        var below = mark is 0x0332 or 0x0333 or 0x0323 or 0x0331 or >= 0x20EC and <= 0x20EF or 0x0330 or 0x032D;
        var y = below ? 0 : Math.Max(0, content.Ascent - font.AccentBaseHeight * em);
        var item = (Box: accent, X: at - middle, Y: y);
        group.Items.Add(item);
        group.Ascent = Math.Max(group.Ascent, accent.Ascent + y);
        group.Descent = Math.Max(group.Descent, accent.Descent - y);
        return group;
    }

    private static double InkMiddle(GlyphBox g)
    {
        var ink = g.Font.Ink(g.Glyph);
        return (ink.Left + ink.Right) / 2 * g.Size;
    }

    private void Bar(StructureBox box, MathBar b, MathStyle style, double em, Color ink)
    {
        var content = Row(b.Slots[0], b.Top ? style.Cramp : style);
        box.Slot(0, content, 0, 0);
        if (b.Top)
        {
            double t = font.OverbarRuleThickness * em, y = content.Ascent + font.OverbarVerticalGap * em;
            box.Add(new RuleBox(content.Width, t, ink), 0, y);
            box.Ascent = y + t + font.OverbarExtraAscender * em;
        }
        else
        {
            double t = font.UnderbarRuleThickness * em, y = -content.Descent - font.UnderbarVerticalGap * em - t;
            box.Add(new RuleBox(content.Width, t, ink), 0, y);
            box.Descent = -y + font.UnderbarExtraDescender * em;
        }
    }

    private void GroupCharacter(StructureBox box, MathGroupCharacter g, MathStyle style, double em, Color ink)
    {
        var c = g.Mark.Length == 0 ? 0 : char.ConvertToUtf32(g.Mark, 0);
        // text over or under an arrow is small; what a brace holds is not
        var onBase = g.Top == g.JustifyTop;
        var content = Row(g.Slots[0], onBase ? g.Top ? style.Sub : style.Sup : style);
        LayoutBox mark = c == 0 ? new GroupBox() : Wide(c, content.Width, em, ink, style);
        var width = Math.Max(content.Width, mark.Width);
        double cx = (width - content.Width) / 2, mx = (width - mark.Width) / 2;
        double above = font.StretchStackGapAboveMin * em, below = font.StretchStackGapBelowMin * em;
        if (onBase)
        {
            // the character is on the line, the content over (or under) it
            box.Add(mark, mx, 0);
            box.Slot(0, content, cx, g.Top ? -Math.Max(font.StretchStackBottomShiftDown * em, mark.Descent + below + content.Ascent) : Math.Max(font.StretchStackTopShiftUp * em, mark.Ascent + above + content.Descent));
            box.Left = box.Right = MathSymbols.ClassOf(c) is MathClass.Relation ? MathClass.Relation : MathClass.Ordinary;
        }
        else
        {
            box.Slot(0, content, cx, 0);
            // braces are drawn where they stand over or under a letter; taller content pushes them away
            box.Add(mark, mx, g.Top ? Math.Max(0, content.Ascent + below + mark.Descent) : -Math.Max(0, content.Descent + above + mark.Ascent));
        }
        box.Width = width;
    }

    private void BorderBox(StructureBox box, MathBorderBox b, MathStyle style, double em, Color ink)
    {
        var content = Row(b.Slots[0], style);
        double t = font.FractionRuleThickness * em, pad = font.OverbarVerticalGap * em;
        double left = b.HideLeft ? 0 : pad + t, w = left + content.Width + (b.HideRight ? 0 : pad + t), top = content.Ascent + (b.HideTop ? 0 : pad), bottom = content.Descent + (b.HideBottom ? 0 : pad);
        box.Slot(0, content, left, 0);
        if (!b.HideTop) box.Add(new RuleBox(w, t, ink), 0, top);
        if (!b.HideBottom) box.Add(new RuleBox(w, t, ink), 0, -bottom - t);
        if (!b.HideLeft) box.Add(new RuleBox(t, top + bottom + 2 * t, ink), 0, -bottom - t);
        if (!b.HideRight) box.Add(new RuleBox(t, top + bottom + 2 * t, ink), w - t, -bottom - t);
        if (b.StrikeHorizontal) box.Add(new RuleBox(w, t, ink), 0, (top - bottom) / 2 - t / 2);
        if (b.StrikeVertical) box.Add(new RuleBox(t, top + bottom, ink), w / 2 - t / 2, -bottom);
        if (b.StrikeRising) box.Add(new StrokeBox(0, -bottom, w, top, t, ink), 0, 0);
        if (b.StrikeFalling) box.Add(new StrokeBox(0, top, w, -bottom, t, ink), 0, 0);
        box.Width = w;
        box.Ascent = top + (b.HideTop ? 0 : t);
        box.Descent = bottom + (b.HideBottom ? 0 : t);
    }

    private void Phantom(StructureBox box, MathPhantom p, MathStyle style)
    {
        var content = Row(p.Slots[0], style);
        box.Slot(0, content, 0, 0);
        box.Hidden = !p.Show;
        if (p.ZeroWidth) box.Width = 0;
        if (p.ZeroAscent) box.Ascent = 0;
        if (p.ZeroDescent) box.Descent = 0;
        if (p.Transparent) (box.Left, box.Right) = Edges(content);
    }

    /// <summary>The distance rules of matrices and equation arrays: single, one and a half, double, exactly, multiple.</summary>
    private static double Spacing(int? rule, int? value, double unit, double step) => rule switch
    {
        1 => 1.5 * unit, 2 => 2 * unit, 3 => (value ?? 0) / 20.0, 4 => (value ?? 2) * step, _ => unit,
    };

    private void Matrix(StructureBox box, MathMatrix m, MathStyle style, double em)
    {
        int rows = m.Rows, columns = m.Columns;
        var cells = m.Slots.Select(s => Row(s, style, placeholder: !m.HidePlaceholders)).ToArray();
        var widths = new double[columns];
        for (var i = 0; i < cells.Length; i++) widths[i % columns] = Math.Max(widths[i % columns], cells[i].Width);
        if (m.MinColumnWidth is { } min)
            for (var c = 0; c < columns; c++) widths[c] = Math.Max(widths[c], min / 20.0);
        double gap = Spacing(m.GapRule, m.Gap, em, em / 2);
        var y = Stacked(cells, rows, columns, Spacing(m.RowRule, m.RowSpacing, LineAscent + LineDescent, (LineAscent + LineDescent) / 2) * (m.RowRule == 3 ? 1 : em), style.Level >= 2 && (m.RowRule is null or 0), m.RowRule == 3, m.Vertical, em);
        for (var i = 0; i < cells.Length; i++)
        {
            int c = i % columns, r = i / columns;
            double x = 0;
            for (var k = 0; k < c; k++) x += widths[k] + gap;
            var free = widths[c] - cells[i].Width;
            box.Slot(i, cells[i], x + m.AlignOf(c) switch { MathAlign.Left => 0, MathAlign.Right => free, _ => free / 2 }, y[r]);
        }
        box.Width = widths.Sum() + gap * (columns - 1);
    }

    /// <summary>Baselines (up positive) of rows of cells under each other, centered on the axis or by their first / last row.</summary>
    private double[] Stacked(RowBox[] cells, int rows, int columns, double pitch, bool small, bool exact, MathVertical vertical, double em)
    {
        double[] ascent = new double[rows], descent = new double[rows], y = new double[rows];
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < columns && r * columns + c < cells.Length; c++)
            {
                var cell = cells[r * columns + c];
                ascent[r] = Math.Max(ascent[r], cell.Ascent);
                descent[r] = Math.Max(descent[r], cell.Descent);
                // alignment marks count as the character they are
                if (cell.Atoms.Exists(a => a is { IsMark: true, CodePoint: '&' })) ascent[r] = Math.Max(ascent[r], 0.68 * em);
            }
            // in limits and scripts lines stand as close as their letters let them
            if (r > 0) y[r] = y[r - 1] - (exact ? pitch : Math.Max(small ? 0 : pitch, descent[r - 1] + ascent[r] + 0.318 * em));
        }
        var shift = vertical switch
        {
            MathVertical.Top => 0,
            MathVertical.Bottom => -y[^1],
            _ => font.AxisHeight * em - (ascent[0] + y[^1] - descent[^1]) / 2,
        };
        for (var r = 0; r < rows; r++) y[r] += shift;
        return y;
    }

    /// <summary>The width equations with a number at the margin are spread over; set by the root for its own row.</summary>
    public double LineWidth { get; set; } = double.PositiveInfinity;

    private void Array(StructureBox box, MathArray a, MathStyle style, double em)
    {
        // only an equation that stands alone has the whole line for its number
        var spread = a.MaxDistribution && _depth == 1 && !double.IsInfinity(LineWidth);
        var lines = a.Slots.Select(s => Row(s, style, inArray: true)).ToArray();
        // text between "&" marks, by turns to be aligned to the right and to the left
        var marks = lines.Select(l => l.Atoms.Where(x => x.IsMark && x.CodePoint == '&').ToList()).ToArray();
        var columns = marks.Max(m => m.Count) + 1;
        double left = 0, width;
        if (columns > 1)
        {
            var widths = new double[columns];
            for (var i = 0; i < lines.Length; i++)
                for (var c = 0; c <= marks[i].Count; c++) widths[c] = Math.Max(widths[c], SegmentEnd(lines[i], marks[i], c) - SegmentStart(marks[i], c));
            for (var i = 0; i < lines.Length; i++)
            {
                double x = 0;
                for (var c = 0; c <= marks[i].Count; c++)
                {
                    double from = SegmentStart(marks[i], c), own = SegmentEnd(lines[i], marks[i], c) - from;
                    Shift(lines[i], c == 0 ? 0 : marks[i][c - 1].Start + 1, x + (c % 2 == 0 ? widths[c] - own : 0) - from);
                    x += widths[c];
                }
                lines[i].Width = Math.Max(lines[i].Width, x);
            }
            width = widths.Sum();
        }
        else width = lines.Max(l => l.Width);
        var y = Stacked(lines, lines.Length, 1, Spacing(a.RowRule, a.RowSpacing, LineAscent + LineDescent, (LineAscent + LineDescent) / 2) * (a.RowRule == 3 ? 1 : em), style.Level >= 2 && (a.RowRule is null or 0), a.RowRule == 3, a.Vertical, em);
        if (spread)
        {
            width = LineWidth;
            foreach (var l in lines) Numbered(l, width);
        }
        for (var i = 0; i < lines.Length; i++) box.Slot(i, lines[i], columns > 1 || spread ? left : (width - lines[i].Width) / 2, y[i]);
        box.Width = width;
    }

    private static double SegmentStart(List<Atom> marks, int segment) => segment == 0 ? 0 : marks[segment - 1].X;

    private static double SegmentEnd(RowBox line, List<Atom> marks, int segment) => segment < marks.Count ? marks[segment].X : line.Width;

    /// <summary>Moves everything from a place of the row on.</summary>
    private static void Shift(RowBox row, int from, double delta)
    {
        if (delta == 0) return;
        foreach (var a in row.Atoms)
            if (a.Start >= from) a.X += delta;
        for (var i = from; i < row.Stops.Length; i++) row.Stops[i] += delta;
        row.Width += delta;
    }

    /// <summary>"E = mc² # (1)": the equation in the middle of the line, its number at the right margin.</summary>
    private static void Numbered(RowBox line, double width)
    {
        var mark = line.Atoms.FindLast(a => a.IsMark && a.CodePoint == '#');
        double equation = mark?.X ?? line.Width, number = mark is null ? 0 : line.Width - mark.X;
        var start = Math.Max(0, Math.Min((width - equation) / 2, width - number - equation));
        Shift(line, 0, start);
        if (mark is not null) Shift(line, mark.Start + 1, Math.Max(0, width - number - start - equation));
        line.Width = width;
    }

    // ───────────── stretching ─────────────

    private GlyphBox Plain(int c, double em, Color ink, MathStyle style)
    {
        var (f, g, code) = GlyphFor(c, MathRunStyle.Upright, style, null);
        return new GlyphBox(f, g, em, ink) { Code = code };
    }

    /// <summary>A bracket or root at least that tall.</summary>
    private LayoutBox Tall(int c, double height, double em, Color ink, MathStyle style)
    {
        var plain = Plain(c, em, ink, style);
        return !ReferenceEquals(plain.Font, font) || plain.Height >= height ? plain : Named(Stretch(font.Face.GlyphOf(c), height, em, ink, true), c);
    }

    /// <summary>A brace or arrow for a width: the widest form that is not wider, or put together to fit.</summary>
    private LayoutBox Wide(int c, double width, double em, Color ink, MathStyle style)
    {
        var plain = Plain(c, em, ink, style);
        return !ReferenceEquals(plain.Font, font) || plain.Width >= width ? plain : Named(Widest(font.Face.GlyphOf(c), width, em, ink), c);
    }

    private static LayoutBox Named(LayoutBox box, int code)
    {
        if (box is GlyphBox g) g.Code = code;
        return box;
    }

    /// <summary>The smallest form of a glyph that reaches a size, put together from pieces when none does.</summary>
    private LayoutBox Stretch(ushort glyph, double target, double em, Color ink, bool vertical)
    {
        var s = vertical ? font.Vertical(glyph) : font.Horizontal(glyph);
        if (s is null) return new GlyphBox(font, glyph, em, ink);
        foreach (var (g, reach) in s.Variants)
            if (reach * em >= target) return new GlyphBox(font, g, em, ink);
        return s.Parts.Length > 0 ? Assemble(s.Parts, target, em, ink, vertical) : new GlyphBox(font, s.Variants.Length > 0 ? s.Variants[^1].Glyph : glyph, em, ink);
    }

    /// <summary>The widest form of a glyph that is not wider than something.</summary>
    private LayoutBox Widest(ushort glyph, double width, double em, Color ink)
    {
        var s = font.Horizontal(glyph);
        if (s is null) return new GlyphBox(font, glyph, em, ink);
        var best = glyph;
        foreach (var (g, reach) in s.Variants)
            if (reach * em <= width) best = g;
        if (s.Parts.Length > 0 && (s.Variants.Length == 0 || s.Variants[^1].Size * em < width)) return Assemble(s.Parts, width, em, ink, false);
        return new GlyphBox(font, best, em, ink);
    }

    private LayoutBox Assemble(MathFont.Part[] parts, double target, double em, Color ink, bool vertical)
    {
        var least = font.MinConnectorOverlap;
        double goal = target / em;
        List<MathFont.Part> list = [];
        for (var repeat = 0; repeat <= 400; repeat++)
        {
            list.Clear();
            foreach (var p in parts)
                for (var k = 0; k < (p.Extender ? repeat : 1); k++) list.Add(p);
            if (list.Count == 0) continue;
            if (list.Sum(p => p.Advance) - least * (list.Count - 1) >= goal || !parts.Any(p => p.Extender)) break;
        }
        // the pieces overlap as much as needed to hit the size, within what their straight ends allow
        var total = list.Sum(p => p.Advance);
        double overlap = list.Count > 1 ? Math.Max(least, (total - goal) / (list.Count - 1)) : 0;
        var box = new GroupBox();
        double at = 0;
        for (var i = 0; i < list.Count; i++)
        {
            var p = list[i];
            if (i > 0) at -= Math.Min(overlap, Math.Min(list[i - 1].EndConnector, p.StartConnector)) * em;
            var g = new GlyphBox(font, p.Glyph, em, ink);
            if (vertical) box.Items.Add((g, 0, at + g.Descent));
            else box.Items.Add((g, at, 0));
            at += p.Advance * em;
            if (vertical) box.Width = Math.Max(box.Width, g.Width);
            else
            {
                box.Ascent = i == 0 ? g.Ascent : Math.Max(box.Ascent, g.Ascent);
                box.Descent = i == 0 ? g.Descent : Math.Max(box.Descent, g.Descent);
            }
        }
        if (vertical) box.Ascent = at;
        else box.Width = at;
        return box;
    }

    // ───────────── breaking ─────────────

    /// <summary>Equations in a line of text break behind their operators; equations on their own in front, unless the document says otherwise.</summary>
    public bool Inline { get; init; }

    /// <summary>What stays together when a row is broken: an atom, or a bracket of a pair that is broken inside.</summary>
    internal sealed class Piece
    {
        public required Atom Atom;
        public required LayoutBox Box;

        /// <summary>How far above the baseline the box is drawn (brackets are centered on the axis).</summary>
        public double Rise;
        public double X, End, Ascent, Descent;
        public bool MayBreak, MustBreak;
        public int Line;
    }

    /// <summary>
    /// Cuts a row that is wider than the line in front of its operators (relations rather than signs), as Word does; the lines
    /// after the first are indented. Brackets that are too long for a line of their own are broken inside.
    /// </summary>
    public void Break(RowBox row, double width, bool indent = true)
    {
        // a manual break only says where to cut an equation that is too long; so does Word
        var forced = row.Atoms.Any(a => a.BreakAfter);
        if (!forced && (row.Width <= width + 0.01 || double.IsInfinity(width))) return;
        var hang = indent && !settings.WrapRight ? Math.Min(settings.WrapIndent, double.IsInfinity(width) ? settings.WrapIndent : width / 3) : 0;
        var pieces = new List<Piece>();
        var opened = new Dictionary<Atom, (Piece Open, Piece Close)>();
        Cut(row, 0, width - hang, pieces, opened);

        var starts = new List<int> { 0 };
        while (true)
        {
            int from = starts[^1], best = -1, relation = -1, to = from;
            double room = starts.Count == 1 ? width : width - hang, start = pieces[from].X;
            for (; to < pieces.Count; to++)
            {
                var p = pieces[to];
                if (to > from && p.MustBreak) break;
                if (to > from && p.MayBreak && pieces[to - 1].End - start <= room + 0.01)
                {
                    best = to;
                    if (p.Atom.Left == MathClass.Relation) relation = to;
                }
                if (p.End - start <= room + 0.01 || best < 0) continue;
                // a relation is the better place, unless next to nothing would stay on the line
                to = relation > 0 && pieces[relation].X - start > room / 7 ? relation : best;
                break;
            }
            if (to >= pieces.Count) break;
            starts.Add(to);
        }
        if (starts.Count < 2) return;

        // lines: where they begin and how tall they are
        var lines = new List<RowLine>();
        var shift = new double[starts.Count];
        double y = 0, widest = 0;
        for (var i = 0; i < starts.Count; i++)
        {
            int from = starts[i], to = i + 1 < starts.Count ? starts[i + 1] : pieces.Count;
            double ink = 0, descent = row.TextDescent, origin = pieces[from].X, length = pieces[to - 1].End - origin;
            for (var k = from; k < to; k++)
            {
                pieces[k].Line = i;
                if (pieces[k].Atom.IsMark || pieces[k].Atom.IsSpace) continue;
                ink = Math.Max(ink, pieces[k].Ascent);
                descent = Math.Max(descent, pieces[k].Descent);
            }
            // tall lines keep a little room above
            var ascent = Math.Max(row.TextAscent, ink + font.MathLeading * size);
            if (i > 0) y += lines[^1].Descent + ascent;
            else row.Ascent = ink;
            var left = i == 0 ? 0 : settings.WrapRight && !double.IsInfinity(width) ? Math.Max(0, width - length) : hang;
            shift[i] = left - origin;
            lines.Add(new RowLine(y, left, length, ascent, descent));
            widest = Math.Max(widest, left + length);
        }
        var firsts = starts.Select(i => pieces[i].Atom).ToHashSet();
        Move(row, 0, 0, lines, shift, pieces.Where(p => !opened.ContainsKey(p.Atom)).ToDictionary(p => p.Atom, p => p.Line), opened, firsts);
        row.Width = widest;
        row.Descent = lines[^1].Y + lines[^1].Descent;
    }

    /// <summary>The row as pieces of a paragraph: a line of text can end before each of them that says so.</summary>
    public List<Piece> Cut(RowBox row)
    {
        var pieces = new List<Piece>();
        Cut(row, 0, double.NegativeInfinity, pieces, []);
        return pieces;
    }

    private void Cut(RowBox row, double x, double room, List<Piece> pieces, Dictionary<Atom, (Piece, Piece)> opened)
    {
        for (var i = 0; i < row.Atoms.Count; i++)
        {
            var a = row.Atoms[i];
            bool may = i > 0 && CanBreakBefore(row.Atoms, i), must = i > 0 && (a.BreakBefore || row.Atoms[i - 1].BreakAfter);
            if (a.Box is StructureBox { Node: MathDelimiter } s && a.Box.Width > room && s.Slots is [{ Row: { Atoms.Count: > 2 } inner } slot])
            {
                var (left, right) = (s.Items[0], s.Items[^1]);
                var open = new Piece { Atom = a, Box = left.Box is RowBox ? new GroupBox() : left.Box, Rise = left.Y, X = x + a.X, End = x + a.X + slot.X, MayBreak = may, MustBreak = must };
                pieces.Add(open);
                Cut(inner, x + a.X + slot.X, room, pieces, opened);
                var close = new Piece { Atom = a, Box = right.Box is RowBox ? new GroupBox() : right.Box, Rise = right.Y, X = x + a.X + slot.X + inner.Width, End = x + a.End };
                pieces.Add(close);
                opened[a] = (open, close);
            }
            else pieces.Add(new Piece { Atom = a, Box = a.Box, X = x + a.X, End = x + a.End, Ascent = a.Box.Ascent, Descent = a.Box.Descent, MayBreak = may, MustBreak = must });
        }
    }

    /// <summary>Puts the atoms of a row on their lines; positions stay relative to the row, whose first line is <paramref name="line"/>.</summary>
    private static void Move(RowBox row, int line, double dx, List<RowLine> lines, double[] shift, Dictionary<Atom, int> lineOf, Dictionary<Atom, (Piece Open, Piece Close)> opened, HashSet<Atom> firsts)
    {
        var last = line;
        for (var i = 0; i < row.Atoms.Count; i++)
        {
            var a = row.Atoms[i];
            var pair = opened.TryGetValue(a, out var o);
            var at = pair ? o.Open.Line : lineOf[a];
            var by = shift[at] - dx;
            a.X += by;
            a.Line = at - line;
            for (var k = a.Start; k < a.Start + a.Length; k++)
            {
                row.Stops[k] = k == a.Start && at > last && firsts.Contains(a) ? a.X : row.Stops[k] + by;
                row.StopLines[k] = at - line;
            }
            last = at;
            if (!pair) continue;
            var s = (StructureBox)a.Box;
            last = o.Close.Line;
            Move(s.Slots[0].Row!, at, shift[at], lines, shift, lineOf, opened, firsts);
            var drop = lines[last].Y - lines[at].Y;
            var (bracket, bx, by2) = s.Items[^1];
            if (s.Items.Count > 1 && !ReferenceEquals(bracket, s.Slots[0].Row)) s.Items[^1] = (bracket, bx + shift[last] - shift[at], by2 - drop);
            s.Descent = Math.Max(s.Descent, drop + lines[last].Descent);
        }
        row.Stops[^1] += shift[last] - dx;
        row.StopLines[^1] = last - line;
        var first = lines[line].Y;
        row.Lines = [.. lines.Skip(line).Take(last - line + 1).Select(l => l with { Y = l.Y - first, Left = l.Left - dx })];
    }

    private bool CanBreakBefore(List<Atom> atoms, int i)
    {
        if (Inline || settings.BreakAfterOperator) return atoms[i - 1].Right is MathClass.Relation or MathClass.Binary;
        return atoms[i].Left is MathClass.Relation or MathClass.Binary && atoms[i - 1].Right is not (MathClass.Relation or MathClass.Binary);
    }
}
