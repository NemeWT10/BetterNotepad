using System.Collections.Immutable;

namespace BetterNotepad.Office.Equations;

/// <summary>A piece of an equation inside a <see cref="MathRow"/>: a run of characters or a structure. Immutable; an edit makes new nodes and shares the rest.</summary>
public abstract record MathNode
{
    /// <summary>How many caret places it takes in its row: the UTF-16 units of a run, 1 for everything else.</summary>
    public abstract int Length { get; }
}

/// <summary>m:scr: which alphabet the letters of a run come from.</summary>
public enum MathAlphabet { Roman, Script, Fraktur, DoubleStruck, SansSerif, Monospace }

/// <summary>m:sty: the face of letters. Italic is what Word uses when nothing is said.</summary>
public enum MathFace { Italic, Plain, Bold, BoldItalic }

/// <summary>The math properties of a run (m:rPr).</summary>
public sealed record MathRunStyle
{
    public static readonly MathRunStyle Default = new();
    public static readonly MathRunStyle Upright = new() { Face = MathFace.Plain };
    public static readonly MathRunStyle Text = new() { Normal = true };

    public MathAlphabet Alphabet { get; init; }
    public MathFace Face { get; init; }

    /// <summary>m:nor: ordinary text inside the equation (its own font, spaces kept, no math spacing).</summary>
    public bool Normal { get; init; }

    /// <summary>m:lit: characters stand for themselves when the equation is built up ("/" is no fraction).</summary>
    public bool Literal { get; init; }

    /// <summary>m:brk: the line breaks before this run (its operator).</summary>
    public bool Break { get; init; }

    /// <summary>m:alnAt of the break: which operator of the first line the new line is aligned to.</summary>
    public int? BreakAlign { get; init; }

    /// <summary>m:aln: equations of the paragraph are aligned at this operator.</summary>
    public bool Align { get; init; }

    /// <summary>Unknown children of m:rPr as XML.</summary>
    public string? Extra { get; init; }
}

/// <summary>The ordinary text properties of a run (w:rPr): kept as XML, the parts that show are read out.</summary>
public sealed record MathTextProps
{
    public static readonly MathTextProps Default = new() { Raw = "<w:rPr><w:rFonts w:ascii=\"Cambria Math\" w:hAnsi=\"Cambria Math\"/></w:rPr>" };
    public static readonly MathTextProps None = new();

    /// <summary>The whole w:rPr element, null when the run has none.</summary>
    public string? Raw { get; init; }

    /// <summary>w:sz in points.</summary>
    public double? Size { get; init; }

    /// <summary>w:color as RRGGBB, null for none and "auto".</summary>
    public string? Color { get; init; }

    /// <summary>w:highlight's name or the fill of w:shd as RRGGBB.</summary>
    public string? Highlight { get; init; }

    /// <summary>w:rFonts, only of interest for m:nor runs.</summary>
    public string? Font { get; init; }

    public bool Bold { get; init; }
    public bool Italic { get; init; }
    public bool Underline { get; init; }
    public bool Strike { get; init; }
}

/// <summary>Characters with one style (m:r). A line break inside (w:br) is "\n", a tab "\t".</summary>
public sealed record MathRun(string Text, MathRunStyle Style, MathTextProps Props) : MathNode
{
    public MathRun(string text) : this(text, MathRunStyle.Default, MathTextProps.Default) { }

    public override int Length => Text.Length;

    public bool SameFormat(MathRun other) => Style == other.Style && Props == other.Props && !other.Style.Break && !other.Style.Align;
}

/// <summary>
/// An element of the equation that is not math: bookmarks, comment ranges, tracked insertions, runs with something unknown in
/// them. Written back as it was. What can be shown of it is <see cref="Shown"/>; the others take no room.
/// </summary>
public sealed record MathRaw(string Xml, MathRow? Shown) : MathNode
{
    public override int Length => 1;
}

/// <summary>Everything with places to fill: a fraction, a root, a matrix. The places are rows in <see cref="Slots"/>, in reading order.</summary>
public abstract record MathStructure : MathNode
{
    public override int Length => 1;

    public ImmutableArray<MathRow> Slots { get; init; } = [];

    /// <summary>m:ctrlPr as XML (the text properties of the bar, the brackets…).</summary>
    public string? Ctrl { get; init; }

    /// <summary>Unknown children of the property element as XML.</summary>
    public string? Extra { get; init; }

    public MathStructure WithSlot(int index, MathRow row) => this with { Slots = Slots.SetItem(index, row) };
}

/// <summary>m:type of a fraction: with a bar, slanted, in one line, without a bar (binomials).</summary>
public enum FractionKind { Bar, Skewed, Linear, NoBar }

/// <summary>m:f. Slots: numerator, denominator.</summary>
public sealed record MathFraction : MathStructure
{
    public MathFraction(MathRow numerator, MathRow denominator, FractionKind kind = FractionKind.Bar)
    {
        Slots = [numerator, denominator];
        Kind = kind;
    }

    public FractionKind Kind { get; init; }
    public MathRow Numerator => Slots[0];
    public MathRow Denominator => Slots[1];
}

public enum ScriptKind { Sub, Sup, SubSup, Pre }

/// <summary>m:sSub, m:sSup, m:sSubSup (slots: base, then the scripts) and m:sPre (slots: sub, sup, base).</summary>
public sealed record MathScript : MathStructure
{
    private MathScript(ScriptKind kind, ImmutableArray<MathRow> slots)
    {
        Kind = kind;
        Slots = slots;
    }

    public static MathScript Sub(MathRow b, MathRow sub) => new(ScriptKind.Sub, [b, sub]);
    public static MathScript Sup(MathRow b, MathRow sup) => new(ScriptKind.Sup, [b, sup]);
    public static MathScript SubSup(MathRow b, MathRow sub, MathRow sup) => new(ScriptKind.SubSup, [b, sub, sup]);
    public static MathScript Pre(MathRow sub, MathRow sup, MathRow b) => new(ScriptKind.Pre, [sub, sup, b]);

    public ScriptKind Kind { get; }

    /// <summary>m:alnScr: both scripts start at the same place.</summary>
    public bool AlignScripts { get; init; }

    public MathRow Base => Kind == ScriptKind.Pre ? Slots[2] : Slots[0];
    public MathRow? Subscript => Kind switch { ScriptKind.Sup => null, ScriptKind.Pre => Slots[0], _ => Slots[1] };
    public MathRow? Superscript => Kind switch { ScriptKind.Sub => null, ScriptKind.SubSup => Slots[2], _ => Slots[1] };
}

/// <summary>m:rad. Slots: degree, content.</summary>
public sealed record MathRadical : MathStructure
{
    public MathRadical(MathRow content)
    {
        Slots = [MathRow.Empty, content];
        HideDegree = true;
    }

    public MathRadical(MathRow degree, MathRow content) => Slots = [degree, content];

    public bool HideDegree { get; init; }
    public MathRow Degree => Slots[0];
    public MathRow Content => Slots[1];
}

/// <summary>m:nary: a sum, a product, an integral… Slots: lower limit, upper limit, operand.</summary>
public sealed record MathNary : MathStructure
{
    public MathNary(string symbol, MathRow sub, MathRow sup, MathRow operand)
    {
        Symbol = symbol;
        Slots = [sub, sup, operand];
    }

    public string Symbol { get; init; }

    /// <summary>m:limLoc: limits above and below (true), beside (false), what the document says (null).</summary>
    public bool? LimitsUnderOver { get; init; }

    public bool Grow { get; init; }
    public bool HideSub { get; init; }
    public bool HideSup { get; init; }
    public MathRow Lower => Slots[0];
    public MathRow Upper => Slots[1];
    public MathRow Operand => Slots[2];
}

/// <summary>m:d: brackets around one or more parts. "" as a bracket = none on that side.</summary>
public sealed record MathDelimiter : MathStructure
{
    public MathDelimiter(string begin, string end, params ImmutableArray<MathRow> parts)
    {
        Begin = begin;
        End = end;
        Slots = parts;
    }

    public string Begin { get; init; }
    public string End { get; init; }
    public string Separator { get; init; } = "|";
    public bool Grow { get; init; } = true;

    /// <summary>m:shp: brackets as tall as their content exactly (match) instead of centered on the axis.</summary>
    public bool MatchShape { get; init; }
}

/// <summary>m:func. Slots: name, argument.</summary>
public sealed record MathFunction : MathStructure
{
    public MathFunction(MathRow name, MathRow argument) => Slots = [name, argument];

    public MathRow Name => Slots[0];
    public MathRow Argument => Slots[1];
}

/// <summary>m:limLow and m:limUpp. Slots: base, limit.</summary>
public sealed record MathLimit : MathStructure
{
    public MathLimit(MathRow @base, MathRow limit, bool upper)
    {
        Slots = [@base, limit];
        Upper = upper;
    }

    public bool Upper { get; init; }
    public MathRow Base => Slots[0];
    public MathRow Limit => Slots[1];
}

/// <summary>m:acc: a mark over the content (a combining character).</summary>
public sealed record MathAccent : MathStructure
{
    public MathAccent(string mark, MathRow content)
    {
        Mark = mark;
        Slots = [content];
    }

    public string Mark { get; init; }
}

/// <summary>m:bar: a line over or under the content.</summary>
public sealed record MathBar : MathStructure
{
    public MathBar(MathRow content, bool top)
    {
        Slots = [content];
        Top = top;
    }

    public bool Top { get; init; }
}

/// <summary>m:groupChr: a stretched brace, bracket or arrow over or under the content.</summary>
public sealed record MathGroupCharacter : MathStructure
{
    public MathGroupCharacter(string mark, MathRow content, bool top)
    {
        Mark = mark;
        Slots = [content];
        Top = top;
        JustifyTop = !top;
    }

    public string Mark { get; init; }

    /// <summary>m:pos: the character stands over the content.</summary>
    public bool Top { get; init; }

    /// <summary>m:vertJc: the line's baseline is that of the upper part (the content under a character, or the character over it).</summary>
    public bool JustifyTop { get; init; }
}

/// <summary>m:box: a group that behaves as one (operator emulator, no break inside).</summary>
public sealed record MathBox : MathStructure
{
    public MathBox(MathRow content) => Slots = [content];

    public bool OperatorEmulator { get; init; }
    public bool NoBreak { get; init; }
    public bool Differential { get; init; }
    public bool Break { get; init; }
    public int? BreakAlign { get; init; }
    public bool Align { get; init; }
}

/// <summary>m:borderBox: a frame around the content, sides can be hidden and lines drawn through.</summary>
public sealed record MathBorderBox : MathStructure
{
    public MathBorderBox(MathRow content) => Slots = [content];

    public bool HideTop { get; init; }
    public bool HideBottom { get; init; }
    public bool HideLeft { get; init; }
    public bool HideRight { get; init; }
    public bool StrikeHorizontal { get; init; }
    public bool StrikeVertical { get; init; }
    public bool StrikeRising { get; init; }
    public bool StrikeFalling { get; init; }
}

/// <summary>m:phant: content that takes room without showing, or shows without taking room.</summary>
public sealed record MathPhantom : MathStructure
{
    public MathPhantom(MathRow content) => Slots = [content];

    public bool Show { get; init; } = true;
    public bool ZeroWidth { get; init; }
    public bool ZeroAscent { get; init; }
    public bool ZeroDescent { get; init; }
    public bool Transparent { get; init; }
}

public enum MathAlign { Center, Left, Right }

/// <summary>m:baseJc: which part of a matrix or equation array sits on the line.</summary>
public enum MathVertical { Center, Top, Bottom }

/// <summary>m:m. Slots: the cells row by row, always a full rectangle of <see cref="Columns"/> columns.</summary>
public sealed record MathMatrix : MathStructure
{
    public MathMatrix(int columns, ImmutableArray<MathRow> cells)
    {
        Columns = Math.Max(1, columns);
        Slots = cells;
    }

    public int Columns { get; init; }
    public int Rows => (Slots.Length + Columns - 1) / Columns;

    /// <summary>The alignment of each column; missing ones are centered.</summary>
    public ImmutableArray<MathAlign> ColumnAlign { get; init; } = [];

    public MathVertical Vertical { get; init; }
    public bool HidePlaceholders { get; init; }

    /// <summary>m:rSpRule / m:rSp, m:cGpRule / m:cGp, m:cSp: 0 single, 1 one and a half, 2 double, 3 exactly (twips), 4 multiple (half lines / half ems).</summary>
    public int? RowRule { get; init; }
    public int? RowSpacing { get; init; }
    public int? GapRule { get; init; }
    public int? Gap { get; init; }
    public int? MinColumnWidth { get; init; }

    public MathRow Cell(int row, int column) => Slots[row * Columns + column];

    public MathAlign AlignOf(int column) => column < ColumnAlign.Length ? ColumnAlign[column] : MathAlign.Center;
}

/// <summary>m:eqArr: equations over each other. "&amp;" characters in them are the places to align at.</summary>
public sealed record MathArray : MathStructure
{
    public MathArray(params ImmutableArray<MathRow> lines) => Slots = lines;

    public MathVertical Vertical { get; init; }

    /// <summary>m:maxDist: the array takes the whole line (numbered equations: "#" separates the number).</summary>
    public bool MaxDistribution { get; init; }

    public bool ObjectDistribution { get; init; }
    public int? RowRule { get; init; }
    public int? RowSpacing { get; init; }
}
