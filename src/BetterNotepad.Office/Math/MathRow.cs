using System.Collections.Immutable;

namespace BetterNotepad.Office.Equations;

/// <summary>
/// A sequence of runs and structures: the content of a numerator, a cell, a whole equation (m:e, m:num, m:oMath…). Places in it
/// are counted flat: one per UTF-16 unit of text, one per structure, whatever the runs are cut into.
/// </summary>
public sealed class MathRow
{
    public static readonly MathRow Empty = new([]);

    private int _length = -1;

    public MathRow(params ImmutableArray<MathNode> items) => Items = items;

    public static MathRow Of(string text) => text.Length == 0 ? Empty : new MathRow([new MathRun(text)]);

    public static MathRow Of(string text, MathRunStyle style) => text.Length == 0 ? Empty : new MathRow([new MathRun(text, style, MathTextProps.Default)]);

    public ImmutableArray<MathNode> Items { get; }

    /// <summary>m:argSz: script size correction, −2…2.</summary>
    public int? ArgSize { get; init; }

    /// <summary>m:ctrlPr of the argument as XML.</summary>
    public string? Ctrl { get; init; }

    public int Length
    {
        get
        {
            if (_length < 0) _length = Items.Sum(i => i.Length);
            return _length;
        }
    }

    public bool IsEmpty => Length == 0;

    /// <summary>The node that covers the place after <paramref name="offset"/> and where it begins; null at the end.</summary>
    public (MathNode? Node, int Start) NodeAt(int offset)
    {
        var at = 0;
        foreach (var n in Items)
        {
            if (offset < at + n.Length && offset >= at) return (n, at);
            at += n.Length;
        }
        return (null, at);
    }

    public MathStructure? StructureAt(int offset) => NodeAt(offset).Node as MathStructure;

    /// <summary>The character right after <paramref name="offset"/>, '\0' for a structure or the end.</summary>
    public char CharAt(int offset) => offset >= 0 && NodeAt(offset) is (MathRun r, var start) ? r.Text[offset - start] : '\0';

    /// <summary>The run whose format typed text takes on: the one before the place, else the one after it.</summary>
    public MathRun? RunNear(int offset)
    {
        if (offset > 0 && NodeAt(offset - 1).Node is MathRun before) return before;
        if (NodeAt(offset).Node is MathRun after) return after;
        for (var i = offset - 1; i >= 0; i--)
            if (NodeAt(i).Node is MathRun r) return r;
        return Items.OfType<MathRun>().FirstOrDefault();
    }

    public MathRow With(ImmutableArray<MathNode> items) => new(items) { ArgSize = ArgSize, Ctrl = Ctrl };

    /// <summary>The nodes between two places; runs are cut.</summary>
    public ImmutableArray<MathNode> Slice(int from, int to)
    {
        if (from <= 0 && to >= Length) return Items;
        var b = ImmutableArray.CreateBuilder<MathNode>();
        var at = 0;
        foreach (var n in Items)
        {
            int start = at, end = at += n.Length;
            if (end <= from || start >= to) continue;
            b.Add(n is MathRun r && (start < from || end > to) ? Cut(r, Math.Max(0, from - start), Math.Min(r.Length, to - start)) : n);
        }
        return b.ToImmutable();
    }

    private static MathRun Cut(MathRun r, int from, int to) => r with
    {
        Text = r.Text[from..to],
        Style = from > 0 && (r.Style.Break || r.Style.Align) ? r.Style with { Break = false, BreakAlign = null, Align = false } : r.Style,
    };

    /// <summary>This row with the part between two places replaced; runs of the same format that now touch are joined.</summary>
    public MathRow Replace(int from, int to, params ReadOnlySpan<MathNode> middle)
    {
        var b = ImmutableArray.CreateBuilder<MathNode>();
        foreach (var n in Slice(0, from)) Join(b, n);
        foreach (var n in middle) Join(b, n);
        foreach (var n in Slice(to, Length)) Join(b, n);
        return With(b.ToImmutable());
    }

    public MathRow Insert(int at, params ReadOnlySpan<MathNode> nodes) => Replace(at, at, nodes);

    private static void Join(ImmutableArray<MathNode>.Builder b, MathNode n)
    {
        if (n is MathRun { Length: 0 }) return;
        if (n is MathRun r && b.Count > 0 && b[^1] is MathRun last && last.SameFormat(r)) b[^1] = last with { Text = last.Text + r.Text };
        else b.Add(n);
    }

    /// <summary>The same row with neighbouring runs of one format joined.</summary>
    public MathRow Joined()
    {
        for (var i = 1; i < Items.Length; i++)
            if (Items[i] is MathRun r && Items[i - 1] is MathRun last && last.SameFormat(r)) return Replace(0, 0);
        return this;
    }

    /// <summary>The characters of the row; a structure is U+FFFC.</summary>
    public string PlainText() => string.Concat(Items.Select(i => i is MathRun r ? r.Text : "\uFFFC"));

    public override string ToString() => PlainText();
}

public enum MathJustification { CenterGroup, Center, Left, Right }

/// <summary>
/// A whole equation: m:oMath in a line of text (one line, <see cref="Display"/> false) or m:oMathPara, a paragraph of equations
/// (one per line, usually just one).
/// </summary>
public sealed record MathEquation
{
    public MathEquation(params ImmutableArray<MathRow> lines) => Lines = lines.IsDefaultOrEmpty ? [MathRow.Empty] : lines;

    public ImmutableArray<MathRow> Lines { get; init; }

    public bool Display { get; init; }

    /// <summary>m:jc; null = the document's default (centered as a group).</summary>
    public MathJustification? Justification { get; init; }

    /// <summary>Unknown children of m:oMathPara (before the equations) as XML.</summary>
    public string? Extra { get; init; }

    public bool IsEmpty => Lines.All(l => l.IsEmpty);

    /// <summary>The size its runs ask for (w:sz) in points, null when they leave it to the paragraph.</summary>
    public double? FontSize => Lines.Select(SizeOf).FirstOrDefault(s => s is not null);

    private static double? SizeOf(MathRow row)
    {
        foreach (var n in row.Items)
        {
            if (n is MathRun r && r.Props.Size is { } s) return s;
            if (n is MathStructure st)
                foreach (var slot in st.Slots)
                    if (SizeOf(slot) is { } inner) return inner;
        }
        return null;
    }
}

/// <summary>What the document says about its equations (m:mathPr in settings.xml).</summary>
public sealed record MathSettings
{
    public static readonly MathSettings Default = new();

    public string Font { get; init; } = "Cambria Math";
    public MathJustification Justification { get; init; } = MathJustification.CenterGroup;

    /// <summary>Indent of the continuation lines of a broken equation, points.</summary>
    public double WrapIndent { get; init; } = 72;

    /// <summary>Continuation lines stand at the right margin instead.</summary>
    public bool WrapRight { get; init; }

    /// <summary>m:brkBin: the operator at a break ends the line (true) instead of starting the next one; <see cref="RepeatOperator"/> does both.</summary>
    public bool BreakAfterOperator { get; init; }
    public bool RepeatOperator { get; init; }

    /// <summary>m:brkBinSub: what a repeated minus becomes: "--", "-+" or "+-".</summary>
    public string RepeatedMinus { get; init; } = "--";

    /// <summary>m:smallFrac: fractions of display equations as small as in a line of text.</summary>
    public bool SmallFractions { get; init; }

    /// <summary>m:intLim / m:naryLim: limits above and below when the operator does not say.</summary>
    public bool IntegralLimitsUnderOver { get; init; }
    public bool NaryLimitsUnderOver { get; init; } = true;

    public double LeftMargin { get; init; }
    public double RightMargin { get; init; }

    /// <summary>As PowerPoint sets equations where it differs from Word: brackets around lines of equations are as high as the lines, two spaces behind a comma are a wide gap.</summary>
    public bool IsPresentation { get; init; }

    /// <summary>What counts in presentations: they have no settings for equations.</summary>
    public static readonly MathSettings Presentation = new() { WrapIndent = 0, IsPresentation = true };
}
