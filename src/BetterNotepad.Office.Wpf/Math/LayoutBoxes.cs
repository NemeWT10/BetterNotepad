using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Wpf.Fonts;

namespace BetterNotepad.Office.Wpf.Equations;

/// <summary>A laid out part of an equation. Measures are points around a baseline that starts at (0, 0); up is positive for Ascent.</summary>
internal abstract class LayoutBox
{
    public double Width;
    public double Ascent;
    public double Descent;

    /// <summary>How far the top of slanted content leans over its right edge; part of <see cref="Width"/> of rows, not of glyphs.</summary>
    public double Italic;

    public double Height => Ascent + Descent;

    /// <param name="p">Collects what is drawn.</param>
    /// <param name="x">Left edge.</param>
    /// <param name="y">Baseline, down positive.</param>
    public abstract void Paint(MathPainter p, double x, double y);
}

/// <summary>One glyph.</summary>
internal sealed class GlyphBox : LayoutBox
{
    public readonly MathFont Font;
    public readonly ushort Glyph;
    public readonly double Size;
    public readonly Color Color;
    /// <summary>The character it shows; 0 = none of its own (parts of brackets, larger forms).</summary>
    public int Code { get; set; }

    public GlyphBox(MathFont font, ushort glyph, double size, Color color)
    {
        Font = font;
        Glyph = glyph;
        Size = size;
        Color = color;
        var ink = font.Ink(glyph);
        Width = font.Advance(glyph) * size;
        Ascent = ink.Top * size;
        Descent = -ink.Bottom * size;
        Italic = font.Italic(glyph) * size;
    }

    public override void Paint(MathPainter p, double x, double y) => p.Glyph(Font.Face, Glyph, Size, Color, x, y, Code);
}

/// <summary>A filled bar: fraction lines, roots, frames.</summary>
internal sealed class RuleBox : LayoutBox
{
    private readonly Color _color;

    public RuleBox(double width, double height, Color color)
    {
        Width = width;
        Ascent = height;
        _color = color;
    }

    public override void Paint(MathPainter p, double x, double y) => p.Rule(new Rect(x, y - Ascent, Width, Ascent), _color);
}

/// <summary>A straight line from the lower left corner to the upper right one, or down the other way: strikes.</summary>
internal sealed class StrokeBox(double fromX, double fromY, double toX, double toY, double thickness, Color color) : LayoutBox
{
    public override void Paint(MathPainter p, double x, double y) => p.Stroke(new Point(x + fromX, y - fromY), new Point(x + toX, y - toY), thickness, color);
}

/// <summary>Boxes placed around a common baseline.</summary>
internal class GroupBox : LayoutBox
{
    public readonly List<(LayoutBox Box, double X, double Y)> Items = [];

    /// <summary>Places a box, <paramref name="y"/> points above the baseline, and grows to hold it.</summary>
    public void Add(LayoutBox box, double x, double y)
    {
        Items.Add((box, x, y));
        Ascent = Math.Max(Ascent, box.Ascent + y);
        Descent = Math.Max(Descent, box.Descent - y);
        Width = Math.Max(Width, x + box.Width);
    }

    public override void Paint(MathPainter p, double x, double y)
    {
        foreach (var (box, bx, by) in Items) box.Paint(p, x + bx, y - by);
    }
}

/// <summary>A fraction, root, matrix…: its slots are found again by the editor.</summary>
internal sealed class StructureBox(MathStructure node) : GroupBox
{
    public readonly MathStructure Node = node;
    public readonly (RowBox? Row, double X, double Y)[] Slots = new (RowBox?, double, double)[node.Slots.Length];

    /// <summary>The class of what stands at its left and right edge, for the space to its neighbours.</summary>
    public MathClass Left = MathClass.Ordinary, Right = MathClass.Ordinary;

    public bool Hidden;

    /// <summary>Its brackets, sign or operator are bigger than in a line of text.</summary>
    public bool Grown;

    public void Slot(int index, RowBox row, double x, double y)
    {
        Slots[index] = (row, x, y);
        Add(row, x, y);
    }

    public override void Paint(MathPainter p, double x, double y)
    {
        if (!Hidden) base.Paint(p, x, y);
        else if (p.ShowsHidden) p.Faded(() => base.Paint(p, x, y));
    }
}

/// <summary>What fills an empty slot: the dotted box to click on.</summary>
internal sealed class PlaceholderBox : LayoutBox
{
    private readonly LayoutBox? _glyph;
    private readonly Color _color;

    public PlaceholderBox(MathFont font, double size, Color color)
    {
        _color = Color.FromArgb((byte)(color.A * 0.62), color.R, color.G, color.B);
        var g = font.Face.GlyphOf(0x2B1A);
        if (g != 0) _glyph = new GlyphBox(font, g, size, _color);
        Width = _glyph?.Width ?? size * 0.6;
        Ascent = _glyph?.Ascent ?? size * 0.62;
        Descent = _glyph?.Descent ?? 0;
    }

    public override void Paint(MathPainter p, double x, double y)
    {
        if (!p.ShowsPlaceholders) return;
        if (_glyph is not null) _glyph.Paint(p, x, y);
        else p.Frame(new Rect(x + 0.05 * Width, y - Ascent, 0.9 * Width, Ascent + Descent), _color);
    }
}

/// <summary>One thing in a row: a character (with its accents) or a structure.</summary>
internal sealed class Atom
{
    public required LayoutBox Box;
    public MathClass Left, Right;

    /// <summary>Its places in the row: from Start, Length units.</summary>
    public int Start, Length;

    /// <summary>Slanted letters lean over what follows, unless that leans too.</summary>
    public bool Slanted;

    /// <summary>"&amp;" and "#" of an equation array: takes no room.</summary>
    public bool IsMark;

    public bool IsSpace;
    public bool IsText;
    public int CodePoint;
    public bool BreakBefore, BreakAfter, AlignAt;
    public string? Highlight;

    /// <summary>Space in front of it (between classes), its left edge, and the line it is on after breaking.</summary>
    public double Before, X;
    public int Line;

    public double End => X + Box.Width;
}

/// <summary>A laid out <see cref="MathRow"/>: knows where every place of the row is, for the caret and for clicks.</summary>
internal sealed class RowBox : LayoutBox
{
    public required MathRow Row;
    public required MathStyle Style;
    public List<Atom> Atoms = [];
    public LayoutBox? Placeholder;

    /// <summary>Text height around the baseline even when the row is empty: caret and selection.</summary>
    public double TextAscent, TextDescent;

    /// <summary>x of every place 0…Length of the row and the line it is on.</summary>
    public double[] Stops = [0];
    public int[] StopLines = [0];

    /// <summary>Lines of a broken row: baseline (down, the first is 0), left edge, width, extent.</summary>
    public List<RowLine> Lines = [];

    public LayoutBox? BoxAt(int offset)
    {
        foreach (var a in Atoms)
            if (a.Start == offset) return a.Box;
        return null;
    }

    public Atom? AtomAt(int offset)
    {
        foreach (var a in Atoms)
            if (a.Start <= offset && offset < a.Start + a.Length) return a;
        return null;
    }

    public double LineY(int line) => line < Lines.Count ? Lines[line].Y : 0;

    public override void Paint(MathPainter p, double x, double y)
    {
        Placeholder?.Paint(p, x, y);
        foreach (var a in Atoms)
        {
            var ay = y + LineY(a.Line);
            if (a.Highlight is { } h && MathPainter.Highlight(h) is { } fill) p.Rule(new Rect(x + a.X, ay - TextAscent, a.Box.Width, TextAscent + TextDescent), fill);
            a.Box.Paint(p, x + a.X, ay);
        }
    }
}

/// <summary>One line of a row that was broken.</summary>
internal readonly record struct RowLine(double Y, double Left, double Width, double Ascent, double Descent);

/// <summary>
/// Display, text, script, script of a script; cramped = no room above (denominators, roots). <see cref="Full"/>: inside a
/// display equation fractions do not make their parts smaller, however deep they are.
/// </summary>
internal readonly record struct MathStyle(int Level, bool Cramped = false, bool Full = false)
{
    public static readonly MathStyle Display = new(0, false, true), Text = new(1);

    public bool IsDisplay => Level == 0;

    public MathStyle Sup => this with { Level = Level <= 1 ? 2 : 3 };
    public MathStyle Sub => Sup;
    public MathStyle Numerator => this with { Level = Full ? Math.Max(1, Level) : Math.Min(3, Level + 1) };
    public MathStyle Denominator => Numerator.Cramp;
    public MathStyle Cramp => this with { Cramped = true };

    /// <summary>1 for script, 2 for script of a script: which glyph form to take.</summary>
    public int ScriptLevel => Math.Max(0, Level - 1);

    /// <summary>m:argSz: that many steps bigger or smaller, from display to script of a script.</summary>
    public MathStyle Shift(int steps) => Math.Clamp(Level - steps, 0, 3) is var level && level == Level ? this : new MathStyle(level, Cramped, level == 0);
}
