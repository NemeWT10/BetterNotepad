using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.Layout;

/// <summary>Space between paragraphs and what their borders take.</summary>
internal static class ParagraphSpacing
{
    /// <summary>"Automatic" space (from web pages).</summary>
    private const double Auto = 14;

    public static double Before(ParaFormat f, bool first) => f.Props.SpaceBeforeAuto == true ? first ? 0 : Auto : f.Props.SpaceBeforeLines is { } l and > 0 ? l / 100.0 * 12 : f.SpaceBefore;

    public static double After(ParaFormat f) => f.Props.SpaceAfterAuto == true ? Auto : f.Props.SpaceAfterLines is { } l and > 0 ? l / 100.0 * 12 : f.SpaceAfter;

    /// <summary>
    /// The space after the upper paragraph plus what the space before the lower one has over it; "no space between paragraphs of
    /// the same style" takes away only the part of the paragraph that asks for it.
    /// </summary>
    public static double Between(LayoutContext x, ParaFormat? above, ParaFormat below) => Parts(x, above, below) is var (after, before) ? after + before : 0;

    /// <summary>The same in two parts: a drawing anchored in the lower paragraph is placed from between them.</summary>
    public static (double After, double Before) Parts(LayoutContext x, ParaFormat? above, ParaFormat below)
    {
        if (above is null) return (0, Before(below, false));
        double after, before;
        if (x.Settings.CompatFlags.Contains("doNotUseHTMLParagraphAutoSpacing"))
        {
            // both count in full; automatic space means the plain numbers written next to it
            after = above.SpaceAfter;
            before = below.SpaceBefore;
        }
        else
        {
            after = After(above);
            before = Math.Max(0, Before(below, false) - after);
        }
        var same = above.StyleId == below.StyleId;
        return (same && above.ContextualSpacing ? 0 : after, same && below.ContextualSpacing ? 0 : before);
    }

    /// <summary>Which borders the paragraph shows (paragraphs with the same ones share a box) and the room they take above and below its lines.</summary>
    public static (double Top, double Bottom) Borders(LayoutContext x, PlacedParagraph? above, PlacedParagraph item, IReadOnlyList<Block> blocks, int block, bool start)
    {
        var b = item.Text.Format.Props.Borders;
        if (b is null) return (0, 0);
        double top = 0, bottom = 0;
        if (above is not null && start && above.Block == block - 1 && Joined(above.Text.Format, item.Text.Format))
        {
            item.JoinsAbove = true;
            if (b.Between is { Visible: true } m)
            {
                item.BorderBetween = m;
                top = Room(m) + m.Space;
            }
        }
        else if (b.Top is { Visible: true } t && start)
        {
            item.BorderTop = t;
            top = Room(t);
        }
        var next = block + 1 < blocks.Count && blocks[block + 1] is Paragraph p ? x.Styles.Resolve(p.Props, item.Text.Table) : null;
        if ((next is null || !Joined(item.Text.Format, next)) && b.Bottom is { Visible: true } u)
        {
            item.BorderBottom = u;
            bottom = Room(u);
        }
        return (top, bottom);
    }

    /// <summary>How far a side border stands outside of the text, with its thickness.</summary>
    public static double Outside(WBorder? b) => b is { Visible: true } ? b.Space + SideGap + BorderMath.Thickness(b) : 0;

    /// <summary>Word keeps this much between text and side borders, besides the space given; shading reaches as far.</summary>
    public const double SideGap = 1.5;

    private static double Room(WBorder b) => b.Space + BorderMath.Thickness(b);

    /// <summary>Two paragraphs one under the other are in one box when borders and indents agree.</summary>
    private static bool Joined(ParaFormat a, ParaFormat b) =>
        a.Props.Borders == b.Props.Borders && a.IndentStart == b.IndentStart && a.IndentEnd == b.IndentEnd && Math.Min(0, a.IndentFirst) == Math.Min(0, b.IndentFirst);
}

/// <summary>How thick border styles are and which of two meeting ones shows.</summary>
internal static class BorderMath
{
    /// <summary>All lines and gaps of a style together, in points.</summary>
    public static double Thickness(WBorder? b)
    {
        if (b is not { Visible: true }) return 0;
        var w = b.Size / 8.0;
        return b.Style switch
        {
            "double" or "doubleWave" => w * 3,
            "triple" => w * 5,
            "thinThickSmallGap" or "thickThinSmallGap" => w + 1.5,
            "thinThickThinSmallGap" => w + 3,
            "thinThickMediumGap" or "thickThinMediumGap" => w * 2,
            "thinThickThinMediumGap" => w * 3,
            "thinThickLargeGap" or "thickThinLargeGap" => w + 2.25,
            "thinThickThinLargeGap" => w + 5.25,
            _ => w,
        };
    }

    /// <summary>Of two borders at the same edge the heavier one shows; "none" gives way to any line.</summary>
    public static WBorder? Stronger(WBorder? a, WBorder? b)
    {
        if (a is not { Visible: true }) return b is { Visible: true } ? b : a ?? b;
        if (b is not { Visible: true }) return a;
        double wa = Weight(a), wb = Weight(b);
        if (wa != wb) return wa > wb ? a : b;
        return (b.Color.Rgb?.Luma ?? 0) < (a.Color.Rgb?.Luma ?? 0) ? b : a;

        static double Weight(WBorder x) => x.Style switch { "double" => 2, "triple" => 3, _ => 1 } * Math.Max(1, x.Size);
    }
}
