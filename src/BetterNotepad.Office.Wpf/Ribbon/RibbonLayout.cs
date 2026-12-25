using System.Windows;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Office.Wpf.Ribbon;

/// <summary>The sizes an item can have.</summary>
internal enum ItemMode
{
    /// <summary>Large icon, label below in one or two lines.</summary>
    Large,
    /// <summary>Small icon and label.</summary>
    Medium,
    /// <summary>Small icon only.</summary>
    Small,
    /// <summary>Icon in a row of two-row groups.</summary>
    Row,
    /// <summary>The same with its label.</summary>
    RowWide,
    /// <summary>Text or number field, with icon and label in front when it stands in a column.</summary>
    Field,
    Check,
    Gallery,
}

/// <summary>Where an item stands in its group. <see cref="LabelWidth"/>: fields below each other start at the same place.</summary>
internal readonly record struct Placement(RibbonItem Item, ItemMode Mode, Rect Box, double LabelWidth = 0);

/// <summary>One way to show a group, as pure geometry: which items stand where at which size.</summary>
internal sealed class GroupLayout
{
    public const double ContentHeight = 66, LabelHeight = 16, SidePadding = 7, FieldGap = 6, GalleryStrip = 22;
    private const double ColumnGap = 2, ClusterGap = 9, IconRow = 28, CaptionHeight = 18, SmallRow = 22;

    public required RibbonGroup Group { get; init; }

    /// <summary>Without the line between groups.</summary>
    public required double Width { get; init; }

    public required IReadOnlyList<Placement> Items { get; init; }

    public IReadOnlyList<(string Text, Point At)> Captions { get; init; } = [];

    /// <summary>The whole group is one button that opens it.</summary>
    public bool IsButton { get; init; }

    /// <summary>The gallery that takes spare room, with the width of one cell.</summary>
    public RibbonItem? Grows { get; init; }

    /// <summary>All ways to show a group, widest first; each is clearly narrower than the one before, except where a group that is kept waits a step.</summary>
    public static GroupLayout[] Steps(RibbonGroup group, RibbonLabels labels, TextScale scale)
    {
        var steps = new List<GroupLayout> { Lay(group, labels, scale, 0) };
        if (group.Blocks is [BigBlock]) return [.. steps]; // hiding a single button behind another one only costs a click
        for (var level = 1; level <= 3; level++)
        {
            var next = level == 3 ? AsButton(group, labels, scale) : Lay(group, labels, scale, level);
            if (next.Width < steps[^1].Width - 6) steps.Add(next);
        }
        // the last step waits: the one before it is there twice
        if (group.Keep && steps[^1].IsButton)
            while (steps.Count is > 1 and < 4) steps.Insert(steps.Count - 1, steps[^2]);
        return [.. steps];
    }

    private static GroupLayout AsButton(RibbonGroup group, RibbonLabels labels, TextScale scale) => new()
    {
        Group = group, Width = LargeWidth(labels[group.Id], true, scale) + SidePadding, Items = [], IsButton = true,
    };

    /// <param name="level">0 = everything as designed, 1 = large buttons become rows with text, 2 = only icons.</param>
    private static GroupLayout Lay(RibbonGroup group, RibbonLabels labels, TextScale scale, int level)
    {
        var items = new List<Placement>();
        var captions = new List<(string, Point)>();
        RibbonItem? grows = null;
        double x = SidePadding;
        var blocks = level == 0 ? group.Blocks : Stacked(group.Blocks);
        for (var i = 0; i < blocks.Length; i++)
        {
            if (i > 0) x += ColumnGap + (blocks[i] is StackBlock && blocks[i - 1] is StackBlock ? 6 : 0);
            switch (blocks[i])
            {
                case BigBlock b:
                    var w = LargeWidth(labels[b.Item.Id], HasArrow(b.Item), scale);
                    items.Add(new Placement(b.Item, ItemMode.Large, new Rect(x, 0, w, ContentHeight)));
                    x += w;
                    break;
                case StackBlock s: x = Column(s, x); break;
                case RowsBlock r: x = Rows(r, x); break;
                case GalleryBlock g:
                    grows = g.Item;
                    var cells = level == 0 ? g.Item.Cells.Min : Math.Max(2, g.Item.Cells.Min - level);
                    var gw = cells * g.Item.Width + GalleryStrip + 4;
                    items.Add(new Placement(g.Item, ItemMode.Gallery, new Rect(x, 0, gw, ContentHeight)));
                    x += gw;
                    break;
            }
        }
        var title = Txt.Width(labels[group.Id], Txt.Small, scale) + 2 * SidePadding + (group.Launcher is null ? 0 : 20);
        var width = Math.Ceiling(Math.Max(x + SidePadding, title));
        // a title wider than the tools: they stand in the middle above it
        var shift = Math.Floor((width - x - SidePadding) / 2);
        return new GroupLayout
        {
            Group = group, Width = width, Grows = grows,
            Items = shift <= 0 ? items : [.. items.Select(p => p with { Box = new Rect(p.Box.X + shift, p.Box.Y, p.Box.Width, p.Box.Height) })],
            Captions = shift <= 0 ? captions : [.. captions.Select(c => (c.Item1, new Point(c.Item2.X + shift, c.Item2.Y)))],
        };

        double Column(StackBlock s, double left)
        {
            var top = s.Caption is null ? 0 : CaptionHeight;
            var rows = s.Caption is null ? 3 : 2;
            var count = Math.Min(rows, s.Items.Length);
            // two rows breathe: a little higher and in the middle
            var height = rows == 2 ? 24 : count >= 3 ? SmallRow : 26;
            var offset = top + (ContentHeight - top - count * height) / 2;
            if (s.Caption is { } c)
            {
                captions.Add((labels[c], new Point(left + 3, CaptionHeight / 2)));
                offset = top;
            }
            for (var from = 0; from < s.Items.Length; from += rows)
            {
                var part = s.Items.Skip(from).Take(rows).ToArray();
                if (from > 0) left += ModeInColumn(part[0]) == ItemMode.Small ? 0 : ColumnGap + 4;
                double column = 0, labelWidth = 0;
                if (level < 2)
                    foreach (var i in part)
                        if (i.Kind is RibbonKind.Spin or RibbonKind.Combo) labelWidth = Math.Max(labelWidth, Txt.Width(labels[i.Id], Txt.Label, scale));
                for (var n = 0; n < part.Length; n++)
                {
                    var i = part[n];
                    var mode = ModeInColumn(i);
                    var w = ItemWidth(i, mode, labels, scale, labelWidth);
                    items.Add(new Placement(i, mode, new Rect(left, offset + n * height, w, height), mode == ItemMode.Field ? labelWidth : 0));
                    column = Math.Max(column, w);
                }
                left += column;
            }
            return s.Caption is { } cap ? Math.Max(left, captions[^1].Item2.X + Txt.Width(labels[cap], Txt.Label, scale) + 4) : left;
        }

        ItemMode ModeInColumn(RibbonItem i) => i.Kind switch
        {
            RibbonKind.Check => ItemMode.Check,
            RibbonKind.Spin or RibbonKind.Combo => ItemMode.Field,
            _ => level < 2 && !i.IconOnly ? ItemMode.Medium : ItemMode.Small,
        };

        double Rows(RowsBlock r, double left)
        {
            var three = level == 2;
            var lines = three ? Partition([.. r.First, .. r.Second]) : [r.First, r.Second];
            double height = three ? SmallRow : IconRow, gap = three ? 0 : 6, y = (ContentHeight - lines.Length * height - (lines.Length - 1) * gap) / 2, right = left;
            foreach (var line in lines)
            {
                var at = left;
                for (var c = 0; c < line.Length; c++)
                {
                    if (c > 0) at += ClusterGap;
                    foreach (var i in line[c])
                    {
                        var mode = RowMode(i);
                        var w = ItemWidth(i, mode, labels, scale, 0) + (mode == ItemMode.Field ? 4 : 0);
                        items.Add(new Placement(i, mode, new Rect(at, y, mode == ItemMode.Field ? w - 4 : w, height)));
                        at += w;
                    }
                }
                right = Math.Max(right, at);
                y += height + gap;
            }
            return right;

            ItemMode RowMode(RibbonItem i) => i.Kind is RibbonKind.Combo or RibbonKind.Spin ? ItemMode.Field : three ? ItemMode.Small : i.Wide && level == 0 ? ItemMode.RowWide : ItemMode.Row;

            // the clusters in their order over three lines, so that the longest line is as short as possible
            RibbonItem[][][] Partition(RibbonItem[][] all)
            {
                var widths = all.Select(c => c.Sum(i => ItemWidth(i, RowMode(i), labels, scale, 0) + 4) + ClusterGap).ToArray();
                var best = (Longest: double.MaxValue, A: 1, B: 2);
                for (var a = 1; a < all.Length; a++)
                    for (var b = a; b <= all.Length; b++)
                    {
                        var longest = Math.Max(widths[..a].Sum(), Math.Max(widths[a..b].Sum(), widths[b..].Sum()));
                        if (longest < best.Longest - 0.5) best = (longest, a, b);
                    }
                return [.. new[] { all[..best.A], all[best.A..best.B], all[best.B..] }.Where(static l => l.Length > 0)];
            }
        }
    }

    /// <summary>Large buttons next to each other become rows below each other; one that stands alone, and the group's main one, stay large.</summary>
    private static RibbonBlock[] Stacked(RibbonBlock[] blocks)
    {
        var result = new List<RibbonBlock>();
        var run = new List<RibbonItem>();
        foreach (var b in blocks)
        {
            if (b is BigBlock { Item.Hero: false } big)
            {
                run.Add(big.Item);
                continue;
            }
            Flush();
            result.Add(b);
        }
        Flush();
        return [.. result];

        void Flush()
        {
            // four large ones make a column and one left over: that one stays large at the front
            if (run.Count % 3 == 1 && (run.Count == 1 || run.Count == 4))
            {
                result.Add(new BigBlock(run[0]));
                run.RemoveAt(0);
            }
            if (run.Count > 0) result.Add(new StackBlock([.. run]));
            run.Clear();
        }
    }

    public static bool HasArrow(RibbonItem i) => i.Popup is not null && i.Kind is not (RibbonKind.Combo or RibbonKind.Gallery);

    public static double LargeWidth(string label, bool arrow, TextScale scale)
    {
        var (a, b) = Txt.TwoLines(label, Txt.Label, scale);
        var w = Math.Max(Txt.Width(a, Txt.Label, scale), b is null ? 0 : Txt.Width(b, Txt.Label, scale) + (arrow ? 12 : 0));
        return Math.Max(50, w + 14);
    }

    public static double ItemWidth(RibbonItem i, ItemMode mode, RibbonLabels labels, TextScale scale, double labelWidth) => mode switch
    {
        ItemMode.Large => LargeWidth(labels[i.Id], HasArrow(i), scale),
        ItemMode.Medium or ItemMode.RowWide => 5 + (mode == ItemMode.RowWide ? 20 : 16) + 6 + Txt.Width(labels[i.Id], Txt.Label, scale) + (HasArrow(i) ? 17 : 7),
        ItemMode.Small or ItemMode.Row => 28 + (HasArrow(i) ? i.Kind == RibbonKind.Menu ? 9 : 13 : 0),
        // the wider part of a column is what counts: icon, label, field
        ItemMode.Field when labelWidth > 0 || i.Kind == RibbonKind.Spin => 22 + (labelWidth > 0 ? labelWidth + FieldGap + 2 : 0) + i.Width,
        ItemMode.Check => 26 + Txt.Width(labels[i.Id], Txt.Label, scale) + 6,
        _ => i.Width,
    };
}

/// <summary>Decides which group shrinks when: step by step, the least important first, all to one step before any goes to the next.</summary>
internal static class AdaptivePlan
{
    /// <param name="widths">Per group the widths of its steps, widest first.</param>
    /// <param name="ranks">Per group its rank; lower shrinks first, equal ranks from the right.</param>
    /// <returns>Per group the step to show. When even the narrowest steps are too wide they are returned all the same.</returns>
    public static int[] Fit(double available, IReadOnlyList<double[]> widths, IReadOnlyList<int> ranks)
    {
        var levels = new int[widths.Count];
        var total = widths.Sum(static w => w[0]);
        var order = Enumerable.Range(0, widths.Count).OrderBy(i => ranks[i]).ThenByDescending(static i => i).ToArray();
        for (var level = 1; total > available; level++)
        {
            var any = false;
            foreach (var g in order)
            {
                if (level >= widths[g].Length) continue;
                any = true;
                total += widths[g][level] - widths[g][levels[g]];
                levels[g] = level;
                if (total <= available) return levels;
            }
            if (!any) break;
        }
        return levels;
    }
}
