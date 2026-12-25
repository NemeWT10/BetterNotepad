using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.Layout;

/// <summary>What the layout needs of positions beyond editing.</summary>
public static class PositionExtensions
{
    /// <summary>The block a path leads to, null when there is none (any more).</summary>
    public static Block? Find(this BlockPath path, Story story)
    {
        if (path.Length == 0 || path.IsContainer || (uint)path[0] >= (uint)story.Blocks.Length) return null;
        var b = story.Blocks[path[0]];
        for (var i = 1; i + 2 < path.Length; i += 3)
        {
            if (b is not Table t || (uint)path[i] >= (uint)t.Rows.Length || (uint)path[i + 1] >= (uint)t.Rows[path[i]].Cells.Length) return null;
            var blocks = t.Rows[path[i]].Cells[path[i + 1]].Blocks;
            if ((uint)path[i + 2] >= (uint)blocks.Length) return null;
            b = blocks[path[i + 2]];
        }
        return b;
    }

    public static Paragraph? Paragraph(this DocPosition p, WordDocument document) => document.Get(p.Story) is { } s ? p.Path.Find(s) as Paragraph : null;

    /// <summary>The same place after blocks were inserted (or, negative, removed) in the story above it.</summary>
    public static BlockPath Shift(this BlockPath path, int blocks)
    {
        if (blocks == 0) return path;
        if (path.Length == 1) return BlockPath.Of(path[0] + blocks);
        var all = new int[path.Length];
        for (var i = 0; i < all.Length; i++) all[i] = path[i];
        all[0] += blocks;
        return BlockPath.Of(all);
    }
}
