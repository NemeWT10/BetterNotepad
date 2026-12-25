using System.Collections.Immutable;
using System.Globalization;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

/// <summary>Remembers the places of the drawings with text for one version of a document. All versions share one: they are asked for one after the other.</summary>
internal sealed class BoxIndexCache
{
    internal sealed record Index(Story Body, ImmutableDictionary<StoryId, Story> Stories, Dictionary<long, DocPosition> Places);

    /// <summary>Replaced as a whole: the layout asks from other threads.</summary>
    internal volatile Index? Current;

    // it is no part of what a document is: two versions are equal or not without it
    public override bool Equals(object? obj) => obj is BoxIndexCache;

    public override int GetHashCode() => 0;
}

/// <summary>
/// Text boxes as texts of the document. Their blocks live in the drawing (<see cref="DrawingObject.Boxes"/>), which stands in a
/// paragraph like a character; an edit of the text is therefore an edit of that paragraph, and undo, layout and saving need to know
/// nothing special.
/// </summary>
public static class BoxTree
{
    private static (long Drawing, int Box)? Parse(StoryId id)
    {
        var dot = id.Key.IndexOf('.');
        return dot > 0 && long.TryParse(id.Key.AsSpan(0, dot), CultureInfo.InvariantCulture, out var d) && int.TryParse(id.Key.AsSpan(dot + 1), CultureInfo.InvariantCulture, out var b) ? (d, b) : null;
    }

    private static Dictionary<long, DocPosition> Places(WordDocument d)
    {
        if (d.BoxIndex.Current is { } known && ReferenceEquals(known.Body, d.Body) && ReferenceEquals(known.Stories, d.Stories)) return known.Places;
        var places = new Dictionary<long, DocPosition>();
        Walk(d.Body);
        foreach (var s in d.Stories.Values) Walk(s);
        d.BoxIndex.Current = new BoxIndexCache.Index(d.Body, d.Stories, places);
        return places;

        void Walk(Story s)
        {
            foreach (var (path, p) in BlockTree.Paragraphs(s.Blocks, BlockPath.Root))
                foreach (var o in p.Objects)
                {
                    if (o.Object is not DrawingObject g || g.Boxes.Length == 0 || !places.TryAdd(g.Id, new DocPosition(s.Id, path, o.Offset))) continue;
                    // files may have boxes inside of boxes
                    for (var i = 0; i < g.Boxes.Length; i++)
                        if (HasDrawings(g.Boxes[i].Blocks)) Walk(StoryOf(s, g, i));
                }
        }
    }

    private static bool HasDrawings(ImmutableArray<Block> blocks) => BlockTree.Paragraphs(blocks, BlockPath.Root).Any(static x => x.Paragraph.Objects.Any(static o => o.Object is DrawingObject));

    private static Story StoryOf(Story host, DrawingObject d, int box) => new() { Id = StoryId.TextBox(d.Id, box), Part = host.Part, Blocks = d.Boxes[box].Blocks };

    /// <summary>The place of the drawing a text box belongs to (in the body, a header, a cell…); null when it is not in the document.</summary>
    public static DocPosition? HostOf(this WordDocument d, StoryId box) => box.Kind == StoryKind.TextBox && Parse(box) is { } id && Places(d).TryGetValue(id.Drawing, out var at) ? at : null;

    /// <summary>The drawing a text box belongs to, and which of its boxes it is.</summary>
    internal static (DocPosition At, DrawingObject Drawing, int Box)? BoxOf(this WordDocument d, StoryId box) =>
        d.HostOf(box) is { } at && d.ParagraphAt(at).ObjectAtOffset(at.Offset) is DrawingObject g && Parse(box) is { } id && id.Box < g.Boxes.Length ? (at, g, id.Box) : null;

    internal static Story? Find(WordDocument d, StoryId box) => d.BoxOf(box) is { } b && d.Get(b.At.Story) is { } host ? StoryOf(host, b.Drawing, b.Box) : null;

    /// <summary>For text in a box the place its drawing is anchored at, outside of all boxes; any other place itself.</summary>
    public static DocPosition Outside(this WordDocument d, DocPosition p)
    {
        while (p.Story.Kind == StoryKind.TextBox) p = d.HostOf(p.Story) ?? d.Start(StoryId.Body);
        return p;
    }

    /// <summary>The body, header, footer or note a text is in; for all but text boxes itself.</summary>
    public static StoryId Outside(this WordDocument d, StoryId s)
    {
        while (s.Kind == StoryKind.TextBox) s = d.HostOf(s)?.Story ?? StoryId.Body;
        return s;
    }

    /// <summary>The texts of the boxes that hang on a text, in its order, those in other boxes behind the one around them. Shapes nobody wrote into are left out.</summary>
    internal static IEnumerable<Story> BoxesIn(Story s)
    {
        foreach (var (_, p) in BlockTree.Paragraphs(s.Blocks, BlockPath.Root))
            foreach (var x in BoxesIn(s, p)) yield return x;
    }

    private static IEnumerable<Story> BoxesIn(Story host, Paragraph p)
    {
        foreach (var o in p.Objects)
        {
            if (o.Object is not DrawingObject g) continue;
            for (var i = 0; i < g.Boxes.Length; i++)
            {
                if (!g.HasText(i)) continue;
                var box = StoryOf(host, g, i);
                yield return box;
                foreach (var inner in BoxesIn(box)) yield return inner;
            }
        }
    }

    /// <summary>
    /// The paragraphs of a text in the order they are read and numbered: text of boxes at the place the box is anchored, as Word counts
    /// captions and lists headings.
    /// </summary>
    internal static IEnumerable<(StoryId Story, BlockPath Path, Paragraph Paragraph)> InReadingOrder(Story s)
    {
        foreach (var (path, p) in BlockTree.Paragraphs(s.Blocks, BlockPath.Root))
        {
            // a box is usually anchored in front of the first letter
            foreach (var x in Boxes(p, true)) yield return x;
            yield return (s.Id, path, p);
            foreach (var x in Boxes(p, false)) yield return x;
        }

        IEnumerable<(StoryId, BlockPath, Paragraph)> Boxes(Paragraph p, bool first)
        {
            foreach (var o in p.Objects)
            {
                if (o.Object is not DrawingObject g || first != p.Text.AsSpan(0, o.Offset).Trim(Paragraph.Object).IsEmpty) continue;
                for (var i = 0; i < g.Boxes.Length; i++)
                    if (g.HasText(i))
                        foreach (var x in InReadingOrder(StoryOf(s, g, i))) yield return x;
            }
        }
    }

    /// <summary>A version with other text in a box.</summary>
    internal static WordDocument WithBox(this WordDocument d, Story s)
    {
        if (d.BoxOf(s.Id) is not { } b) throw new ArgumentException($"The document has no text box {s.Id.Key}.");
        var was = b.Drawing.Boxes[b.Box].Blocks;
        if (was == s.Blocks) return d;
        var p = d.ParagraphAt(b.At);
        var places = Places(d);
        var after = d.WithBlock(b.At.Story, b.At.Path, p.With(objects: [.. p.Objects.Select(o => o.Offset == b.At.Offset ? new ObjectAt(o.Offset, b.Drawing.WithText(b.Box, s.Blocks)) : o)]));
        // nothing outside of the box moved: the places are still right, and a key press does not have to walk through the document
        if (b.At.Story.Kind != StoryKind.TextBox && !HasDrawings(was) && !HasDrawings(s.Blocks)) after.BoxIndex.Current = new BoxIndexCache.Index(after.Body, after.Stories, places);
        return after;
    }
}
