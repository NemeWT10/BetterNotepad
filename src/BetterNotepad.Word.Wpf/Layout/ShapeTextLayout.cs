using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Rendering;

namespace BetterNotepad.Word.Wpf.Layout;

/// <summary>Lays out the paragraphs and tables of a text box or shape with the same rules as the body.</summary>
internal sealed class ShapeTextLayout(LayoutContext x, DrawingObject drawing) : ITextLayout
{
    private readonly List<ILoadingPiece> _loading = [];

    /// <summary>Pictures inside of the text, which the shape around does not know about.</summary>
    public IReadOnlyList<ILoadingPiece> Loading => _loading;

    public IPiece Layout(XElem content, double width, Rgba? defaultColor) =>
        LayoutIn(new TextRoom(content, content, width, double.PositiveInfinity, false, true, defaultColor)) ?? new BoxPiece(0, 0);

    public IPiece? LayoutIn(TextRoom room)
    {
        var t = drawing.Template;
        var slot = Array.FindIndex(t.Slots, s => ReferenceEquals(s.Shape, room.Shape) || room.Content is not null && ReferenceEquals(s.Content, room.Content));
        if (slot < 0)
        {
            // a box that shows how the text of another one goes on
            foreach (var f in t.Followers)
                if (ReferenceEquals(f.Shape, room.Shape)) return GoOn(f, room);
            return null;
        }
        var story = new Story { Id = StoryId.TextBox(drawing.Id, slot), Part = x.Story.Part, Blocks = drawing.Boxes[slot].Blocks };
        if (t.Slots[slot].Chain is { } name && x.Links.Find(name) is { } chain)
        {
            chain.Story = story;
            return Fill(story, room, FlowPos.Start, chain, 0);
        }
        return Fill(story, room, FlowPos.Start, null, 0, drawing.HasText(slot));
    }

    private IPiece? GoOn(DrawingTemplate.Follower f, TextRoom room)
    {
        if (x.Links.Find(f.Chain) is not { } chain) return null;
        if (chain.Story is not { } story || !chain.Ends.TryGetValue(f.Number - 1, out var from))
        {
            // it lies in front of the box it goes on from: known in the next round
            x.Links.Missed = true;
            return null;
        }
        return from is null ? null : Fill(story, room, from, chain, f.Number);
    }

    private IPiece Fill(Story story, TextRoom room, FlowPos from, LinkedBoxes.Chain? chain, int number, bool there = true)
    {
        var before = x.Story;
        x.Story = story;
        x.Depth++;
        try
        {
            x.Labels.Count(story);
            var filler = new FlowFiller(x);
            var width = room.Wraps ? Math.Max(1, room.Width) : 20000;
            // the last one of linked boxes holds all that is left
            var limited = chain is not null && number < chain.Last;
            var filled = filler.Fill(story.Blocks, from, new FillArea { Width = width, KeepTopSpace = true, Height = limited ? Math.Max(1, room.Height) : double.PositiveInfinity });
            if (!room.Wraps)
            {
                width = FlowFiller.NaturalWidth(filled, true) + 0.01;
                filled = filler.Fill(story.Blocks, from, new FillArea { Width = width, KeepTopSpace = true });
            }
            if (chain is not null) chain.Ends[number] = filled.Next;
            var page = new PageBuilder();
            page.Add(filled, 0, 0, PageBuilder.Home.InStory(story.Id));
            var layout = page.Alone(width, filled.Height + filled.SpaceBelow, x.Document);
            _loading.AddRange(layout.Loading);
            return new BoxTextPiece(layout, filled, story.Id, room.Color, room.WholeLines ? Visible(layout, room.Height) : double.PositiveInfinity) { IsThere = there };
        }
        finally
        {
            x.Depth--;
            x.Story = before;
        }
    }

    /// <summary>Down to where whole lines fit; the first one shows in any case.</summary>
    private static double Visible(PageLayout text, double room)
    {
        if (text.Height <= room) return double.PositiveInfinity;
        double fits = 0;
        var all = true;
        for (var i = 0; i < text.Lines.Count; i++)
        {
            var line = text.Lines[i];
            // the space under the letters may hang over
            if (i == 0 || line.Top + line.Line.Needed <= room + 0.05) fits = Math.Max(fits, line.Bottom);
            else all = false;
        }
        return all ? double.PositiveInfinity : fits;
    }
}

/// <summary>Text boxes whose text goes on in others (wps:linkedTxbx), for one pass of the layout.</summary>
internal sealed class LinkedBoxes
{
    internal sealed class Chain
    {
        /// <summary>The number of the last box; the first one has 0.</summary>
        public int Last;
        public Story? Story;
        /// <summary>Where the text goes on behind each box; null = it ended there.</summary>
        public Dictionary<int, FlowPos?> Ends { get; } = [];
    }

    private readonly Dictionary<string, Chain> _chains = [];

    public LinkedBoxes(WordDocument document)
    {
        // this runs in every pass: no more than a glance at every paragraph
        foreach (var b in document.Body.Blocks) Look(b);
        foreach (var s in document.Stories.Values)
            foreach (var b in s.Blocks) Look(b);
    }

    private void Look(Block b)
    {
        if (b is Table t)
        {
            foreach (var r in t.Rows)
                foreach (var c in r.Cells)
                    foreach (var x in c.Blocks) Look(x);
            return;
        }
        if (b is not Paragraph { Objects.Length: > 0 } p) return;
        foreach (var o in p.Objects)
        {
            if (o.Object is not DrawingObject { HasPlaces: true } d) continue;
            foreach (var f in d.Template.Followers)
            {
                if (!_chains.TryGetValue(f.Chain, out var c)) _chains[f.Chain] = c = new Chain();
                c.Last = Math.Max(c.Last, f.Number);
            }
        }
    }

    public bool Any => _chains.Count > 0;

    /// <summary>A box was laid out before the one it goes on from: another round is needed.</summary>
    public bool Missed { get; set; }

    public Chain? Find(string name) => _chains.GetValueOrDefault(name);
}

/// <summary>The text of a box, drawn like a small page.</summary>
internal sealed class BoxTextPiece(PageLayout page, FillResult filled, StoryId story, Rgba? color, double visible) : IOptionalText
{
    private readonly PageRenderOptions _options = color is { } c ? new PageRenderOptions { Text = Color.FromArgb(c.A, c.R, c.G, c.B) } : PageRenderOptions.Default;

    public StoryId Story => story;
    public bool IsThere { get; init; } = true;
    public double Width => page.Width;
    public double Height => page.Height;
    public double Baseline => page.Lines.Count > 0 ? page.Lines[0].Baseline : page.Height;

    /// <summary>What can be seen of it, in its own measures; null = everything.</summary>
    public Rect? Seen => double.IsInfinity(visible) ? null : new Rect(-1000, -1000, page.Width + 2000, 1000 + visible);

    /// <summary>Its lines with their places on the page of the document.</summary>
    /// <param name="to">From the measures of the text to the page.</param>
    public PageLayout On(Matrix to, Rect? cut, bool repeated, PageLayout around)
    {
        var b = new PageBuilder();
        if (Math.Abs(to.M11 - 1) < 1e-6 && Math.Abs(to.M22 - 1) < 1e-6 && Math.Abs(to.M12) < 1e-6 && Math.Abs(to.M21) < 1e-6)
            b.Add(filled, to.OffsetX, to.OffsetY, PageBuilder.Home.InStory(story), new Placing(null, cut is { } r ? Rect.Offset(r, to.OffsetX, to.OffsetY) : null), repeated);
        else b.Add(filled, 0, 0, PageBuilder.Home.InStory(story), new Placing(to, cut), repeated);
        return b.Alone(page.Width, page.Height, around.Section, around.Theme);
    }

    public void Draw(DrawingContext dc)
    {
        if (Seen is { } r)
        {
            var clip = new RectangleGeometry(r);
            clip.Freeze();
            dc.PushClip(clip);
        }
        PageRenderer.Draw(page, dc, _options);
        if (Seen is not null) dc.Pop();
    }
}

/// <summary>A shape whose text holds pictures: asks to be drawn again also when one of those arrives.</summary>
internal sealed class NestedPiece : ILoadingPiece, ITextHolder, IGrowingPiece
{
    private readonly IPiece _inner;
    private readonly ILoadingPiece[] _loading;

    public NestedPiece(IPiece inner, IEnumerable<ILoadingPiece> nested)
    {
        _inner = inner;
        _loading = [.. nested, .. inner is ILoadingPiece own ? new[] { own } : []];
        foreach (var l in _loading) l.Ready += () => Ready?.Invoke();
    }

    public double Width => _inner.Width;
    public double Height => _inner.Height;
    public double Baseline => _inner.Baseline;
    public bool IsLoading => Array.Exists(_loading, l => l.IsLoading);
    public IReadOnlyList<TextPlace> Texts => (_inner as ITextHolder)?.Texts ?? [];
    public double Angle => (_inner as ITextHolder)?.Angle ?? 0;
    public double? FitHeight => (_inner as IGrowingPiece)?.FitHeight;
    public double? FitWidth => (_inner as IGrowingPiece)?.FitWidth;

    public event Action? Ready;

    public void Draw(DrawingContext dc) => _inner.Draw(dc);
}
